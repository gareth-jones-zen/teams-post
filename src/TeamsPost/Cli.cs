using System.Reflection;
using M365Graph;
using WinBackground;

namespace TeamsPost;

/// <summary>Everything the command line touches outside itself, so tests can give it fakes.</summary>
public sealed class CliHost
{
    public TextWriter Out { get; init; } = Console.Out;
    public TextWriter Err { get; init; } = Console.Error;
    public Func<string, string?> Env { get; init; } = Config.Environment;

    /// <summary>The Graph client for these settings.</summary>
    public Func<Config, GraphClient> Graph { get; init; } = Cli.GraphFor;

    /// <summary>Sign in, interactively.</summary>
    public Action<Config> SignIn { get; init; } = Cli.SignIn;

    /// <summary>Sign in, interactively, asking for Files.ReadWrite too (sign-in --files).</summary>
    public Action<Config> SignInFiles { get; init; } = Cli.SignInFiles;

    /// <summary>After a plain sign-in: what's missing for post --attach (Files.ReadWrite) and the fix, or null when
    /// it's granted (0.5.1).</summary>
    public Func<Config, string?> FilesPermission { get; init; } = config =>
        Cli.GraphFor(config).ExplainMissing(TeamsChat.FileScopes, TeamsChat.FilesContext)?.Message;

    public Func<DateTimeOffset> Now { get; init; } = () => DateTimeOffset.Now;
    public Action<TimeSpan> Wait { get; init; } = wait => Thread.Sleep(wait);

    /// <summary>How a read is retried just after a wake or logon (0.7.0); the machine's wakes and real waits when
    /// null. Tests give a fake clock and wake.</summary>
    public SettleOptions? SettleWith { get; init; }

    /// <summary>The run lock: wait up to the seconds given; null if it wasn't free by then.</summary>
    public Func<string, double, IDisposable?> RunLock { get; init; } = (name, seconds) =>
    {
        var held = new NamedLock(name);
        return held.Acquire(seconds) ? held : null;
    };
}

/// <summary>teams-post: post a markdown file to a Teams chat, read it back, and edit it later. Exit codes: 0 done;
/// 1 refused or failed; 2 settings, arguments or sign-in; 3 attaching a file needs Files.ReadWrite, which no
/// sign-in holds.</summary>
public static class Cli
{
    public const string Prog = "teams-post";

    private const string Usage =
        "usage: teams-post [-h] [--version] [--config CONFIG] {config,sign-in,post,edit,show,unanswered,reply} ...";

    // Explicit "\n" throughout (a raw literal would take the .cs file's line endings).
    public const string Help =
        Usage + "\n\n" +
        "teams-post: post a markdown file to a Microsoft Teams chat, read it back, and edit it later; list the chats\n" +
        "waiting on you, and reply in one.\n\n" +
        "    teams-post config                           create the settings file (if missing) and say where it is\n" +
        "    teams-post sign-in [--files]                sign in to Microsoft (once; opens a browser); --files also\n" +
        "                                                asks for Files.ReadWrite, which post --attach needs\n" +
        "    teams-post post <target> <file.md>          show what would be posted (sends nothing)\n" +
        "    teams-post post <target> <file.md> --yes    post it, then read it back\n" +
        "    teams-post post --chat <chat id> <file.md> [--attach FILE [--name NAME]]... [--yes]\n" +
        "                                                the same, into any chat you're in, by its id; each --attach\n" +
        "                                                uploads a file and shares it with the chat's members\n" +
        "    teams-post edit <file.md>                   show what would change in the message it was posted as\n" +
        "    teams-post edit <file.md> --yes             edit that message, then read it back\n" +
        "    teams-post show <target> [<message id>]     a message, or the newest ones (--last N, default 5);\n" +
        "                                                a chat id works in place of a target\n" +
        "    teams-post unanswered [--hours N] [--json]  chats where someone else spoke last (reads only)\n" +
        "    teams-post reply <chat id> <file.md>        show the reply that would be sent (sends nothing)\n" +
        "    teams-post reply <chat id> <file.md> --yes  send it into that chat, then read it back\n\n" +
        "        --again                  post, reply: send a file that has already been sent there\n" +
        "        --target T               edit: which target, when the file went to more than one\n" +
        "        --id MESSAGE_ID          edit: a message by its id (with --target), when there's no record\n" +
        "        --to MESSAGE_ID          reply: quote that message, as Teams' own Reply does\n" +
        "        --chat CHAT_ID           post: to this chat (one you're in) instead of a target\n" +
        "        --attach FILE            post --chat: attach this file (up to 4 MB), shared with the chat's members by name;\n" +
        "                                 again for each file, up to 10 a post\n" +
        "        --name NAME              post --attach: the name the --attach before it is uploaded and shown as\n" +
        "                                 (default: the file's own)\n" +
        "        --external               post --attach: share the files with members outside your organisation too\n" +
        "        --hours N                unanswered: look back N hours (default: [unanswered], else 48)\n" +
        "        --json                   unanswered: as JSON\n\n" +
        "options:\n" +
        "  -h, --help       show this help message and exit\n" +
        "  --version        show program's version number and exit\n" +
        "  --config CONFIG  settings file (default %APPDATA%\\teams-post\\config.toml)\n\n" +
        "exit codes: 0 done; 1 refused or failed; 2 settings, arguments or sign-in; 3 --attach needs Files.ReadWrite\n";

    private static readonly string[] Commands = ["config", "sign-in", "post", "edit", "show", "unanswered", "reply"];

    public static string Version =>
        typeof(Cli).Assembly.GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion ?? "0.0.0";

    internal sealed class Options
    {
        public string? Config;
        public string Command = "";
        public bool Yes, Again, Json, External, Files;
        public List<AttachFile> Attach = [];
        public int? Hours;
        public string? Chat, To;
        public string? Target, File, Id;
        public int Last = 5;
    }

    private sealed class ArgumentsException(string message) : Exception(message);

    public static GraphClient GraphFor(Config config) => new(new GraphClientOptions
    {
        CachePath = config.MsalCache ?? M365Graph.Graph.DefaultCachePath,
        Tenant = config.Tenant,
        LoginHint = config.LoginHint,
        Scopes = TeamsChat.SignInScopes,
        SignInHint = "At a console, run: teams-post sign-in",
        Log = Logger.Create(config.LogFile),
    });

    public static void SignIn(Config config) =>
        GraphFor(config).TokenAsync(TeamsChat.SignInScopes, true).GetAwaiter().GetResult();

    /// <summary>sign-in --files: the usual permissions, then Files.ReadWrite (asked for on its own, so a refusal of it
    /// leaves the rest signed in).</summary>
    public static void SignInFiles(Config config)
    {
        var graph = GraphFor(config);
        graph.TokenAsync(TeamsChat.SignInScopes, true).GetAwaiter().GetResult();
        try
        {
            graph.TokenAsync(TeamsChat.FileScopes, true).GetAwaiter().GetResult();
        }
        catch (SignInNeededException error)
        {
            // Which kind, and the fix (0.5.1): not consented, or needing an admin, with the request for IT.
            var why = PermissionProblems.Classify(error, TeamsChat.FileScopes, TeamsChat.FilesContext);
            throw new FilesConsentException($"Files.ReadWrite wasn't granted: {why?.Message ?? error.Message}\n"
                + (why?.ItRequest is { } request ? $"For IT: {request}\n" : "")
                + "post --attach can't share files until then.", error);
        }
    }

    public static int Run(IReadOnlyList<string> argv, CliHost? host = null)
    {
        host ??= new CliHost();
        Options options;
        try
        {
            var parsed = Parse(argv, host);
            if (parsed is null)
                return 0;   // --help or --version
            options = parsed;
        }
        catch (ArgumentsException error)
        {
            host.Err.WriteLine(Usage);
            host.Err.WriteLine($"{Prog}: error: {error.Message}");
            return 2;
        }

        try
        {
            if (options.Command == "config")
            {
                host.Out.WriteLine(TeamsPost.Config.CreateDefault(options.Config ?? host.Env(TeamsPost.Config.EnvConfig), host.Env));
                return 0;
            }
            var config = TeamsPost.Config.Load(options.Config, host.Env);
            Settling.Window = TimeSpan.FromMinutes(config.SettleMinutes);
            var log = Logger.Create(config.LogFile);
            if (options.Command == "sign-in")
            {
                if (options.Files)
                    host.SignInFiles(config);
                else
                    host.SignIn(config);
                host.Out.WriteLine(options.Files ? "Signed in, with Files.ReadWrite." : "Signed in.");
                if (!options.Files)
                    host.Out.WriteLine($"  Files.ReadWrite (post --attach): {host.FilesPermission(config) ?? "granted"}");
                return 0;
            }
            var attach = options.Attach.Count == 0 ? null : new AttachRequest(options.Attach, options.External);
            GraphClient? graph = null;
            var session = new Session
            {
                Config = config,
                Chat = () => new TeamsChat(graph ??= host.Graph(config)),
                Out = host.Out,
                Log = log,
                Now = host.Now,
                Wait = host.Wait,
            };
            // Reads and previews send nothing, so a network, sign-in or file-lock failure in the first minutes after
            // a wake or logon is retried quietly (15 s, then every 30 s) until the window has passed (0.7.0). A post,
            // edit or reply for real is never retried here: one that failed part-way may have uploaded or sent.
            Func<int>? read = options.Command switch
            {
                "show" => () => TeamsPost.Commands.Show(session, options.Target!, options.Id, options.Last),
                "post" when !options.Yes && options.Chat is not null =>
                    () => TeamsPost.Commands.PostToChat(session, options.Chat, options.File!, attach, false, options.Again),
                "post" when !options.Yes => () => TeamsPost.Commands.Post(session, options.Target!, options.File!, false, options.Again),
                "edit" when !options.Yes => () => TeamsPost.Commands.Edit(session, options.File!, false, options.Target, options.Id),
                "unanswered" => () => TeamsPost.Commands.Unanswered(session, options.Hours, options.Json),
                "reply" when !options.Yes =>
                    () => TeamsPost.Commands.Reply(session, options.Chat!, options.File!, options.To, false, options.Again),
                _ => null,
            };
            if (read is not null)
            {
                var settle = host.SettleWith ?? new SettleOptions();
                // Said on the console too, so a read held just after logging on isn't a silent wait.
                return Settle.Run(read, line =>
                {
                    log(line);
                    host.Err.WriteLine(line);
                }, new SettleOptions
                {
                    Settling = settle.Settling,
                    Window = settle.Window,
                    FirstRetry = settle.FirstRetry,
                    RetryEvery = settle.RetryEvery,
                    Classify = settle.Classify,
                    Delay = settle.Delay,
                    What = options.Command,
                });
            }
            // A post or an edit for real: one at a time, so two runs can't both decide a file hasn't been posted yet.
            using (host.RunLock($"teams-post-run-{Locks.Key(config.StateFile)}", 120)
                   ?? throw new TimeoutException("Another teams-post run didn't finish within 2 minutes."))
            {
                return options.Command switch
                {
                    "post" when options.Chat is not null => TeamsPost.Commands.PostToChat(session, options.Chat, options.File!, attach, true, options.Again),
                    "post" => TeamsPost.Commands.Post(session, options.Target!, options.File!, true, options.Again),
                    "reply" => TeamsPost.Commands.Reply(session, options.Chat!, options.File!, options.To, true, options.Again),
                    _ => TeamsPost.Commands.Edit(session, options.File!, true, options.Target, options.Id),
                };
            }
        }
        catch (RefusedException error)
        {
            host.Err.WriteLine(error.Message);
            return 1;
        }
        catch (FilesConsentException error)
        {
            host.Err.WriteLine(error.Message);
            return 3;
        }
        catch (Exception error) when (error is UsageException or SignInNeededException)
        {
            host.Err.WriteLine(error.Message + Settle.Note(error));
            return 2;
        }
        catch (Exception error)
        {
            // FailureText names where an access denied came from when the message doesn't; the note says when a
            // failure was retried first, just after a wake (0.7.0).
            host.Err.WriteLine($"{FailureText.Line(error)}{Settle.Note(error)}");
            return 1;
        }
    }

    private static Options? Parse(IReadOnlyList<string> argv, CliHost host)
    {
        var options = new Options();
        var i = 0;
        for (; i < argv.Count && argv[i].StartsWith('-'); i++)
        {
            var arg = argv[i];
            if (arg is "-h" or "--help")
            {
                host.Out.Write(Help);
                return null;
            }
            if (arg == "--version")
            {
                host.Out.WriteLine(Version);
                return null;
            }
            if (arg == "--config")
            {
                if (++i >= argv.Count)
                    throw new ArgumentsException("argument --config: expected one argument");
                options.Config = argv[i];
            }
            else if (arg.StartsWith("--config=", StringComparison.Ordinal))
                options.Config = arg["--config=".Length..];
            else
                throw new ArgumentsException($"unrecognized arguments: {arg}");
        }
        if (i >= argv.Count)
            throw new ArgumentsException("the following arguments are required: command");
        options.Command = argv[i++];
        if (!Commands.Contains(options.Command))
            throw new ArgumentsException($"argument command: invalid choice: '{options.Command}' (choose from {string.Join(", ", Commands.Select(c => $"'{c}'"))})");

        string Value(string name, ref int at, string arg)
        {
            if (arg.StartsWith(name + "=", StringComparison.Ordinal))
                return arg[(name.Length + 1)..];
            if (++at >= argv.Count)
                throw new ArgumentsException($"argument {name}: expected one argument");
            return argv[at];
        }

        var positional = new List<string>();
        for (; i < argv.Count; i++)
        {
            var arg = argv[i];
            var name = arg.Split('=', 2)[0];
            switch (options.Command, name)
            {
                case (_, "-h" or "--help"):
                    host.Out.Write(Help);
                    return null;
                case ("post" or "edit" or "reply", "--yes"):
                    options.Yes = true;
                    break;
                case ("post" or "reply", "--again"):
                    options.Again = true;
                    break;
                case ("edit", "--target"):
                    options.Target = Value(name, ref i, arg);
                    break;
                case ("edit", "--id"):
                    options.Id = Value(name, ref i, arg);
                    break;
                case ("reply", "--to"):
                    options.To = Value(name, ref i, arg);
                    break;
                case ("post", "--chat"):
                    options.Chat = Value(name, ref i, arg);
                    break;
                case ("post", "--attach"):
                    options.Attach.Add(new AttachFile(Value(name, ref i, arg), null));
                    if (options.Attach.Count > TeamsPost.Commands.MaxAttachments)
                        throw new ArgumentsException($"argument --attach: a post takes up to {TeamsPost.Commands.MaxAttachments} files (Teams' own limit); nothing was uploaded or sent");
                    break;
                case ("post", "--name"):
                    // names the --attach just before it
                    var attachName = Value(name, ref i, arg);
                    if (options.Attach.Count == 0)
                        throw new ArgumentsException("argument --name: goes after the --attach FILE it names");
                    if (options.Attach[^1].Name is { } named)
                        throw new ArgumentsException($"argument --name: {options.Attach[^1].File} is already named '{named}' (each --name follows its own --attach)");
                    options.Attach[^1] = options.Attach[^1] with { Name = attachName };
                    break;
                case ("post", "--external"):
                    options.External = true;
                    break;
                case ("sign-in", "--files"):
                    options.Files = true;
                    break;
                case ("unanswered", "--json"):
                    options.Json = true;
                    break;
                case ("unanswered", "--hours"):
                    var hoursText = Value(name, ref i, arg);
                    if (!int.TryParse(hoursText, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out var hours)
                        || hours is < 1 or > 744)
                        throw new ArgumentsException($"argument --hours: expected a number from 1 to 744, not '{hoursText}'");
                    options.Hours = hours;
                    break;
                case ("show", "--last"):
                    var text = Value(name, ref i, arg);
                    if (!int.TryParse(text, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out var last)
                        || last is < 1 or > 50)
                        throw new ArgumentsException($"argument --last: expected a number from 1 to 50, not '{text}'");
                    options.Last = last;
                    break;
                default:
                    if (arg.StartsWith('-') && arg != "-")
                        throw new ArgumentsException($"unrecognized arguments: {arg}");
                    positional.Add(arg);
                    break;
            }
        }

        string Take(string what)
        {
            if (positional.Count == 0)
                throw new ArgumentsException($"the following arguments are required: {what}");
            var value = positional[0];
            positional.RemoveAt(0);
            return value;
        }

        switch (options.Command)
        {
            case "post" when options.Chat is not null:
                options.File = Take("file");
                break;
            case "post":
                if (options.Attach.Count > 0 || options.External)
                    throw new ArgumentsException("--attach, --name and --external go with --chat <chat id>");
                options.Target = Take("target, file");
                options.File = Take("file");
                break;
            case "edit":
                options.File = Take("file");
                break;
            case "show":
                options.Target = Take("target");
                if (positional.Count > 0)
                    options.Id = Take("id");
                break;
            case "reply":
                options.Chat = Take("chat id, file");
                options.File = Take("file");
                break;
        }
        if (positional.Count > 0)
            throw new ArgumentsException($"unrecognized arguments: {string.Join(" ", positional)}");
        if (options.Attach.Count == 0 && options.External)
            throw new ArgumentsException("--external goes with --attach");
        return options;
    }
}
