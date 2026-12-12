using System.Reflection;
using BackgroundTools.Outbound;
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

    /// <summary>Sign in, interactively, asking for the lookup_scope permission too (sign-in --people, 0.10.1).</summary>
    public Action<Config> SignInPeople { get; init; } = Cli.SignInPeople;

    /// <summary>After a sign-in without --people: what's missing for post --people (the lookup_scope permission) and
    /// the fix, or null when it's granted (0.10.1).</summary>
    public Func<Config, string?> PeoplePermission { get; init; } = config =>
        Cli.GraphFor(config).ExplainMissing([config.LookupScope], TeamsChat.PeopleContext)?.Message;

    /// <summary>The HTTP client for an upload session's own, pre-authenticated URL (post --attach, a file over 4 MB),
    /// which never gets the sign-in's token; null: TeamsChat's own. Tests give their fake.</summary>
    public Func<HttpClient?> UploadHttp { get; init; } = () => null;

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
/// 1 refused or failed; 2 settings, arguments or sign-in, or held at the write door (paused, or the outbound guard
/// found something: nothing sent); 3 attaching a file needs Files.ReadWrite, which no sign-in holds.</summary>
public static class Cli
{
    public const string Prog = "teams-post";

    private const string Usage =
        "usage: teams-post [-h] [--version] [--config CONFIG] {config,sign-in,post,edit,show,unanswered,quiet,from,reply,capabilities} ...";

    // Explicit "\n" throughout (a raw literal would take the .cs file's line endings).
    public const string Help =
        Usage + "\n\n" +
        "teams-post: post a markdown file to a Microsoft Teams chat, read it back, and edit it later; list the chats\n" +
        "waiting on you, and reply in one.\n\n" +
        "    teams-post config                           create the settings file (if missing) and say where it is\n" +
        "    teams-post sign-in [--files] [--people]     sign in to Microsoft (once; opens a browser); --files also\n" +
        "                                                asks for Files.ReadWrite, which post --attach needs;\n" +
        "                                                --people for lookup_scope (default User.ReadBasic.All),\n" +
        "                                                which post --people looks people up with\n" +
        "    teams-post post <target> <file.md>          show what would be posted (sends nothing)\n" +
        "    teams-post post <target> <file.md> --yes    post it, then read it back\n" +
        "    teams-post post --chat <chat id> <file.md> [--attach FILE [--name NAME]]... [--yes]\n" +
        "                                                the same, into any chat you're in, by its id; each --attach\n" +
        "                                                uploads a file and shares it with the chat's members\n" +
        "    teams-post post --people \"NAME, NAME\" <file.md> [--topic T] [--attach FILE [--name NAME]]... [--yes]\n" +
        "                                                the same, to these people: in the chat with exactly them and\n" +
        "                                                you (one-to-one or group), or a new one (created only on --yes)\n" +
        "    teams-post edit <file.md>                   show what would change in the message it was posted as\n" +
        "    teams-post edit <file.md> --yes             edit that message, then read it back\n" +
        "    teams-post show <target> [<message id>]     a message, or the newest ones (--last N, default 5);\n" +
        "                                                a chat id works in place of a target\n" +
        "    teams-post unanswered [--hours N] [--json]  chats where someone else spoke last (reads only)\n" +
        "    teams-post quiet [--json] [--replied]       your own asks in chats with no reply yet (reads only)\n" +
        "    teams-post from --who NAME --since DATE [--who NAME --since DATE]... [--json]\n" +
        "    teams-post from --in FILE [--json]          what each person has written to you in chats since that\n" +
        "                                                date (reads only)\n" +
        "    teams-post reply <chat id> <file.md>        show the reply that would be sent (sends nothing)\n" +
        "    teams-post reply <chat id> <file.md> --yes  send it into that chat, then read it back\n" +
        "    teams-post capabilities                     what it honours: pause, outbound-guard (one a line)\n\n" +
        "        --again                  post, reply: send a file that has already been sent there\n" +
        "        --target T               edit: which target, when the file went to more than one\n" +
        "        --id MESSAGE_ID          edit: a message by its id (with --target), when there's no record\n" +
        "        --to MESSAGE_ID          reply: quote that message, as Teams' own Reply does\n" +
        "        --chat CHAT_ID           post: to this chat (one you're in) instead of a target\n" +
        "        --people \"A, B\"          post: to these people (names or email addresses, comma-separated, up to 20)\n" +
        "                                 instead of a target or --chat\n" +
        "        --topic T                post --people: the name of a new group chat (not used if the chat exists)\n" +
        "        --attach FILE            post --chat/--people: attach this file (up to 250 MB; over 4 MB it's uploaded in\n" +
        "                                 parts), shared with the chat's members by name; again for each file,\n" +
        "                                 up to 10 a post\n" +
        "        --name NAME              post --attach: the name the --attach before it is uploaded and shown as\n" +
        "                                 (default: the file's own)\n" +
        "        --source FILE            post --attach: the file the --attach before it was made from (a PDF's\n" +
        "                                 markdown), which the outbound guard reads in its place\n" +
        "        --external               post --attach: share the files with members outside your organisation too;\n" +
        "                                 post --people: post to guests from outside it\n" +
        "        --hours N                unanswered: look back N hours (default: [unanswered], else 48)\n" +
        "        --json                   unanswered, quiet, from: as JSON\n" +
        "        --min-working-days N     quiet: asked at least N working days ago (default: [quiet], else 2)\n" +
        "        --max-working-days N     quiet: and no more than N (default: [quiet], else 15; up to 60)\n" +
        "        --days-off DATES         quiet: these days (YYYY-MM-DD, comma-separated) aren't working days\n" +
        "        --replied                quiet: also the asks in the window that have had a reply, marked\n" +
        "        --who NAME               from: a person (a display name or an email address); again for each, up to\n" +
        "                                 100\n" +
        "        --since DATE             from: since this date (YYYY-MM-DD, from its start) or time (ISO 8601): once\n" +
        "                                 for every --who, or once after each\n" +
        "        --in FILE                from: the people as JSON, [{\"who\": \"...\", \"since\": \"YYYY-MM-DD\"}, ...]\n" +
        "                                 (each may add \"chat\": the chat an ask was made in, and \"ref\")\n" +
        "        --by hand|auto           post, edit, reply: who's sending: a person (hand, the default) or another\n" +
        "                                 tool running unattended (auto), which a soft pause holds\n" +
        "        --allow-term ALIAS       post, edit, reply, with --yes, by hand: send it although the outbound guard\n" +
        "                                 found this need-to-know term (by its alias); recorded. Again for each\n" +
        "        --allow ID               the same for another finding (secret-1, personnel-2, draft, unread:x.pdf)\n\n" +
        "options:\n" +
        "  -h, --help       show this help message and exit\n" +
        "  --version        show program's version number and exit\n" +
        "  --config CONFIG  settings file (default %APPDATA%\\teams-post\\config.toml)\n\n" +
        "exit codes: 0 done; 1 refused or failed; 2 settings, arguments or sign-in, or held (paused, or the outbound\n" +
        "guard found something: nothing sent); 3 --attach needs Files.ReadWrite\n";

    private static readonly string[] Commands = ["config", "sign-in", "post", "edit", "show", "unanswered", "quiet", "from", "reply", "capabilities"];

    public static string Version =>
        typeof(Cli).Assembly.GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion ?? "0.0.0";

    internal sealed class Options
    {
        public string? Config;
        public string Command = "";
        public bool Yes, Again, Json, External, Files, Lookup, Replied;
        public int? MinDays, MaxDays;
        public List<DateOnly>? DaysOff;
        public List<string> Who = [], Since = [];
        public string? In;
        public List<TeamsPost.Commands.FromRequest>? FromRequests;
        public List<AttachFile> Attach = [];
        public int? Hours;
        public string? Chat, To, Topic;
        public List<string>? People;
        public string? Target, File, Id;
        public int Last = 5;
        public Actor By = Actor.Hand;
        public List<string> AllowTerms = [], Allow = [];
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

    /// <summary>sign-in --people: the usual permissions, then lookup_scope's (asked for on its own, so a refusal of it
    /// leaves the rest signed in), the one post --people looks people up with (0.10.1).</summary>
    public static void SignInPeople(Config config)
    {
        var graph = GraphFor(config);
        graph.TokenAsync(TeamsChat.SignInScopes, true).GetAwaiter().GetResult();
        string[] scopes = [config.LookupScope];
        try
        {
            graph.TokenAsync(scopes, true).GetAwaiter().GetResult();
        }
        catch (SignInNeededException error)
        {
            var why = PermissionProblems.Classify(error, scopes, TeamsChat.PeopleContext);
            throw new SignInNeededException($"{config.LookupScope} wasn't granted: {why?.Message ?? error.Message}\n"
                + (why?.ItRequest is { } request ? $"For IT: {request}\n" : "")
                + $"post --people can't look people up until then; or {TeamsPost.Commands.LookupScopeFix(config.LookupScope, config.Path)}.", error);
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

        if (options.Command == "capabilities")
        {
            foreach (var capability in BackgroundTools.WriteDoor.WriteDoor.Capabilities)
                host.Out.WriteLine(capability);
            return 0;
        }

        // For a post, reply or edit, the console never shows a need-to-know term (each line redacted to its alias).
        var output = host.Out;
        var errors = host.Err;
        try
        {
            if (options.Command == "config")
            {
                var created = TeamsPost.Config.CreateDefault(options.Config ?? host.Env(TeamsPost.Config.EnvConfig), host.Env);
                host.Out.WriteLine(created);
                // The outbound guard's kit tier beside it, if it's missing: without it every send is held.
                var kit = Path.Combine(Path.GetDirectoryName(created)!, GuardTiers.Stem + "-kit.toml");
                if (!File.Exists(kit))
                {
                    File.WriteAllText(kit, OutboundGuard.KitTierText, new System.Text.UTF8Encoding(false));
                    host.Out.WriteLine($"Wrote the outbound guard's kit tier: {kit}");
                }
                return 0;
            }
            var config = TeamsPost.Config.Load(options.Config, host.Env);
            Settling.Window = TimeSpan.FromMinutes(config.SettleMinutes);
            var log = Logger.Create(config.LogFile);
            if (options.Command == "sign-in")
            {
                if (options.Files)
                    host.SignInFiles(config);
                if (options.Lookup)
                    host.SignInPeople(config);
                if (!options.Files && !options.Lookup)
                    host.SignIn(config);
                var with = new List<string>();
                if (options.Files)
                    with.Add("Files.ReadWrite");
                if (options.Lookup)
                    with.Add(config.LookupScope);
                host.Out.WriteLine(with.Count == 0 ? "Signed in." : $"Signed in, with {string.Join(" and ", with)}.");
                if (!options.Files)
                    host.Out.WriteLine($"  Files.ReadWrite (post --attach): {host.FilesPermission(config) ?? "granted"}");
                // The permission post --people looks people up with, as lookup_scope names it (0.10.1).
                if (!options.Lookup)
                    host.Out.WriteLine($"  {config.LookupScope} (post --people, from): "
                                       + (host.PeoplePermission(config) is { } missing
                                           ? $"{missing}; or {TeamsPost.Commands.LookupScopeFix(config.LookupScope, config.Path)}"
                                           : "granted"));
                return 0;
            }
            var attach = options.Attach.Count == 0 ? null : new AttachRequest(options.Attach, options.External);
            GraphClient? graph = null;
            SendGate? gate = null;
            Action<string> sessionLog = log;
            if (options.Command is "post" or "edit" or "reply")
            {
                // The write door (0.12.0): opened once, checked before each send. Its own log lines are safe; the
                // rest of the log, and the console, have any need-to-know term redacted to its alias.
                var door = SendGate.Open(config, log, host.Now);
                gate = new SendGate(door, options.By, Allowances.From(options.AllowTerms, options.Allow), host.Now);
                sessionLog = line => log(gate.Redact(line));
                output = new RedactingWriter(host.Out, gate.Redact);
                errors = new RedactingWriter(host.Err, gate.Redact);
            }
            var session = new Session
            {
                Config = config,
                Chat = () => new TeamsChat(graph ??= host.Graph(config), host.UploadHttp(), host.Wait, config.LookupScope),
                Out = output,
                Err = errors,
                Log = sessionLog,
                Now = host.Now,
                Wait = host.Wait,
                Gate = gate,
            };
            // Reads and previews send nothing, so a network, sign-in or file-lock failure in the first minutes after
            // a wake or logon is retried quietly (15 s, then every 30 s) until the window has passed (0.7.0). A post,
            // edit or reply for real is never retried here: one that failed part-way may have uploaded or sent.
            Func<int>? read = options.Command switch
            {
                "show" => () => TeamsPost.Commands.Show(session, options.Target!, options.Id, options.Last),
                "post" when !options.Yes && options.People is not null =>
                    () => TeamsPost.Commands.PostToPeople(session, options.People, options.Topic, options.File!, attach, options.External, false, options.Again),
                "post" when !options.Yes && options.Chat is not null =>
                    () => TeamsPost.Commands.PostToChat(session, options.Chat, options.File!, attach, false, options.Again),
                "post" when !options.Yes => () => TeamsPost.Commands.Post(session, options.Target!, options.File!, false, options.Again),
                "edit" when !options.Yes => () => TeamsPost.Commands.Edit(session, options.File!, false, options.Target, options.Id),
                "unanswered" => () => TeamsPost.Commands.Unanswered(session, options.Hours, options.Json),
                "quiet" => () => TeamsPost.Commands.Quiet(session,
                    new TeamsPost.Commands.QuietOptions(options.MinDays, options.MaxDays, options.DaysOff, options.Replied, options.Json)),
                "from" => () => TeamsPost.Commands.From(session,
                    options.FromRequests ?? TeamsPost.Commands.ReadFromFile(options.In!), options.Json),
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
                    sessionLog(line);
                    errors.WriteLine(line);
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
                    "post" when options.People is not null =>
                        TeamsPost.Commands.PostToPeople(session, options.People, options.Topic, options.File!, attach, options.External, true, options.Again),
                    "post" when options.Chat is not null => TeamsPost.Commands.PostToChat(session, options.Chat, options.File!, attach, true, options.Again),
                    "post" => TeamsPost.Commands.Post(session, options.Target!, options.File!, true, options.Again),
                    "reply" => TeamsPost.Commands.Reply(session, options.Chat!, options.File!, options.To, true, options.Again),
                    _ => TeamsPost.Commands.Edit(session, options.File!, true, options.Target, options.Id),
                };
            }
        }
        catch (RefusedException error)
        {
            errors.WriteLine(error.Message);
            return 1;
        }
        catch (FilesConsentException error)
        {
            errors.WriteLine(error.Message);
            return 3;
        }
        catch (Exception error) when (error is UsageException or SignInNeededException)
        {
            errors.WriteLine(error.Message + Settle.Note(error));
            return 2;
        }
        catch (Exception error)
        {
            // FailureText names where an access denied came from when the message doesn't; the note says when a
            // failure was retried first, just after a wake (0.7.0).
            errors.WriteLine($"{FailureText.Line(error)}{Settle.Note(error)}");
            return 1;
        }
        finally
        {
            output.Flush();
            errors.Flush();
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
                case ("post" or "edit" or "reply", "--by"):
                    var by = Value(name, ref i, arg);
                    try
                    {
                        options.By = ActorText.Parse(by);
                    }
                    catch (FormatException)
                    {
                        throw new ArgumentsException($"argument --by: expected hand or auto, not '{by}'");
                    }
                    break;
                case ("post" or "edit" or "reply", "--allow-term"):
                    options.AllowTerms.Add(Value(name, ref i, arg));
                    break;
                case ("post" or "edit" or "reply", "--allow"):
                    options.Allow.Add(Value(name, ref i, arg));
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
                case ("post", "--people"):
                    var list = Value(name, ref i, arg).Split(',').Select(p => p.Trim()).ToList();
                    if (list.Any(p => p.Length == 0))
                        throw new ArgumentsException("argument --people: a name or email address between each comma (\"Paul North, jake.list@example.com\")");
                    if (list.Count > TeamsPost.Commands.MaxPeople)
                        throw new ArgumentsException($"argument --people: up to {TeamsPost.Commands.MaxPeople} people");
                    options.People = list;
                    break;
                case ("post", "--topic"):
                    options.Topic = Value(name, ref i, arg);
                    if (options.Topic.Trim().Length == 0)
                        throw new ArgumentsException("argument --topic: expected a name");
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
                case ("post", "--source"):
                    // the file the --attach just before it was made from
                    var source = Value(name, ref i, arg);
                    if (options.Attach.Count == 0)
                        throw new ArgumentsException("argument --source: goes after the --attach FILE it was made into");
                    if (options.Attach[^1].Source is { } given)
                        throw new ArgumentsException($"argument --source: {options.Attach[^1].File} already has its source, '{given}'");
                    options.Attach[^1] = options.Attach[^1] with { Source = source };
                    break;
                case ("post", "--external"):
                    options.External = true;
                    break;
                case ("sign-in", "--files"):
                    options.Files = true;
                    break;
                case ("sign-in", "--people"):
                    options.Lookup = true;
                    break;
                case ("quiet", "--replied"):
                    options.Replied = true;
                    break;
                case ("quiet", "--min-working-days"):
                    options.MinDays = Days(name, Value(name, ref i, arg));
                    break;
                case ("quiet", "--max-working-days"):
                    options.MaxDays = Days(name, Value(name, ref i, arg));
                    break;
                case ("quiet", "--days-off"):
                    var daysOff = new List<DateOnly>();
                    foreach (var part in Value(name, ref i, arg).Split(',', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries))
                        daysOff.Add(DateOnly.TryParseExact(part, "yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture,
                            System.Globalization.DateTimeStyles.None, out var day)
                            ? day
                            : throw new ArgumentsException($"argument --days-off: expected dates as YYYY-MM-DD, comma-separated, not '{part}'"));
                    options.DaysOff = [.. (options.DaysOff ?? []), .. daysOff];
                    break;
                case ("from", "--who"):
                    var who = Value(name, ref i, arg).Trim();
                    if (who.Length == 0)
                        throw new ArgumentsException("argument --who: expected a name or an email address");
                    options.Who.Add(who);
                    break;
                case ("from", "--since"):
                    options.Since.Add(Value(name, ref i, arg));
                    break;
                case ("from", "--in"):
                    options.In = Value(name, ref i, arg);
                    break;
                case ("unanswered" or "quiet" or "from", "--json"):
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

        // from: --who and --since, paired in order (or one --since for every --who); or --in FILE, read when it runs.
        static List<TeamsPost.Commands.FromRequest>? FromArguments(Options options)
        {
            if (options.In is not null)
            {
                if (options.Who.Count + options.Since.Count > 0)
                    throw new ArgumentsException("argument --in: not with --who or --since (one or the other)");
                return null;
            }
            if (options.Who.Count == 0)
                throw new ArgumentsException("from needs --who NAME --since DATE (again for each person), or --in FILE");
            if (options.Who.Count > TeamsPost.Commands.MaxFromPeople)
                throw new ArgumentsException($"argument --who: up to {TeamsPost.Commands.MaxFromPeople} people");
            if (options.Since.Count == 0)
                throw new ArgumentsException("argument --since: required (a date, YYYY-MM-DD, or a time)");
            if (options.Since.Count != 1 && options.Since.Count != options.Who.Count)
                throw new ArgumentsException($"argument --since: give one for every --who, or one after each ({options.Who.Count} --who, {options.Since.Count} --since)");
            var since = options.Since.Select(text => TeamsPost.Commands.ParseSince(text)
                ?? throw new ArgumentsException($"argument --since: expected a date (YYYY-MM-DD) or a time (2026-11-20T09:00:00Z), not '{text}'")).ToList();
            return options.Who.Select((who, n) => new TeamsPost.Commands.FromRequest(who, since[options.Since.Count == 1 ? 0 : n])).ToList();
        }

        static int Days(string name, string text) =>
            int.TryParse(text, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out var days)
            && days is >= 1 and <= QuietSettings.MaxDays
                ? days
                : throw new ArgumentsException($"argument {name}: expected a number from 1 to {QuietSettings.MaxDays}, not '{text}'");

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
            case "post" when options.People is not null:
                if (options.Chat is not null)
                    throw new ArgumentsException("argument --people: not with --chat (one or the other)");
                if (positional.Count > 1)
                    throw new ArgumentsException("argument --people: not with a target (post --people \"A, B\" <file.md>)");
                if (options.Topic is not null && options.People.Count == 1)
                    throw new ArgumentsException("argument --topic: a one-to-one chat has no name; --topic goes with two or more --people");
                options.File = Take("file");
                break;
            case "post" when options.Chat is not null:
                if (options.Topic is not null)
                    throw new ArgumentsException("argument --topic: goes with --people");
                options.File = Take("file");
                break;
            case "post":
                if (options.Topic is not null)
                    throw new ArgumentsException("argument --topic: goes with --people");
                if (options.Attach.Count > 0 || options.External)
                    throw new ArgumentsException("--attach, --name and --external go with --chat <chat id> or --people");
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
            case "from":
                options.FromRequests = FromArguments(options);
                break;
        }
        if (positional.Count > 0)
            throw new ArgumentsException($"unrecognized arguments: {string.Join(" ", positional)}");
        if (options.Attach.Count == 0 && options.External && options.People is null)
            throw new ArgumentsException("--external goes with --attach or --people");
        if (options.AllowTerms.Count + options.Allow.Count > 0)
        {
            var flag = options.AllowTerms.Count > 0 ? "--allow-term" : "--allow";
            if (!options.Yes)
                throw new ArgumentsException($"argument {flag}: goes with --yes (an override is for one send, by hand); the preview shows what's found");
            if (options.By == Actor.Auto)
                throw new ArgumentsException($"argument {flag}: an override is only ever by hand, not with --by auto");
        }
        return options;
    }
}
