using System.Text;
using System.Text.RegularExpressions;
using PyCompat;
using Tomlyn;
using Tomlyn.Model;
using ReviewQueue;
using WinBackground;

namespace TeamsPost;

/// <summary>Settings that can't be used, or a request that can't be met: the command line reports the message and
/// exits 2.</summary>
public class UsageException(string message) : Exception(message);

/// <summary>Where a target posts. Only a group chat for now; a channel target is recognised so the settings can say
/// so clearly, and so adding channels later doesn't change the shape of the file.</summary>
public abstract record Destination;

/// <summary>A Teams chat (group or one-to-one), by its id ("19:...@thread.v2").</summary>
public sealed record ChatDestination(string ChatId) : Destination;

/// <summary>A channel in a team (planned; needs ChannelMessage.Send).</summary>
public sealed record ChannelDestination(string TeamId, string ChannelId) : Destination;

public enum Mention
{
    None,
    Everyone,
}

/// <summary>A chat unanswered leaves out: by its id, or a regular expression matched against its name (the topic, or
/// the other person's name in a one-to-one).</summary>
public sealed record SkipChat(string? ChatId, Regex? Name)
{
    public bool Matches(string chatId, string title) =>
        ChatId is not null ? string.Equals(ChatId, chatId, StringComparison.OrdinalIgnoreCase) : Name!.IsMatch(title);
}

/// <summary>[unanswered]: how far back to look (hours, or working days counted back from now, Monday to Friday), and
/// the chats and senders to leave out (a sender by display name, case ignored, or user id).</summary>
public sealed record UnansweredSettings
{
    public const int DefaultHours = 48;

    public int? Hours { get; init; } = DefaultHours;
    public int? WorkingDays { get; init; }
    public IReadOnlyList<SkipChat> SkipChats { get; init; } = [];
    public IReadOnlyList<string> SkipSenders { get; init; } = [];

    /// <summary>The start of the window: hours back, or that many working days back (same time of day).</summary>
    public static DateTimeOffset Since(DateTimeOffset now, int? hours, int? workingDays)
    {
        if (workingDays is not { } days)
            return now.AddHours(-(hours ?? DefaultHours));
        var at = now;
        for (var counted = 0; counted < days;)
        {
            at = at.AddDays(-1);
            if (at.DayOfWeek is not (DayOfWeek.Saturday or DayOfWeek.Sunday))
                counted++;
        }
        return at;
    }

    public bool SkipsSender(string? name, string? userId) =>
        SkipSenders.Any(s => string.Equals(s, name, StringComparison.OrdinalIgnoreCase) || string.Equals(s, userId, StringComparison.OrdinalIgnoreCase));
}

public sealed record Target(string Name, Destination Destination, Mention Mention)
{
    /// <summary>The chat id. Throws UsageException for a channel target, which isn't supported yet.</summary>
    public string ChatId => Destination is ChatDestination chat
        ? chat.ChatId
        : throw new UsageException($"[target.{Name}] is a channel: posting to channels isn't supported yet (only chats).");
}

/// <summary>The settings file.
///
///     login_hint = "you@example.com"
///     tenant = "organizations"            # or a tenant id
///     msal_cache = "..."                  # optional: share another tool's sign-in cache
///     state_file = "..."                  # optional; default %LOCALAPPDATA%\teams-post\posts.json
///     log_file = "..."                    # optional; default %LOCALAPPDATA%\teams-post\teams-post.log
///     draft_marker = "[DRAFT]"            # a file containing this is refused ("" for no check)
///     strip_frontmatter = true            # a leading --- YAML --- block is ignored
///     lookup_scope = "User.ReadBasic.All" # optional: the permission post --people looks people up with
///     pause_file = "..."                  # optional, usually from the base: right-hand's pause switch
///     org_domains = ["example.com"]       # optional, usually from the base: the organisation's email domains
///     journal_file = "..."                # optional, usually from the base: overrides are recorded there
///     owner_folder = "..."                # optional; default the settings file's folder's parent
///     [review]                            # optional: held unattended sends are raised there
///
///     [target.marketing]
///     chat = "19:...@thread.v2"
///     [target.general]
///     chat = "19:...@thread.v2"
///     mention = "everyone"                # optional: the post starts with @Everyone
///
/// The file is read strictly: an unknown key, a key given twice or a value of the wrong type is an error that names
/// the setting. Paths may use ~ and %VARIABLES%; a relative path is relative to the settings file.</summary>
public sealed partial class Config
{
    public const string EnvConfig = "TEAMS_POST_CONFIG";

    // Explicit "\n" (a raw literal would take the .cs file's line endings), written with CRLF.
    public const string Template =
        "# teams-post settings. See the README.\n" +
        "# base = \"base-config.toml\"        # settings shared with other tools\n" +
        "# login_hint = \"you@example.com\"\n" +
        "# tenant = \"organizations\"          # or your organisation's tenant id\n" +
        "# msal_cache = \"...\"                # another tool's token cache, to share its sign-in\n" +
        "# state_file = \"...\"                # default %LOCALAPPDATA%\\teams-post\\posts.json\n" +
        "# log_file = \"...\"                  # default %LOCALAPPDATA%\\teams-post\\teams-post.log\n" +
        "# draft_marker = \"[DRAFT]\"          # a file containing this is refused (\"\" for no check)\n" +
        "# strip_frontmatter = true          # a leading --- YAML --- block is ignored\n" +
        "# lookup_scope = \"User.ReadBasic.All\" # the permission post --people looks people up with (User.Read.All works too)\n" +
        "\n" +
        "# The write door: every post, reply and edit is checked against right-hand's pause and the outbound guard\n" +
        "# (outbound-guard-kit.toml beside this file, which `teams-post config` writes if it's missing). See the README.\n" +
        "# pause_file = \"...\"                # right-hand's pause switch (%EA_LOCAL%/pause.json); none: never paused\n" +
        "# org_domains = [\"example.com\"]     # your organisation's email domains; none: every chat counts as external\n" +
        "# journal_file = \"...\"              # the activity journal: each override by hand is a line\n" +
        "# owner_folder = \"...\"              # the folder whose team/, me/ and reviews/ hold personnel files (default: ..)\n" +
        "# [review]                          # held unattended sends (--by auto) become review items\n" +
        "# file = \"%LOCALAPPDATA%/my-tools/review.json\"\n" +
        "\n" +
        "# One table per place you post to. The chat id is in the chat's link in Teams (19:...@thread.v2).\n" +
        "# [target.team]\n" +
        "# chat = \"19:0123456789abcdef0123456789abcdef@thread.v2\"\n" +
        "# mention = \"everyone\"              # optional: start the post with @Everyone\n" +
        "\n" +
        "# What `unanswered` looks at (all optional).\n" +
        "# [unanswered]\n" +
        "# hours = 48                        # how far back; or working_days = 2 (Monday to Friday), not both\n" +
        "# skip_chats = []                   # chat ids, or regular expressions matched against a chat's name\n" +
        "# skip_senders = []                 # display names (case ignored) or user ids\n" +
        "\n" +
        "# What `quiet` looks at: your own asks in chats with no reply (all optional; it reads only).\n" +
        "# [quiet]\n" +
        "# min_working_days = 2              # quiet for at least this long (Monday to Friday)\n" +
        "# max_working_days = 15             # and asked no longer ago than this\n" +
        "# require_signal = true             # a \"?\", a request phrase or an @mention, or it isn't an ask\n" +
        "# max_recipients = 3                # more people asked than this is a crowd, not an ask\n" +
        "# external = false                  # asks of people outside your organisation\n" +
        "# request_phrases = [...]           # regular expressions (case ignored); see the README for the defaults\n" +
        "# skip_phrases = [...]              # an FYI: \"no need to reply\", \"nothing needed\", ...\n" +
        "# personnel_patterns = [...]        # a match keeps the text out: review, performance, sickness, ...\n" +
        "# never_terms = []                  # need-to-know terms: a match keeps the text out too\n";

    /// <summary>Every top-level setting: the strict check's list, and what a base file may supply.</summary>
    public static readonly string[] KnownKeys =
        ["login_hint", "tenant", "msal_cache", "state_file", "log_file", "draft_marker", "strip_frontmatter", "lookup_scope", "target", "unanswered", "quiet",
         Settling.SettingName, Pause.SettingName, BackgroundTools.Outbound.OutboundGuard.OrgDomainsSetting, "journal_file", "owner_folder", "review"];

    private static readonly string[] TopKeys = KnownKeys;

    private static readonly string[] TargetKeys = ["chat", "channel", "mention"];

    public required string Path { get; init; }
    public string? LoginHint { get; init; }
    public string Tenant { get; init; } = "organizations";
    public string? MsalCache { get; init; }
    public required string StateFile { get; init; }
    public required string LogFile { get; init; }
    public string DraftMarker { get; init; } = "[DRAFT]";
    public bool StripFrontmatter { get; init; } = true;

    /// <summary>The default lookup_scope: the narrowest permission that reads people's names and addresses.</summary>
    public const string DefaultLookupScope = "User.ReadBasic.All";

    /// <summary>lookup_scope: the delegated permission post --people looks people up in the directory with (0.10.1).
    /// User.ReadBasic.All by default; where that needs an admin and User.Read.All is already granted, User.Read.All
    /// (as calendar-report's lookup_scope).</summary>
    public string LookupScope { get; init; } = DefaultLookupScope;
    public IReadOnlyDictionary<string, Target> Targets { get; init; } = new Dictionary<string, Target>();
    public UnansweredSettings Unanswered { get; init; } = new();

    /// <summary>[quiet]: what `quiet` counts as an ask of yours with no reply (0.11.0).</summary>
    public QuietSettings Quiet { get; init; } = new();

    /// <summary>pause_file (usually from the base): right-hand's pause switch, read before every post, reply and edit
    /// (0.12.0). Null: never paused.</summary>
    public string? PauseFile { get; init; }

    /// <summary>org_domains (usually from the base): the organisation's email domains. A chat whose members' addresses
    /// are all in one is internal to the outbound guard; anyone else (or no domains at all) makes it external.</summary>
    public IReadOnlyList<string> OrgDomains { get; init; } = [];

    /// <summary>journal_file (usually from the base): the activity journal, where each override by hand is a line.
    /// Null: not journalled.</summary>
    public string? JournalFile { get; init; }

    /// <summary>owner_folder: the folder whose personnel folders (team/, me/, reviews/) the outbound guard holds a file
    /// from. Default: the settings file's folder's parent (the kit keeps settings in &lt;folder&gt;/config).</summary>
    public required string OwnerFolder { get; init; }

    /// <summary>[review]: where a held unattended send (--by auto) is raised (pause/held, outbound/held). Null: only
    /// logged.</summary>
    public ReviewSettings? Review { get; init; }

    /// <summary>The folder the settings file is in: the outbound guard's tiers are read from it.</summary>
    public string Folder => System.IO.Path.GetDirectoryName(Path)!;

    /// <summary>settle_minutes (usually from the base): how long after a wake or logon a read's network, sign-in or
    /// file-lock failure is retried quietly (0.7.0); 0 turns it off.</summary>
    public int SettleMinutes { get; init; } = Settling.DefaultMinutes;

    /// <summary>The target by name. Throws UsageException naming the ones there are.</summary>
    public Target TargetNamed(string name) =>
        Targets.TryGetValue(name, out var target)
            ? target
            : throw new UsageException($"No target called '{name}' in {Path} (there {(Targets.Count == 0 ? "are none" : "are: " + string.Join(", ", Targets.Keys))}).");

    /// <summary>The real environment; an empty name is no variable.</summary>
    public static string? Environment(string name) =>
        string.IsNullOrEmpty(name) || name.Contains('\0') ? null : System.Environment.GetEnvironmentVariable(name);

    /// <summary>%LOCALAPPDATA%\teams-post: the default state file and log.</summary>
    public static string Local(Func<string, string?>? env = null)
    {
        env ??= Environment;
        var local = env("LOCALAPPDATA");
        return PyPath.Pure(System.IO.Path.Combine(string.IsNullOrEmpty(local) ? PyPath.Home(env) : local, "teams-post"));
    }

    /// <summary>%APPDATA%\teams-post\config.toml.</summary>
    public static string DefaultPath(Func<string, string?>? env = null)
    {
        env ??= Environment;
        var appData = env("APPDATA");
        return PyPath.Pure(System.IO.Path.Combine(string.IsNullOrEmpty(appData) ? PyPath.Home(env) : appData, "teams-post", "config.toml"));
    }

    [GeneratedRegex(@"^[A-Za-z0-9_-]+\z", RegexOptions.CultureInvariant)]
    private static partial Regex TargetName();

    /// <summary>A chat or channel id goes into a URL path as it is, so it can't hold anything that would change the
    /// path.</summary>
    [GeneratedRegex(@"^[^\s/?#%\\]+\z", RegexOptions.CultureInvariant)]
    private static partial Regex PathSafe();

    /// <summary>The settings. Throws UsageException (a missing file included).</summary>
    public static Config Load(string? path = null, Func<string, string?>? env = null)
    {
        env ??= Environment;
        var given = !string.IsNullOrEmpty(path) ? path : env(EnvConfig) is { Length: > 0 } fromEnv ? fromEnv : DefaultPath(env);
        var full = PyPath.Resolve(given);
        if (!File.Exists(full))
            throw new UsageException($"No settings file at {full}. Run `teams-post config` to create one.");
        TomlTable raw;
        try
        {
            var text = PyStr.ReadText(full);
            if (text.StartsWith('﻿'))
                text = text[1..];
            var read = BaseSettings.Read(text, full, env, KnownKeys);
            raw = read.Raw;
            env = read.Env;   // the base's [paths], then the environment
        }
        catch (TomlException error)
        {
            throw new UsageException($"{full}: {error.Message.TrimEnd()}");
        }
        catch (FormatException error)   // the base file: the message names it
        {
            throw new UsageException(error.Message.TrimEnd());
        }
        catch (Exception error) when (error is not (IOException or UnauthorizedAccessException or UsageException))
        {
            throw new UsageException($"{full}: {error.Message.TrimEnd()}");
        }

        foreach (var key in raw.Keys)
            if (!TopKeys.Contains(key))
                throw new UsageException($"{full}: unknown setting '{key}' (known: {string.Join(", ", TopKeys)}).");

        int settleMinutes;
        try
        {
            settleMinutes = Settling.MinutesFrom(raw, full);
        }
        catch (FormatException error)
        {
            throw new UsageException(error.Message);
        }

        var folder = System.IO.Path.GetDirectoryName(full)!;
        var local = Local(env);
        var targets = new Dictionary<string, Target>(StringComparer.Ordinal);
        if (raw.TryGetValue("target", out var t))
        {
            if (t is not TomlTable table)
                throw new UsageException($"{full}: 'target' must be tables, [target.<name>].");
            foreach (var (name, value) in table)
                targets[name] = ReadTarget(full, name, value);
        }

        return new Config
        {
            Path = full,
            LoginHint = OptionalString(raw, "login_hint", full),
            Tenant = OptionalString(raw, "tenant", full) is { Length: > 0 } tenant ? tenant : "organizations",
            MsalCache = OptionalString(raw, "msal_cache", full) is { Length: > 0 } cache ? PathSetting(cache, folder, env) : null,
            StateFile = OptionalString(raw, "state_file", full) is { Length: > 0 } state
                ? PathSetting(state, folder, env) : PyPath.Pure(System.IO.Path.Combine(local, "posts.json")),
            LogFile = OptionalString(raw, "log_file", full) is { Length: > 0 } log
                ? PathSetting(log, folder, env) : PyPath.Pure(System.IO.Path.Combine(local, "teams-post.log")),
            DraftMarker = OptionalString(raw, "draft_marker", full) ?? "[DRAFT]",
            StripFrontmatter = !raw.TryGetValue("strip_frontmatter", out var strip) || strip switch
            {
                bool b => b,
                _ => throw new UsageException($"{full}: strip_frontmatter must be true or false."),
            },
            LookupScope = OptionalString(raw, "lookup_scope", full) is { Length: > 0 } scope
                ? scope.Any(char.IsWhiteSpace)
                    ? throw new UsageException($"{full}: lookup_scope must be one permission's name, such as \"User.Read.All\", not {Describe(scope)}.")
                    : scope
                : DefaultLookupScope,
            Targets = targets,
            Unanswered = raw.TryGetValue("unanswered", out var u) ? ReadUnanswered(full, u) : new UnansweredSettings(),
            Quiet = raw.TryGetValue("quiet", out var q) ? ReadQuiet(full, q) : new QuietSettings(),
            SettleMinutes = settleMinutes,
            PauseFile = OptionalString(raw, Pause.SettingName, full) is { Length: > 0 } pause ? PathSetting(pause, folder, env) : null,
            OrgDomains = ReadDomains(raw, full),
            JournalFile = OptionalString(raw, "journal_file", full) is { Length: > 0 } journal ? PathSetting(journal, folder, env) : null,
            OwnerFolder = OptionalString(raw, "owner_folder", full) is { Length: > 0 } owner
                ? PathSetting(owner, folder, env)
                : PyPath.Pure(System.IO.Path.GetDirectoryName(folder) ?? folder),
            Review = raw.TryGetValue("review", out var r) ? ReadReview(full, r, folder, env) : null,
        };
    }

    /// <summary>org_domains: a list of domains ("example.com"), each without spaces or an @.</summary>
    private static IReadOnlyList<string> ReadDomains(TomlTable raw, string file)
    {
        var key = BackgroundTools.Outbound.OutboundGuard.OrgDomainsSetting;
        if (!raw.TryGetValue(key, out var value))
            return [];
        if (value is not TomlArray array || array.Any(item => item is not string { Length: > 0 } d || d.Any(char.IsWhiteSpace) || d.Contains('@')))
            throw new UsageException($"{file}: {key} must be a list of domains, [\"example.com\"].");
        return array.Cast<string>().Select(d => d.Trim().ToLowerInvariant()).ToList();
    }

    /// <summary>[review]: the library's ReviewSettings, read strictly; source may be left out (teams-post's held items
    /// go under the door's own sources, pause and outbound).</summary>
    private static ReviewSettings ReadReview(string file, object? value, string folder, Func<string, string?> env)
    {
        if (value is TomlTable table && !table.ContainsKey("source"))
        {
            var copy = new TomlTable();
            foreach (var (k, v) in table)
                copy[k] = v;
            copy["source"] = "teams-post";
            value = copy;
        }
        try
        {
            return ReviewSettings.Read(value, file, path => PathSetting(path, folder, env));
        }
        catch (FormatException error)
        {
            throw new UsageException(error.Message);
        }
    }

    private static readonly string[] UnansweredKeys = ["hours", "working_days", "skip_chats", "skip_senders"];

    private static UnansweredSettings ReadUnanswered(string file, object? value)
    {
        var where = $"{file}: [unanswered]";
        if (value is not TomlTable table)
            throw new UsageException($"{where} must be a table.");
        foreach (var key in table.Keys)
            if (!UnansweredKeys.Contains(key))
                throw new UsageException($"{where}: unknown setting '{key}' (known: {string.Join(", ", UnansweredKeys)}).");
        int? Count(string key, int max)
        {
            if (!table.TryGetValue(key, out var v))
                return null;
            return v is long n && n >= 1 && n <= max
                ? (int)n
                : throw new UsageException($"{where}: {key} must be a whole number from 1 to {max}, not {Describe(v)}.");
        }
        IReadOnlyList<string> Strings(string key)
        {
            if (!table.TryGetValue(key, out var v))
                return [];
            if (v is not TomlArray array || array.Any(item => item is not string { Length: > 0 }))
                throw new UsageException($"{where}: {key} must be a list of strings, [\"...\", \"...\"].");
            return array.Cast<string>().ToList();
        }
        var hours = Count("hours", 24 * 31);
        var days = Count("working_days", 20);
        if (hours is not null && days is not null)
            throw new UsageException($"{where} has both hours and working_days: give one.");
        var skipChats = new List<SkipChat>();
        foreach (var entry in Strings("skip_chats"))
        {
            if (entry.StartsWith("19:", StringComparison.Ordinal) && PathSafe().IsMatch(entry))
            {
                skipChats.Add(new SkipChat(entry, null));
                continue;
            }
            try
            {
                skipChats.Add(new SkipChat(null, new Regex(entry, RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1))));
            }
            catch (ArgumentException error)
            {
                throw new UsageException($"{where}: skip_chats \"{entry}\" isn't a chat id (19:...) or a regular expression: {error.Message}");
            }
        }
        return new UnansweredSettings
        {
            Hours = hours ?? (days is null ? UnansweredSettings.DefaultHours : null),
            WorkingDays = days,
            SkipChats = skipChats,
            SkipSenders = Strings("skip_senders"),
        };
    }

    private static readonly string[] QuietKeys =
        ["min_working_days", "max_working_days", "require_signal", "max_recipients", "external", "request_phrases",
         "skip_phrases", "personnel_patterns", "never_terms"];

    private static QuietSettings ReadQuiet(string file, object? value)
    {
        var where = $"{file}: [quiet]";
        if (value is not TomlTable table)
            throw new UsageException($"{where} must be a table.");
        foreach (var key in table.Keys)
            if (!QuietKeys.Contains(key))
                throw new UsageException($"{where}: unknown setting '{key}' (known: {string.Join(", ", QuietKeys)}).");
        var d = new QuietSettings();
        int Count(string key, int min, int max, int fallback)
        {
            if (!table.TryGetValue(key, out var v))
                return fallback;
            return v is long n && n >= min && n <= max
                ? (int)n
                : throw new UsageException($"{where}: {key} must be a whole number from {min} to {max}, not {Describe(v)}.");
        }
        bool Flag(string key, bool fallback) =>
            !table.TryGetValue(key, out var v) ? fallback
            : v is bool b ? b
            : throw new UsageException($"{where}: {key} must be true or false, not {Describe(v)}.");
        IReadOnlyList<Regex> Patterns(string key, IReadOnlyList<Regex> fallback)
        {
            if (!table.TryGetValue(key, out var v))
                return fallback;
            if (v is not TomlArray array || array.Any(item => item is not string { Length: > 0 }))
                throw new UsageException($"{where}: {key} must be a list of regular expressions, [\"...\", \"...\"].");
            var patterns = new List<Regex>();
            foreach (var text in array.Cast<string>())
            {
                try
                {
                    patterns.Add(QuietSettings.Pattern(text));
                }
                catch (ArgumentException error)
                {
                    throw new UsageException($"{where}: {key} \"{text}\" isn't a regular expression: {error.Message}");
                }
            }
            return patterns;
        }
        var min = Count("min_working_days", 1, QuietSettings.MaxDays, d.MinWorkingDays);
        var max = Count("max_working_days", 1, QuietSettings.MaxDays, d.MaxWorkingDays);
        if (min > max)
            throw new UsageException($"{where}: min_working_days ({min}) is more than max_working_days ({max}).");
        return new QuietSettings
        {
            MinWorkingDays = min,
            MaxWorkingDays = max,
            RequireSignal = Flag("require_signal", d.RequireSignal),
            MaxRecipients = Count("max_recipients", 1, 50, d.MaxRecipients),
            External = Flag("external", d.External),
            RequestPhrases = Patterns("request_phrases", d.RequestPhrases),
            SkipPhrases = Patterns("skip_phrases", d.SkipPhrases),
            PersonnelPatterns = Patterns("personnel_patterns", d.PersonnelPatterns),
            NeverTerms = Patterns("never_terms", d.NeverTerms),
        };
    }

    private static Target ReadTarget(string file, string name, object? value)
    {
        var where = $"{file}: [target.{name}]";
        if (!TargetName().IsMatch(name))
            throw new UsageException($"{where}: a target's name can only use letters, digits, '-' and '_'.");
        if (value is not TomlTable table)
            throw new UsageException($"{where} must be a table (chat = \"...\").");
        foreach (var key in table.Keys)
            if (!TargetKeys.Contains(key))
                throw new UsageException($"{where}: unknown setting '{key}' (known: chat, mention; channel is planned).");

        var mention = Mention.None;
        if (table.TryGetValue("mention", out var m))
        {
            mention = m switch
            {
                "everyone" => Mention.Everyone,
                "none" or "" => Mention.None,
                _ => throw new UsageException($"{where}: mention must be \"everyone\" (or left out), not {Describe(m)}."),
            };
        }

        Destination destination;
        if (table.TryGetValue("channel", out var channel))
        {
            if (table.ContainsKey("chat"))
                throw new UsageException($"{where} has both chat and channel: give one.");
            if (channel is not TomlTable c || c.Keys.Except(["team", "channel"]).Any()
                || c.TryGetValue("team", out var team) is false || team is not string { Length: > 0 } teamId
                || c.TryGetValue("channel", out var ch) is false || ch is not string { Length: > 0 } channelId)
                throw new UsageException($"{where}: channel must be {{ team = \"<team id>\", channel = \"<channel id>\" }}.");
            destination = new ChannelDestination(teamId, channelId);
        }
        else if (table.TryGetValue("chat", out var chat))
        {
            if (chat is not string { Length: > 0 } chatId)
                throw new UsageException($"{where}: chat must be the chat's id, \"19:...@thread.v2\".");
            if (!PathSafe().IsMatch(chatId))
                throw new UsageException($"{where}: chat {Describe(chatId)} doesn't look like a chat id (\"19:...@thread.v2\").");
            destination = new ChatDestination(chatId);
        }
        else
            throw new UsageException($"{where} needs a chat (chat = \"19:...@thread.v2\").");

        return new Target(name, destination, mention);
    }

    private static string? OptionalString(TomlTable table, string key, string file) =>
        !table.TryGetValue(key, out var value) ? null
        : value is string s ? s
        : throw new UsageException($"{file}: {key} must be a string, not {Describe(value)}.");

    private static string Describe(object? value) => value switch
    {
        string s => $"\"{s}\"",
        bool b => b ? "true" : "false",
        TomlTable => "a table",
        TomlArray => "an array",
        null => "nothing",
        _ => Convert.ToString(value, System.Globalization.CultureInfo.InvariantCulture) ?? "?",
    };

    private static string PathSetting(string value, string folder, Func<string, string?> env)
    {
        var expanded = PyPath.ExpandVars(PyPath.ExpandUser(value, env), env);
        return PyPath.IsAbsolute(expanded) ? PyPath.Pure(expanded) : PyPath.ResolveAgainst(folder, expanded);
    }

    /// <summary>Create the settings file if it's missing (at path, or the default place), and return where it is.</summary>
    public static string CreateDefault(string? path = null, Func<string, string?>? env = null)
    {
        var target = !string.IsNullOrEmpty(path) ? PyPath.Resolve(path) : DefaultPath(env);
        if (!File.Exists(target))
        {
            Directory.CreateDirectory(System.IO.Path.GetDirectoryName(target)!);
            File.WriteAllText(target, PyStr.WindowsNewlines(Template), new UTF8Encoding(false));
        }
        return target;
    }
}
