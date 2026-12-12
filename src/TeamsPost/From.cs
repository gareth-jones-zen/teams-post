using System.Globalization;
using System.Text;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using M365Graph;

namespace TeamsPost;

/// <summary>from: for each person named (with a date), the chat messages they've written to the signed-in person
/// since then: "written to you since" for a waiting-for. Reads only (0.13.0).</summary>
public static partial class Commands
{
    /// <summary>The most people one run looks for.</summary>
    public const int MaxFromPeople = 100;

    /// <summary>How far back it reads at most: an older date reads from this many days ago (clamped).</summary>
    public const int MaxFromDays = 90;

    /// <summary>The newest messages listed for each person (count says how many there were).</summary>
    internal const int FromMessagesShown = 20;

    /// <summary>Pages of 50 read from each chat: a chat with more messages since than this is listed as truncated.</summary>
    internal const int FromPages = 10;

    /// <summary>A person to look for: who (a display name, or an email address), since when, and optionally the chat
    /// an ask of theirs was made in (any message of theirs there counts, mention or not), with the caller's own
    /// ref passed back as it came.</summary>
    public sealed record FromRequest(string Who, DateTimeOffset Since, string? Chat = null, JsonNode? Ref = null);

    /// <summary>A person as found: their name, email and user id.</summary>
    public sealed record FoundPerson(string? Name, string? Email, string UserId);

    /// <summary>How a who was resolved: resolved (Person), ambiguous (Candidates) or unresolved; how (directory or
    /// chats), whether by a close match of the name, and why not.</summary>
    private sealed record Resolution(string Status, string? Match, bool Close, FoundPerson? Person, IReadOnlyList<FoundPerson> Candidates,
        string? Why)
    {
        public static Resolution Found(FoundPerson person, string match, bool close) => new("resolved", match, close, person, [], null);

        public static Resolution Several(IReadOnlyList<FoundPerson> people, string match, string why) => new("ambiguous", match, false, null, people, why);

        public static Resolution None(string why) => new("unresolved", null, false, null, [], why);
    }

    /// <summary>One message to the signed-in person: where, why it counts (direct, thread, mention, named), and its
    /// preview (null when sensitive).</summary>
    private sealed record FromMessage(ChatSummary Chat, string ChatName, ChatMessage Message, string Why, bool Sensitive, string? Text);

    [GeneratedRegex(@"^\d{4}-\d{2}-\d{2}\z", RegexOptions.CultureInvariant)]
    private static partial Regex DateOnlyPattern();

    [GeneratedRegex(@"^\d{4}-\d{2}-\d{2}[T ]\d{2}:\d{2}", RegexOptions.CultureInvariant)]
    private static partial Regex TimePattern();

    /// <summary>A since: a date (YYYY-MM-DD, from the start of that day, local time) or a time (ISO 8601; local when
    /// it gives no offset). Null when it's neither.</summary>
    public static DateTimeOffset? ParseSince(string text)
    {
        text = text.Trim();
        if (DateOnlyPattern().IsMatch(text))
        {
            if (!DateOnly.TryParseExact(text, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var day))
                return null;
            var midnight = day.ToDateTime(TimeOnly.MinValue);
            return new DateTimeOffset(midnight, TimeZoneInfo.Local.GetUtcOffset(midnight));
        }
        return TimePattern().IsMatch(text)
               && DateTimeOffset.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.AssumeLocal, out var at)
            ? at
            : null;
    }

    private static readonly string[] FromKeys = ["who", "since", "chat", "ref"];

    /// <summary>from --in FILE: a JSON list of {"who", "since", "chat" (optional), "ref" (optional, any JSON, passed
    /// back)}. Throws UsageException naming what's wrong.</summary>
    public static IReadOnlyList<FromRequest> ReadFromFile(string file)
    {
        JsonNode? root;
        try
        {
            root = JsonNode.Parse(File.ReadAllText(file), documentOptions: new JsonDocumentOptions { AllowTrailingCommas = true });
        }
        catch (Exception error) when (error is FileNotFoundException or DirectoryNotFoundException)
        {
            throw new UsageException($"--in: no file at {file}.");
        }
        catch (JsonException error)
        {
            throw new UsageException($"--in: {file} isn't JSON: {error.Message}");
        }
        if (root is not JsonArray list)
            throw new UsageException($"--in: {file} must be a JSON list: [{{\"who\": \"Alex Morgan\", \"since\": \"2026-11-20\"}}, ...].");
        var requests = new List<FromRequest>();
        for (var i = 0; i < list.Count; i++)
        {
            var where = $"--in: {file}, item {i + 1}";
            if (list[i] is not JsonObject item)
                throw new UsageException($"{where} must be an object with who and since.");
            foreach (var (key, _) in item)
                if (!FromKeys.Contains(key))
                    throw new UsageException($"{where}: unknown key '{key}' (known: {string.Join(", ", FromKeys)}).");
            var who = item["who"] is JsonValue w && w.TryGetValue<string>(out var whoText) && whoText.Trim().Length > 0
                ? whoText.Trim()
                : throw new UsageException($"{where}: who must be a name or an email address.");
            var sinceText = item["since"] is JsonValue s && s.TryGetValue<string>(out var t) ? t : null;
            var since = sinceText is null ? null : ParseSince(sinceText);
            if (since is null)
                throw new UsageException($"{where}: since must be a date (YYYY-MM-DD) or a time (2026-11-20T09:00:00Z), not {item["since"]?.ToJsonString() ?? "missing"}.");
            string? chat = null;
            if (item["chat"] is { } c)
            {
                chat = c is JsonValue cv && cv.TryGetValue<string>(out var chatText) ? chatText
                    : throw new UsageException($"{where}: chat must be a chat id.");
                CheckChatId(chat);
            }
            requests.Add(new FromRequest(who, since.Value, chat, item["ref"]?.DeepClone()));
        }
        if (requests.Count == 0)
            throw new UsageException($"--in: {file} names no one.");
        if (requests.Count > MaxFromPeople)
            throw new UsageException($"--in: {file} names {requests.Count} people; up to {MaxFromPeople} a run.");
        return requests;
    }

    /// <summary>from: each person resolved (the directory first, by lookup_scope, never asking in a browser; then the
    /// people in the chats read, when the directory doesn't know them or can't be read), then every chat active since
    /// the earliest date read back to it, and for each person their messages since their date that were written to
    /// the signed-in person: any in a one-to-one, and in a group or meeting chat only those that @mention them (or,
    /// in a group chat, name them), as quiet asks; plus any in the request's own chat. System events, apps and bots,
    /// and deleted messages don't count; [unanswered] skip_chats are left out (a request's own chat isn't). Texts
    /// matching [quiet] personnel_patterns or never_terms are withheld.</summary>
    public static int From(Session session, IReadOnlyList<FromRequest> requests, bool json)
    {
        var quiet = session.Config.Quiet;
        var skips = session.Config.Unanswered;
        var now = session.Now();
        var floor = now.AddDays(-MaxFromDays);
        var chat = session.Chat();
        var (me, myName) = chat.Me();

        // 1. The directory: exact, then close (same surname, a first name that starts the other's), silently.
        var resolved = new Dictionary<string, Resolution>(StringComparer.OrdinalIgnoreCase);
        string? directoryProblem = null;
        foreach (var who in requests.Select(r => r.Who).Distinct(StringComparer.OrdinalIgnoreCase))
        {
            try
            {
                if (FromDirectory(chat, who, me) is { } found)
                    resolved[who] = found;
            }
            catch (Exception error) when (error is SignInNeededException or GraphRefusedException)
            {
                directoryProblem = FirstLine(error.Message);
                break;
            }
        }

        // 2. Every chat active since the earliest date, read back to it.
        DateTimeOffset ReadFrom(FromRequest r) => r.Since < floor ? floor : r.Since;
        var readFrom = requests.Min(ReadFrom);
        var threads = requests.Select(r => r.Chat).OfType<string>().ToHashSet(StringComparer.Ordinal);
        var read = new List<(ChatSummary Chat, ChatMessage Message)>();
        var unreadable = new List<string>();
        var truncated = new List<string>();
        foreach (var summary in chat.ChatsSince(readFrom))
        {
            if (summary.Last?.CreatedAt is not { } lastAt || lastAt < readFrom)
                continue;
            if (!threads.Contains(summary.Id) && skips.SkipChats.Any(s => s.ChatId is not null && s.Matches(summary.Id, "")))
                continue;
            IReadOnlyList<ChatMessage> messages;
            bool complete;
            try
            {
                (messages, complete) = chat.MessagesSince(summary.Id, readFrom, FromPages);
            }
            catch (GraphRefusedException error)
            {
                unreadable.Add($"{summary.Topic ?? summary.Id} ({error.Status})");
                continue;
            }
            if (!complete)
                truncated.Add(summary.Topic ?? summary.Id);
            foreach (var message in messages)
                if (message.ByPerson && message.FromUserId != me && message.CreatedAt >= readFrom)
                    read.Add((summary, message));
        }

        // Members are read only where needed (an email to match, a group chat's name), once a chat.
        var members = new Dictionary<string, IReadOnlyList<ChatMember>?>(StringComparer.Ordinal);
        IReadOnlyList<ChatMember>? MembersOf(string chatId)
        {
            if (!members.TryGetValue(chatId, out var list))
            {
                try
                {
                    list = chat.Members(chatId);
                }
                catch (GraphRefusedException)
                {
                    list = null;
                }
                members[chatId] = list;
            }
            return list;
        }

        // 3. Anyone the directory didn't settle: the people who wrote in those chats.
        foreach (var who in requests.Select(r => r.Who).Distinct(StringComparer.OrdinalIgnoreCase))
        {
            if (resolved.TryGetValue(who, out var known) && known.Status != "unresolved")
                continue;
            var fromChats = FromChats(who, read, MembersOf);
            resolved[who] = fromChats ?? known ?? Resolution.None(directoryProblem is null
                ? $"not in the directory, and no one of that {(IsEmail(who) ? "address" : "name")} has written in your chats since {Day(readFrom)}"
                : $"the directory couldn't be read ({directoryProblem}), and no one of that {(IsEmail(who) ? "address" : "name")} has written in your chats since {Day(readFrom)}");
        }

        // 4. Each request's messages.
        var titles = new Dictionary<string, string>(StringComparer.Ordinal);
        string Title(ChatSummary summary, ChatMessage message)
        {
            if (summary.Topic is { Length: > 0 } topic)
                return topic;
            if (summary.ChatType == "oneOnOne")
                return message.From ?? "(someone)";
            if (!titles.TryGetValue(summary.Id, out var title))
                titles[summary.Id] = title = MembersOf(summary.Id) is { } list
                    ? string.Join(", ", list.Where(m => m.UserId != me).Select(m => m.Name ?? "?").Take(4))
                    : $"({ChatTypeName(summary.ChatType)})";
            return title;
        }
        var answers = new List<(FromRequest Request, Resolution Resolution, DateTimeOffset ReadFrom, List<FromMessage> Messages)>();
        foreach (var request in requests)
        {
            var resolution = resolved[request.Who];
            var since = ReadFrom(request);
            var found = new List<FromMessage>();
            if (resolution.Person is { } person)
                foreach (var (summary, message) in read)
                {
                    if (message.FromUserId != person.UserId || message.CreatedAt < since)
                        continue;
                    var text = TextOf(message.Html);
                    var thread = summary.Id == request.Chat;
                    var why = summary.ChatType == "oneOnOne" ? "direct"
                        : thread ? "thread"
                        : message.Mentions.Any(m => m.UserId == me) ? "mention"
                        : summary.ChatType == "group" && Named(myName, text) ? "named"
                        : null;
                    if (why is null)
                        continue;
                    var title = Title(summary, message);
                    if (!thread && skips.SkipChats.Any(s => s.Name is not null && s.Matches(summary.Id, title)))
                        continue;
                    var sensitive = quiet.Sensitive(text, summary.Topic);
                    found.Add(new FromMessage(summary, title, message, why, sensitive,
                        sensitive ? null : Trim(text.Replace('\n', ' '), ContactTextLimit)));
                }
            answers.Add((request, resolution, since, found.OrderByDescending(f => f.Message.CreatedAt).ToList()));
        }

        if (json)
            WriteFromJson(session.Out, now, readFrom, directoryProblem, answers, unreadable, truncated);
        else
            WriteFrom(session.Out, readFrom, directoryProblem, answers, unreadable, truncated);
        return 0;
    }

    private static bool IsEmail(string who) => who.Contains('@', StringComparison.Ordinal);

    private static string FirstLine(string text) => text.Split('\n', 2)[0].Trim();

    private static string Day(DateTimeOffset at) => at.ToLocalTime().ToString("ddd d MMM", CultureInfo.InvariantCulture);

    private static FoundPerson Person(DirectoryUser user) => new(user.Name, user.Mail ?? user.Upn, user.Id);

    /// <summary>The directory's answer for who, or null when it knows no one by that name or address.</summary>
    private static Resolution? FromDirectory(TeamsChat chat, string who, string me)
    {
        var exact = chat.FindUsers(who, silent: true);
        if (exact.Count == 1)
            return exact[0].Id == me ? Resolution.None("that's you") : Resolution.Found(Person(exact[0]), "directory", false);
        if (exact.Count > 1)
            return Resolution.Several(exact.Select(Person).ToList(), "directory", $"{exact.Count} people in the directory {(IsEmail(who) ? "have that address" : "are called that")}");
        if (IsEmail(who) || NameParts(who) is not { } parts)
            return null;
        var close = chat.UsersWithSurname(parts.Surname).Where(u => u.Id != me && CloseName(parts, u.Name)).ToList();
        return close.Count switch
        {
            0 => null,
            1 => Resolution.Found(Person(close[0]), "directory", true),
            _ => Resolution.Several(close.Select(Person).ToList(), "directory", $"{close.Count} people in the directory have a name like that"),
        };
    }

    /// <summary>Who, from the people who wrote in the chats read: by email (the chats' members), or by name, exactly
    /// and then closely. Null when no one there matches. (The signed-in person's own messages aren't among them.)</summary>
    private static Resolution? FromChats(string who, List<(ChatSummary Chat, ChatMessage Message)> read,
        Func<string, IReadOnlyList<ChatMember>?> membersOf)
    {
        var writers = read.Where(r => r.Message.FromUserId is not null)
            .GroupBy(r => r.Message.FromUserId!, StringComparer.OrdinalIgnoreCase)
            .Select(g => (Id: g.Key, Name: g.Select(r => r.Message.From).FirstOrDefault(n => n is { Length: > 0 }), Chats: g.Select(r => r.Chat.Id).Distinct().ToList()))
            .ToList();
        if (IsEmail(who))
        {
            foreach (var writer in writers)
                foreach (var chatId in writer.Chats)
                    if (membersOf(chatId)?.FirstOrDefault(m => m.UserId == writer.Id) is { } member
                        && string.Equals(member.Email, who, StringComparison.OrdinalIgnoreCase))
                        return Resolution.Found(new FoundPerson(member.Name ?? writer.Name, member.Email, writer.Id), "chats", false);
            return null;
        }
        var exact = writers.Where(w => string.Equals(w.Name?.Trim(), who, StringComparison.OrdinalIgnoreCase)).ToList();
        var close = false;
        if (exact.Count == 0 && NameParts(who) is { } parts)
        {
            exact = writers.Where(w => w.Name is not null && CloseName(parts, w.Name)).ToList();
            close = true;
        }
        FoundPerson Found((string Id, string? Name, List<string> Chats) w) =>
            new(w.Name, w.Chats.Select(membersOf).Select(list => list?.FirstOrDefault(m => m.UserId == w.Id)?.Email).FirstOrDefault(e => e is not null), w.Id);
        return exact.Count switch
        {
            0 => null,
            1 => Resolution.Found(Found(exact[0]), "chats", close),
            _ => Resolution.Several(exact.Select(Found).ToList(), "chats", $"{exact.Count} people who wrote in your chats have a name like that"),
        };
    }

    /// <summary>A name's first name and surname (its first and last words); null for a single word.</summary>
    private static (string First, string Surname)? NameParts(string name)
    {
        var words = name.Split(' ', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
        return words.Length >= 2 ? (words[0], words[^1]) : null;
    }

    /// <summary>Whether a display name is close to the name asked for: the same surname (its last word, or the word
    /// before a bracketed suffix such as "(Contractor)"), and first names of at least three letters where one starts
    /// the other (Dan and Daniel, Sam and Samantha), ignoring case.</summary>
    private static bool CloseName((string First, string Surname) wanted, string displayName)
    {
        var plain = Regex.Replace(displayName, @"\s*\([^)]*\)\s*$", "", RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));
        if (NameParts(plain) is not { } parts)
            return false;
        if (!string.Equals(parts.Surname, wanted.Surname, StringComparison.OrdinalIgnoreCase))
            return false;
        var (a, b) = (wanted.First, parts.First);
        return Math.Min(a.Length, b.Length) >= 3
               && (a.StartsWith(b, StringComparison.OrdinalIgnoreCase) || b.StartsWith(a, StringComparison.OrdinalIgnoreCase));
    }

    private static JsonObject? PersonJson(FoundPerson? p) =>
        p is null ? null : new JsonObject { ["name"] = p.Name, ["email"] = p.Email, ["user_id"] = p.UserId };

    private static void WriteFromJson(TextWriter output, DateTimeOffset now, DateTimeOffset readFrom, string? directoryProblem,
        List<(FromRequest Request, Resolution Resolution, DateTimeOffset ReadFrom, List<FromMessage> Messages)> answers,
        List<string> unreadable, List<string> truncated)
    {
        var people = new JsonArray();
        foreach (var (request, resolution, from, messages) in answers)
        {
            var item = new JsonObject { ["who"] = request.Who };
            if (request.Ref is not null)
                item["ref"] = request.Ref.DeepClone();
            item["since"] = Iso(request.Since);
            item["read_from"] = Iso(from);
            item["clamped"] = from > request.Since;
            if (request.Chat is not null)
                item["chat"] = request.Chat;
            item["status"] = resolution.Status;
            item["match"] = resolution.Match;
            item["close"] = resolution.Close;
            item["person"] = PersonJson(resolution.Person);
            item["candidates"] = new JsonArray(resolution.Candidates.Select(c => (JsonNode?)PersonJson(c)).ToArray());
            item["why"] = resolution.Why;
            item["count"] = messages.Count;
            item["latest"] = messages.Count > 0 ? Iso(messages[0].Message.CreatedAt!.Value) : null;
            item["messages"] = new JsonArray(messages.Take(FromMessagesShown).Select(m => (JsonNode)new JsonObject
            {
                ["channel"] = "chat",
                ["when"] = Iso(m.Message.CreatedAt!.Value),
                ["chat"] = m.Chat.Id,
                ["chat_name"] = m.ChatName,
                ["chat_type"] = m.Chat.ChatType,
                ["message"] = m.Message.Id,
                ["link"] = MessageLink(m.Chat.Id, m.Message.Id),
                ["why"] = m.Why,
                ["sensitive"] = m.Sensitive,
                ["text"] = m.Text,
            }).ToArray());
            people.Add((JsonNode)item);
        }
        var root = new JsonObject
        {
            ["channel"] = "chat",
            ["now"] = Iso(now),
            ["read_from"] = Iso(readFrom),
            ["directory"] = directoryProblem is null ? "read" : "unavailable: " + directoryProblem,
            ["people"] = people,
            ["unreadable"] = new JsonArray(unreadable.Select(u => (JsonNode?)JsonValue.Create(u)).ToArray()),
            ["truncated"] = new JsonArray(truncated.Select(u => (JsonNode?)JsonValue.Create(u)).ToArray()),
        };
        using var stream = new MemoryStream();
        using (var writer = new Utf8JsonWriter(stream, new JsonWriterOptions { Indented = true, Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping }))
            root.WriteTo(writer);
        output.WriteLine(Encoding.UTF8.GetString(stream.ToArray()));
    }

    private static void WriteFrom(TextWriter output, DateTimeOffset readFrom, string? directoryProblem,
        List<(FromRequest Request, Resolution Resolution, DateTimeOffset ReadFrom, List<FromMessage> Messages)> answers,
        List<string> unreadable, List<string> truncated)
    {
        var wrote = answers.Count(a => a.Messages.Count > 0);
        output.WriteLine($"Written to you since: {wrote} of {answers.Count} {(answers.Count == 1 ? "person has" : "people have")} written in your chats (read from {When(readFrom)}).");
        if (directoryProblem is not null)
            output.WriteLine($"(The directory couldn't be read, so names were matched against the people in your chats: {directoryProblem})");
        foreach (var (request, resolution, from, messages) in answers)
        {
            output.WriteLine();
            var since = $"since {Day(request.Since)}" + (from > request.Since ? $" (read from {Day(from)}, the most it reads back)" : "");
            switch (resolution.Status)
            {
                case "unresolved":
                    output.WriteLine($"{request.Who}: not found: {resolution.Why}.");
                    continue;
                case "ambiguous":
                    output.WriteLine($"{request.Who}: ambiguous: {resolution.Why}: "
                                     + string.Join("; ", resolution.Candidates.Select(c => $"{c.Name} ({c.Email ?? c.UserId})")) + ". Give their email address.");
                    continue;
            }
            var person = resolution.Person!;
            var named = string.Equals(person.Name, request.Who, StringComparison.OrdinalIgnoreCase) ? request.Who : $"{request.Who} (as {person.Name})";
            output.WriteLine($"{named}, {since}: {(messages.Count == 0 ? "nothing" : $"{messages.Count} message{(messages.Count == 1 ? "" : "s")}")}");
            foreach (var m in messages.Take(FromMessagesShown))
            {
                output.WriteLine($"  {When(m.Message.CreatedAt)}  {m.ChatName}  ({ChatTypeName(m.Chat.ChatType)}; {m.Why})");
                output.WriteLine(m.Sensitive ? "    (sensitive: the text isn't shown)" : "    " + m.Text);
                output.WriteLine($"    {MessageLink(m.Chat.Id, m.Message.Id)}");
            }
            if (messages.Count > FromMessagesShown)
                output.WriteLine($"  ... and {messages.Count - FromMessagesShown} older");
        }
        if (truncated.Count > 0)
        {
            output.WriteLine();
            output.WriteLine($"Read only the newest {FromPages * 50} messages since then in: {string.Join("; ", truncated)}");
        }
        if (unreadable.Count > 0)
        {
            output.WriteLine();
            output.WriteLine($"Couldn't read {unreadable.Count} chat{(unreadable.Count == 1 ? "" : "s")}: {string.Join("; ", unreadable)}");
        }
    }
}
