using System.Globalization;
using System.Text;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;

namespace TeamsPost;

/// <summary>[quiet]: what `quiet` counts as an ask of the signed-in person's that has had no reply (0.11.0).</summary>
public sealed record QuietSettings
{
    /// <summary>The most working days either end of the window may be (the backtest looks 30 back).</summary>
    public const int MaxDays = 60;

    public int MinWorkingDays { get; init; } = 2;
    public int MaxWorkingDays { get; init; } = 15;
    public bool RequireSignal { get; init; } = true;
    public int MaxRecipients { get; init; } = 3;
    public bool External { get; init; }

    public IReadOnlyList<Regex> RequestPhrases { get; init; } = Patterns(DefaultRequestPhrases);
    public IReadOnlyList<Regex> SkipPhrases { get; init; } = Patterns(DefaultSkipPhrases);
    public IReadOnlyList<Regex> PersonnelPatterns { get; init; } = Patterns(DefaultPersonnelPatterns);
    public IReadOnlyList<Regex> NeverTerms { get; init; } = [];

    public static readonly string[] DefaultRequestPhrases =
    [
        @"\bcan you\b", @"\bcould you\b", @"\bwould you\b", @"\bplease\b", @"\blet me know\b", @"\bany update",
        @"\bwhen can\b",
        @"\bby (?:mon|tues|wednes|thurs|fri|satur|sun)day\b",
        @"\bby (?:today|tomorrow|tonight|eod|cob|end of (?:the )?(?:day|week|month)|next week)\b",
        @"\bby (?:the )?\d{1,2}(?:st|nd|rd|th)?\b",
    ];

    public static readonly string[] DefaultSkipPhrases =
        [@"^\s*fyi\b", @"\bfor info\b", @"\bno action\b", @"\bno need to reply\b", @"\bnothing needed\b"];

    public static readonly string[] DefaultPersonnelPatterns =
    [
        @"\breview", @"\bperformance\b", @"\bsick", @"\babsen(?:ce|t)\b", @"\bdisciplinary\b", @"\bgrievance",
        @"\bsalar(?:y|ies)\b", @"\bpay\b", @"\bhealth\b", @"\bfamily\b",
    ];

    /// <summary>A pattern as the settings compile theirs: case ignored, culture-invariant, a one-second limit.</summary>
    public static Regex Pattern(string text) =>
        new(text, RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));

    private static List<Regex> Patterns(IEnumerable<string> texts) => texts.Select(Pattern).ToList();

    /// <summary>Whether any of these texts matches personnel_patterns or never_terms: its text is then kept out.</summary>
    public bool Sensitive(params string?[] texts) =>
        texts.Any(t => t is { Length: > 0 } && (PersonnelPatterns.Any(p => p.IsMatch(t)) || NeverTerms.Any(p => p.IsMatch(t))));

    /// <summary>That many working days back from now, at the same time of day: a Saturday, a Sunday or a day off
    /// doesn't count.</summary>
    public static DateTimeOffset WorkingDaysBack(DateTimeOffset now, int days, IReadOnlySet<DateOnly> daysOff)
    {
        var at = now;
        for (var counted = 0; counted < days;)
        {
            at = at.AddDays(-1);
            if (IsWorkingDay(at, daysOff))
                counted++;
        }
        return at;
    }

    /// <summary>How many whole working days have passed since then (0 to MaxDays + 1).</summary>
    public static int WorkingDaysSince(DateTimeOffset now, DateTimeOffset then, IReadOnlySet<DateOnly> daysOff)
    {
        var n = 0;
        while (n <= MaxDays && WorkingDaysBack(now, n + 1, daysOff) >= then)
            n++;
        return n;
    }

    private static bool IsWorkingDay(DateTimeOffset at, IReadOnlySet<DateOnly> daysOff) =>
        at.DayOfWeek is not (DayOfWeek.Saturday or DayOfWeek.Sunday) && !daysOff.Contains(DateOnly.FromDateTime(at.DateTime));
}

/// <summary>quiet: the chats where the newest message a person wrote is the signed-in person's own ask, and no one
/// has answered it for at least min_working_days (the inverse of unanswered). Reads only.</summary>
public static partial class Commands
{
    internal const int QuietTextLimit = 1500;
    internal const int ContactTextLimit = 300;

    [GeneratedRegex(@"\b(?:thanks|thank you|thx|cheers|ta)\b", RegexOptions.CultureInvariant | RegexOptions.IgnoreCase)]
    private static partial Regex Thanks();

    [GeneratedRegex(@"\S+", RegexOptions.CultureInvariant)]
    private static partial Regex Word();

    /// <summary>A person an ask was made of: their name, email (when the chat's members say), user id, and whether
    /// they're outside the signed-in person's organisation.</summary>
    public sealed record AskedPerson(string? Name, string? Email, string UserId, bool External);

    /// <summary>A message from someone to the signed-in person, in any chat (for contact_since). Text is null when
    /// it's sensitive.</summary>
    public sealed record ChatContact(string UserId, string? Name, string Chat, string ChatType, string MessageId, DateTimeOffset At,
        string? Text, bool Sensitive);

    /// <summary>The first message from another person after the ask.</summary>
    public sealed record QuietReply(string? From, string? UserId, DateTimeOffset At, string MessageId, bool ByAsked);

    /// <summary>One ask of the signed-in person's: their run of messages since another person last spoke (oldest
    /// first), the people asked, and why it reads as an ask.</summary>
    public sealed record QuietAsk(ChatSummary Chat, string Title, IReadOnlyList<ChatMessage> Run, IReadOnlyList<AskedPerson> Who,
        IReadOnlyList<string> Mentions, bool Question, IReadOnlyList<string> Signals, bool Sensitive, string Text, int WorkingDaysQuiet,
        QuietReply? Reply)
    {
        public ChatMessage Asked => Run[^1];
    }

    /// <summary>The window and its options, from [quiet] and the command line.</summary>
    public sealed record QuietOptions(int? MinWorkingDays = null, int? MaxWorkingDays = null, IReadOnlyList<DateOnly>? DaysOff = null,
        bool Replied = false, bool Json = false);

    /// <summary>A Teams link to a message in a chat.</summary>
    public static string MessageLink(string chatId, string messageId) =>
        $"https://teams.microsoft.com/l/message/{Uri.EscapeDataString(chatId)}/{Uri.EscapeDataString(messageId)}?context=%7B%22contextType%22%3A%22chat%22%7D";

    public static int Quiet(Session session, QuietOptions options)
    {
        var settings = session.Config.Quiet;
        var skips = session.Config.Unanswered;
        var min = options.MinWorkingDays ?? settings.MinWorkingDays;
        var max = options.MaxWorkingDays ?? settings.MaxWorkingDays;
        if (min > max)
            throw new UsageException($"The window is from {min} to {max} working days back: the first must be no more than the second.");
        var daysOff = (options.DaysOff ?? []).ToHashSet();
        var now = session.Now();
        var since = QuietSettings.WorkingDaysBack(now, max, daysOff);
        var until = QuietSettings.WorkingDaysBack(now, min, daysOff);

        var chat = session.Chat();
        var (me, _) = chat.Me();
        var found = new List<QuietAsk>();
        var contacts = new List<ChatContact>();
        var excluded = new SortedDictionary<string, int>(StringComparer.Ordinal);
        var unreadable = new List<string>();
        void Exclude(string why) => excluded[why] = excluded.GetValueOrDefault(why) + 1;

        bool Sensitive(params string?[] texts) => settings.Sensitive(texts);

        // A meeting chat's message counts as contact only where it @mentions the signed-in person, as unanswered.
        void Contact(ChatSummary summary, ChatMessage message)
        {
            if (message.CreatedAt is not { } at || at < since || message.FromUserId is not { } from)
                return;
            if (summary.ChatType == "meeting" && !message.Mentions.Any(m => m.UserId == me))
                return;
            if (skips.SkipsSender(message.From, from))
                return;
            var text = TextOf(message.Html);
            var sensitive = Sensitive(text, summary.Topic);
            contacts.Add(new ChatContact(from, message.From, summary.Id, summary.ChatType, message.Id, at,
                sensitive ? null : Trim(text.Replace('\n', ' '), ContactTextLimit), sensitive));
        }

        foreach (var summary in chat.ChatsSince(since))
        {
            if (summary.Last?.CreatedAt is not { } lastAt || lastAt < since)
                continue;
            if (skips.SkipChats.Any(s => s.ChatId is not null && s.Matches(summary.Id, "")))
                continue;
            if (summary.Last.ByPerson && summary.Last.FromUserId != me)
            {
                Contact(summary, summary.Last);
                if (!options.Replied)
                    continue;   // someone else spoke last: any ask of his before it has had its reply
            }

            IReadOnlyList<ChatMessage> messages;
            try
            {
                messages = chat.Latest(summary.Id, ChatMessagesRead);
            }
            catch (GraphRefusedException error)
            {
                unreadable.Add($"{summary.Topic ?? summary.Id} ({error.Status})");
                continue;
            }
            var people = messages.Where(m => m.ByPerson && !(m.FromUserId != me && skips.SkipsSender(m.From, m.FromUserId)))
                .OrderByDescending(m => m.CreatedAt).ToList();
            foreach (var message in people.Where(m => m.FromUserId != me && m.Id != summary.Last.Id))
                Contact(summary, message);

            var start = people.FindIndex(m => m.FromUserId == me);
            if (start < 0)
                continue;
            var replies = people.Take(start).ToList();   // newest first
            if (replies.Count > 0 && !options.Replied)
                continue;
            var run = people.Skip(start).TakeWhile(m => m.FromUserId == me).Reverse().ToList();   // oldest first
            var asked = run[^1];
            if (asked.CreatedAt is not { } askedAt || askedAt < since)
                continue;
            if (askedAt > until)
            {
                if (replies.Count == 0)
                    Exclude("not quiet long enough yet");
                continue;
            }

            var texts = run.Select(m => TextOf(m.Html)).ToList();
            var whole = string.Join("\n", texts);
            var mentioned = run.SelectMany(m => m.Mentions).ToList();
            if (summary.ChatType == "meeting" && !mentioned.Any(m => m.UserId is { } id && id != me))
            {
                Exclude("meeting chat with no @mention");
                continue;
            }
            if (mentioned.Any(m => m.UserId is null))
            {
                Exclude("crowd (@everyone)");
                continue;
            }

            IReadOnlyList<ChatMember> members;
            try
            {
                members = chat.Members(summary.Id);
            }
            catch (GraphRefusedException error)
            {
                unreadable.Add($"{summary.Topic ?? summary.Id} (members: {error.Status})");
                continue;
            }
            var myTenant = members.FirstOrDefault(m => m.UserId == me)?.TenantId;
            var others = members.Where(m => m.UserId is { Length: > 0 } && m.UserId != me).ToList();
            if (others.Count == 0)
            {
                Exclude("just you");
                continue;
            }
            AskedPerson Person(ChatMember m) => new(m.Name, m.Email, m.UserId!,
                myTenant is not null && m.TenantId is not null && !string.Equals(m.TenantId, myTenant, StringComparison.OrdinalIgnoreCase));

            var mentionIds = mentioned.Select(m => m.UserId).OfType<string>().Where(id => id != me).Distinct().ToList();
            List<ChatMember> askedOf;
            if (summary.ChatType == "oneOnOne")
                askedOf = others.Take(1).ToList();
            else
            {
                askedOf = others.Where(m => mentionIds.Contains(m.UserId!)).ToList();
                if (summary.ChatType == "group")
                    askedOf.AddRange(others.Where(m => !askedOf.Contains(m) && Named(m.Name, whole)));
            }
            askedOf.RemoveAll(m => skips.SkipsSender(m.Name, m.UserId));
            if (askedOf.Count == 0)
            {
                Exclude(summary.ChatType == "oneOnOne" ? "skipped sender" : "no one @mentioned or named");
                continue;
            }
            if (askedOf.Count > settings.MaxRecipients)
            {
                Exclude("crowd (more than max_recipients)");
                continue;
            }
            var who = askedOf.Select(Person).ToList();
            if (!settings.External && who.Any(p => p.External))
            {
                Exclude("external");
                continue;
            }

            var direct = summary.ChatType == "oneOnOne";
            var title = summary.Topic is { Length: > 0 } topic ? topic
                : direct ? who[0].Name ?? "(someone)"
                : string.Join(", ", others.Select(m => m.Name ?? "?").Take(4));
            if (skips.SkipChats.Any(s => s.Name is not null && s.Matches(summary.Id, title)))
                continue;

            var question = texts.Any(t => Address().Replace(t, "").Contains('?'));
            var signals = new List<string>();
            if (question)
                signals.Add("question");
            foreach (var phrase in settings.RequestPhrases)
                if (phrase.Match(whole) is { Success: true } match)
                    signals.Add("request: " + Regex.Replace(match.Value.ToLowerInvariant(), @"\s+", " "));
            var mentionNames = askedOf.Where(m => mentionIds.Contains(m.UserId!)).Select(m => m.Name ?? m.UserId!).ToList();
            if (mentionNames.Count > 0)
                signals.Add("mention");
            if (settings.SkipPhrases.Any(p => p.IsMatch(whole)))
            {
                Exclude("fyi (skip_phrases)");
                continue;
            }
            if (!question && Thanks().IsMatch(whole) && Word().Count(whole) < 15)
            {
                Exclude("thanks");
                continue;
            }
            if (settings.RequireSignal && signals.Count == 0)
            {
                Exclude("no ask signal");
                continue;
            }

            QuietReply? reply = null;
            if (replies.Count > 0)
            {
                var first = replies[^1];
                reply = new QuietReply(first.From, first.FromUserId, first.CreatedAt!.Value, first.Id,
                    replies.Any(r => askedOf.Any(a => a.UserId == r.FromUserId)));
            }
            found.Add(new QuietAsk(summary, title, run, who, mentionNames, question, signals, Sensitive(whole, summary.Topic),
                NewestWithin(texts, QuietTextLimit), QuietSettings.WorkingDaysSince(now, askedAt, daysOff), reply));
        }
        found = found.OrderBy(f => f.Asked.CreatedAt).ToList();

        var window = $"{min} to {max} working days";
        if (options.Json)
            WriteQuietJson(session.Out, now, since, until, window, daysOff, found, contacts, excluded, unreadable);
        else
            WriteQuiet(session.Out, since, until, window, found, excluded, unreadable);
        return 0;
    }

    /// <summary>Whether a chat member is named in the text: their whole display name, or their first name as it's
    /// written (capitalised, a whole word), so "will" isn't Will.</summary>
    private static bool Named(string? name, string text)
    {
        if (string.IsNullOrWhiteSpace(name))
            return false;
        if (Regex.IsMatch(text, $@"\b{Regex.Escape(name.Trim())}\b", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1)))
            return true;
        var first = name.Trim().Split(' ', StringSplitOptions.RemoveEmptyEntries)[0];
        return first.Length >= 2 && char.IsUpper(first[0])
            && Regex.IsMatch(text, $@"(?<![\w@])@?{Regex.Escape(first)}\b", RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));
    }

    /// <summary>The texts, oldest first, keeping the newest that fit in the limit (the newest is the likeliest ask).</summary>
    private static string NewestWithin(IReadOnlyList<string> texts, int limit)
    {
        var kept = new List<string>();
        var length = 0;
        foreach (var text in texts.Reverse())
        {
            var room = limit - length - (kept.Count > 0 ? 1 : 0);
            if (room <= 0)
                break;
            var part = Trim(text, Math.Max(room, 2));
            kept.Insert(0, part);
            length += part.Length + (kept.Count > 1 ? 1 : 0);
            if (part.Length < text.Length)
                break;
        }
        return string.Join("\n", kept);
    }

    private static string Iso(DateTimeOffset at) => at.ToString("yyyy-MM-dd'T'HH:mm:sszzz", CultureInfo.InvariantCulture);

    private static void WriteQuiet(TextWriter output, DateTimeOffset since, DateTimeOffset until, string window, List<QuietAsk> found,
        IReadOnlyDictionary<string, int> excluded, List<string> unreadable)
    {
        output.WriteLine($"Asked between {When(since)} and {When(until)} ({window} back): {found.Count} ask{(found.Count == 1 ? "" : "s")} of yours with no reply.");
        foreach (var ask in found)
        {
            output.WriteLine();
            var flags = new List<string>();
            if (ask.Chat.ChatType == "oneOnOne")
                flags.Add("direct");
            flags.AddRange(ask.Signals);
            output.WriteLine($"{ask.Title}  ({ChatTypeName(ask.Chat.ChatType)}; {string.Join(", ", flags)})");
            output.WriteLine($"  asked {string.Join(", ", ask.Who.Select(w => w.Name ?? w.UserId))}, {When(ask.Asked.CreatedAt)} ({ask.WorkingDaysQuiet} working days quiet)");
            if (ask.Reply is { } reply)
                output.WriteLine($"  replied: {reply.From}, {When(reply.At)}{(reply.ByAsked ? "" : " (not one of those asked)")}");
            output.WriteLine($"  chat {ask.Chat.Id}");
            output.WriteLine($"  message {ask.Asked.Id}");
            if (ask.Sensitive)
                output.WriteLine("    (sensitive: the text isn't shown)");
            else
                foreach (var line in ask.Text.Split('\n'))
                    output.WriteLine("    " + line);
        }
        if (excluded.Count > 0)
        {
            output.WriteLine();
            output.WriteLine("Left out: " + string.Join("; ", excluded.Select(e => $"{e.Key} {e.Value}")));
        }
        if (unreadable.Count > 0)
        {
            output.WriteLine();
            output.WriteLine($"Couldn't read {unreadable.Count} chat{(unreadable.Count == 1 ? "" : "s")}: {string.Join("; ", unreadable)}");
        }
    }

    private static JsonObject ContactJson(ChatContact c) => new()
    {
        ["channel"] = "chat",
        ["when"] = Iso(c.At),
        ["link"] = MessageLink(c.Chat, c.MessageId),
        ["chat"] = c.Chat,
        ["chat_type"] = c.ChatType,
        ["message"] = c.MessageId,
        ["sensitive"] = c.Sensitive,
        ["text"] = c.Text,
    };

    private static void WriteQuietJson(TextWriter output, DateTimeOffset now, DateTimeOffset since, DateTimeOffset until, string window,
        IReadOnlySet<DateOnly> daysOff, List<QuietAsk> found, List<ChatContact> contacts, IReadOnlyDictionary<string, int> excluded,
        List<string> unreadable)
    {
        var candidates = new JsonArray();
        foreach (var ask in found)
        {
            var asked = ask.Asked.CreatedAt!.Value;
            var contactSince = contacts
                .Where(c => c.Chat != ask.Chat.Id && c.At > asked && ask.Who.Any(w => w.UserId == c.UserId))
                .OrderBy(c => c.At)
                .Select(c => (JsonNode)ContactJson(c)).ToArray();
            candidates.Add((JsonNode)new JsonObject
            {
                ["channel"] = "chat",
                ["key"] = $"{ask.Chat.Id}/{ask.Asked.Id}",
                ["chat"] = ask.Chat.Id,
                ["message"] = ask.Asked.Id,
                ["messages"] = new JsonArray(ask.Run.Select(m => (JsonNode?)JsonValue.Create(m.Id)).ToArray()),
                ["link"] = MessageLink(ask.Chat.Id, ask.Asked.Id),
                ["title"] = ask.Title,
                ["chat_type"] = ask.Chat.ChatType,
                ["asked"] = Iso(asked),
                ["first_asked"] = Iso(ask.Run[0].CreatedAt!.Value),
                ["working_days_quiet"] = ask.WorkingDaysQuiet,
                ["who"] = new JsonArray(ask.Who.Select(w => (JsonNode)new JsonObject
                {
                    ["name"] = w.Name, ["email"] = w.Email, ["user_id"] = w.UserId, ["external"] = w.External,
                }).ToArray()),
                ["external"] = ask.Who.Any(w => w.External),
                ["flags"] = new JsonObject
                {
                    ["direct"] = ask.Chat.ChatType == "oneOnOne",
                    ["mentions"] = new JsonArray(ask.Mentions.Select(m => (JsonNode?)JsonValue.Create(m)).ToArray()),
                    ["question"] = ask.Question,
                },
                ["signals"] = new JsonArray(ask.Signals.Select(s => (JsonNode?)JsonValue.Create(s)).ToArray()),
                ["sensitive"] = ask.Sensitive,
                ["text"] = ask.Sensitive ? null : ask.Text,
                ["replied"] = ask.Reply is not null,
                ["replied_by_other"] = ask.Reply is { ByAsked: false },
                ["reply"] = ask.Reply is { } r
                    ? new JsonObject
                    {
                        ["from"] = r.From, ["user_id"] = r.UserId, ["when"] = Iso(r.At), ["message"] = r.MessageId,
                        ["link"] = MessageLink(ask.Chat.Id, r.MessageId), ["by_asked"] = r.ByAsked,
                    }
                    : null,
                ["contact_since"] = new JsonArray(contactSince),
            });
        }
        // Each person's newest message in each chat, newest first: what the pack joins mail asks against.
        var contactList = new JsonArray(contacts
            .GroupBy(c => (c.UserId, c.Chat)).Select(g => g.MaxBy(c => c.At)!)
            .OrderByDescending(c => c.At)
            .Select(c =>
            {
                var item = ContactJson(c);
                item["who"] = new JsonObject { ["name"] = c.Name, ["user_id"] = c.UserId };
                return (JsonNode)item;
            }).ToArray());
        var root = new JsonObject
        {
            ["channel"] = "chat",
            ["now"] = Iso(now),
            ["since"] = Iso(since),
            ["until"] = Iso(until),
            ["window"] = window,
            ["days_off"] = new JsonArray(daysOff.Order().Select(d => (JsonNode?)JsonValue.Create(d.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture))).ToArray()),
            ["candidates"] = candidates,
            ["contacts"] = contactList,
            ["excluded"] = new JsonObject(excluded.Select(e => KeyValuePair.Create(e.Key, (JsonNode?)JsonValue.Create(e.Value)))),
            ["unreadable"] = new JsonArray(unreadable.Select(u => (JsonNode?)JsonValue.Create(u)).ToArray()),
        };
        using var stream = new MemoryStream();
        using (var writer = new Utf8JsonWriter(stream, new JsonWriterOptions { Indented = true, Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping }))
            root.WriteTo(writer);
        output.WriteLine(Encoding.UTF8.GetString(stream.ToArray()));
    }
}
