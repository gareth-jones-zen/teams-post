using System.Text.Json.Nodes;

namespace TeamsPost.Tests;

/// <summary>from: "written to you since". Env's clock is Tue 17 Nov 2026 10:30 UTC. Every name is made up.</summary>
public class FromTests
{
    private static readonly (string Id, string Name) Twin1 = ("user-twin1", "Chris Twin");
    private static readonly (string Id, string Name) Twin2 = ("user-twin2", "Chris Twin");
    private static readonly (string Id, string Name) Samantha = ("user-samantha", "Samantha Rivers");
    private static readonly (string Id, string Name) Robin = ("user-robin", "Robin Outside");

    private const string AlexChat = People.AlexChat;
    private const string Project = People.Project;
    private const string Design = People.Design;
    private const string Sync = People.Sync;
    private const string PatChat = People.PatChat;
    private const string Events = People.Events;
    private const string BotChat = People.BotChat;
    private const string RiversChat = "19:rivers_me@unq.gbl.spaces";
    private const string RobinChat = "19:robin_me@unq.gbl.spaces";
    private const string Untitled = "19:untitled00000000000000000000000@thread.v2";

    private static JsonNode Json(Env env) => JsonNode.Parse(env.Out.ToString())!;

    private static JsonNode Person(Env env, string who) =>
        ((JsonArray)Json(env)["people"]!).First(p => (string?)p!["who"] == who)!;

    private static List<string> Texts(JsonNode person) =>
        ((JsonArray)person["messages"]!).Select(m => (string?)m!["text"] ?? "(withheld)").ToList();

    private static JsonArray MentionOfMe() => FakeTeams.MentionOf(FakeTeams.MeId, FakeTeams.MeName);

    private static Env Scene(string settings = Env.Settings)
    {
        var env = new Env(settings);
        var teams = env.Teams;
        foreach (var person in new[] { People.Alex, People.Sam, People.Pat, Twin1, Twin2, Samantha })
            teams.Person(person);
        teams.Directory.Add((FakeTeams.MeId, FakeTeams.MeName, "me@example.com", "me@example.com"));

        // 1:1 with Alex: one before the date, two after (and one of mine, which never counts)
        teams.AddChat(AlexChat, "oneOnOne", null, People.Alex);
        teams.Say(AlexChat, People.Alex, "<p>Old news</p>", "2026-11-10T09:00:00Z");
        teams.Say(AlexChat, People.Me, "<p>Can you send the plan?</p>", "2026-11-12T09:00:00Z");
        teams.Say(AlexChat, People.Alex, "<p>On it</p>", "2026-11-13T09:00:00Z");
        teams.Say(AlexChat, People.Alex, "<p>Plan attached</p>", "2026-11-16T09:00:00Z");

        // a group chat: Alex chatting to Sam doesn't count; Alex @mentioning me does; Sam naming me does
        teams.AddChat(Project, "group", "Project chat", People.Alex, People.Sam);
        teams.Say(Project, People.Alex, "<p>Sam, lunch?</p>", "2026-11-14T09:00:00Z");
        teams.Say(Project, People.Alex, "<p><at id=\"0\">Me Example</at> the figures are in</p>", "2026-11-15T09:00:00Z", MentionOfMe());
        teams.Say(Project, People.Sam, "<p>Me Example, the deck is up</p>", "2026-11-15T10:00:00Z");

        // a meeting chat: naming isn't enough, an @mention is
        teams.AddChat(Sync, "meeting", "Weekly sync", People.Sam, People.Alex);
        teams.Say(Sync, People.Sam, "<p>Me Example, notes are up</p>", "2026-11-16T08:00:00Z");
        teams.Say(Sync, People.Alex, "<p><at id=\"0\">Me Example</at> see the actions</p>", "2026-11-16T08:30:00Z", MentionOfMe());

        // a group chat where Sam answers without naming me: counts only as the request's own chat (a thread)
        teams.AddChat(Design, "group", "Colour scheme", People.Sam, People.Pat);
        teams.Say(Design, People.Me, "<p>Sam, could you check the colours?</p>", "2026-11-12T11:00:00Z");
        teams.Say(Design, People.Sam, "<p>Colours look fine</p>", "2026-11-16T12:00:00Z");

        // a system event, a bot and a deleted message: none counts
        teams.AddChat(Events, "oneOnOne", null, People.Alex);
        teams.Say(Events, People.Alex, "", "2026-11-16T10:00:00Z").MessageType = "systemEventMessage";
        teams.AddChat(BotChat, "group", "Bot chat", People.Alex);
        teams.Say(BotChat, People.Bot, "<p><at id=\"0\">Me Example</at> approval needed</p>", "2026-11-16T09:30:00Z", MentionOfMe()).App = true;
        teams.Say(BotChat, People.Alex, "<p><at id=\"0\">Me Example</at> gone</p>", "2026-11-16T09:40:00Z", MentionOfMe()).Deleted = true;

        // personnel: listed, the text withheld
        teams.AddChat(PatChat, "oneOnOne", null, People.Pat);
        teams.Say(PatChat, People.Pat, "<p>The review form is attached</p>", "2026-11-16T11:00:00Z");

        // Samantha Rivers, asked for as Sam Rivers
        teams.AddChat(RiversChat, "oneOnOne", null, Samantha);
        teams.Say(RiversChat, Samantha, "<p>Contract signed</p>", "2026-11-16T13:00:00Z");

        // someone not in the directory (from outside the organisation), and a group chat with no name
        teams.Outsiders.Add(Robin.Id);
        teams.AddChat(RobinChat, "oneOnOne", null, Robin);
        teams.Say(RobinChat, Robin, "<p>Order confirmed</p>", "2026-11-16T14:00:00Z");
        teams.AddChat(Untitled, "group", null, People.Pat, People.Sam);
        teams.Say(Untitled, People.Pat, "<p>Pat here: Me Example, slides attached</p>", "2026-11-16T15:00:00Z");
        return env;
    }

    [Fact]
    public void Each_persons_messages_to_you_since_their_date_newest_first_reading_only()
    {
        using var env = Scene();
        Assert.Equal(0, env.Run("from", "--who", "Alex Example", "--since", "2026-11-13", "--who", "sam.sample@example.com",
            "--since", "2026-11-01", "--json"));

        var root = Json(env);
        Assert.Equal("chat", (string?)root["channel"]);
        Assert.Equal("read", (string?)root["directory"]);
        Assert.Empty((JsonArray)root["unreadable"]!);
        Assert.Empty((JsonArray)root["truncated"]!);

        var alex = Person(env, "Alex Example");
        Assert.Equal("resolved", (string?)alex["status"]);
        Assert.Equal("directory", (string?)alex["match"]);
        Assert.False((bool)alex["close"]!);
        Assert.Equal("user-alex", (string?)alex["person"]!["user_id"]);
        Assert.Equal("alex.example@example.com", (string?)alex["person"]!["email"]);
        Assert.False((bool)alex["clamped"]!);
        Assert.Equal(["Plan attached", "see the actions", "the figures are in", "On it"],
            Texts(alex).Select(t => t.Replace("@Me Example ", "", StringComparison.Ordinal)));
        Assert.Equal(4, (int)alex["count"]!);
        Assert.Equal("2026-11-16T09:00:00+00:00", (string?)alex["latest"]);

        var first = ((JsonArray)alex["messages"]!)[0]!;
        var plan = env.Teams.Messages.Single(m => m.Html.Contains("Plan attached", StringComparison.Ordinal));
        Assert.Equal("chat", (string?)first["channel"]);
        Assert.Equal(AlexChat, (string?)first["chat"]);
        Assert.Equal("Alex Example", (string?)first["chat_name"]);
        Assert.Equal("oneOnOne", (string?)first["chat_type"]);
        Assert.Equal(plan.Id, (string?)first["message"]);
        Assert.Equal(Commands.MessageLink(AlexChat, plan.Id), (string?)first["link"]);
        Assert.Equal("direct", (string?)first["why"]);
        Assert.False((bool)first["sensitive"]!);
        Assert.Equal(["direct", "mention", "mention", "direct"], ((JsonArray)alex["messages"]!).Select(m => (string)m!["why"]!));

        // Sam: named in a group chat counts, in a meeting chat doesn't; answering in a group without naming me doesn't
        var sam = Person(env, "sam.sample@example.com");
        Assert.Equal("Sam Sample", (string?)sam["person"]!["name"]);
        Assert.Equal(["Me Example, the deck is up"], Texts(sam));
        Assert.Equal("named", (string?)sam["messages"]![0]!["why"]);
        Assert.Equal("Project chat", (string?)sam["messages"]![0]!["chat_name"]);

        // reads only, with Chat.Read, User.Read and the lookup permission
        Assert.Equal(0, env.Teams.Writes);
        Assert.All(env.Teams.Requests, r => Assert.Equal("GET", r.Method));
        Assert.All(env.Teams.Scopes, s => Assert.True(s.All(x => x is "Chat.Read" or "User.Read" or "User.ReadBasic.All"), string.Join(",", s)));
        Assert.Empty(env.SignIns);
    }

    [Fact]
    public void A_request_with_its_own_chat_counts_any_message_there()
    {
        using var env = Scene();
        File.WriteAllText(env.Combine("people.json"), $$$"""
            [
              {"who": "Sam Sample", "since": "2026-11-12T11:00:00Z", "chat": "{{{Design}}}", "ref": {"list": "waiting", "item": 3}},
              {"who": "Sam Sample", "since": "2026-11-12T11:00:00Z"}
            ]
            """);
        Assert.Equal(0, env.Run("from", "--in", env.Combine("people.json"), "--json"));
        var people = (JsonArray)Json(env)["people"]!;
        Assert.Equal(2, people.Count);
        var thread = people[0]!;
        Assert.Equal(Design, (string?)thread["chat"]);
        Assert.Equal(3, (int)thread["ref"]!["item"]!);
        Assert.Equal("2026-11-12T11:00:00+00:00", (string?)thread["since"]);
        Assert.Equal(["Colours look fine", "Me Example, the deck is up"], Texts(thread));
        Assert.Equal("thread", (string?)thread["messages"]![0]!["why"]);
        Assert.Equal(["Me Example, the deck is up"], Texts(people[1]!));
        Assert.Null(people[1]!["ref"]);
    }

    [Fact]
    public void Ambiguous_unresolved_close_yourself_and_outside_the_directory()
    {
        using var env = Scene();
        Assert.Equal(0, env.Run("from", "--who", "Chris Twin", "--who", "Nobody Known", "--who", "Sam Rivers", "--who", "Me Example",
            "--who", "Robin Outside", "--who", "robin.outside@example.com", "--since", "2026-11-01", "--json"));

        var twins = Person(env, "Chris Twin");
        Assert.Equal("ambiguous", (string?)twins["status"]);
        Assert.Equal(["user-twin1", "user-twin2"], ((JsonArray)twins["candidates"]!).Select(c => (string)c!["user_id"]!));
        Assert.Contains("2 people in the directory", (string?)twins["why"]);
        Assert.Null(twins["person"]);
        Assert.Equal(0, (int)twins["count"]!);

        var nobody = Person(env, "Nobody Known");
        Assert.Equal("unresolved", (string?)nobody["status"]);
        Assert.Contains("not in the directory", (string?)nobody["why"]);
        Assert.Empty((JsonArray)nobody["messages"]!);

        var rivers = Person(env, "Sam Rivers");
        Assert.Equal("resolved", (string?)rivers["status"]);
        Assert.True((bool)rivers["close"]!);
        Assert.Equal("Samantha Rivers", (string?)rivers["person"]!["name"]);
        Assert.Equal(["Contract signed"], Texts(rivers));

        Assert.Equal("that's you", (string?)Person(env, "Me Example")["why"]);

        // not in the directory, but has written: found among the chats, by name and by the chat's members' address
        foreach (var who in new[] { "Robin Outside", "robin.outside@example.com" })
        {
            var robin = Person(env, who);
            Assert.Equal("resolved", (string?)robin["status"]);
            Assert.Equal("chats", (string?)robin["match"]);
            Assert.Equal("user-robin", (string?)robin["person"]!["user_id"]);
            Assert.Equal("robin.outside@example.com", (string?)robin["person"]!["email"]);
            Assert.Equal(["Order confirmed"], Texts(robin));
        }
    }

    [Fact]
    public void Without_the_lookup_permission_names_are_matched_in_the_chats_and_no_browser_opens()
    {
        using var env = Scene();
        env.Teams.Unconsented.Add("User.ReadBasic.All");
        Assert.Equal(0, env.Run("from", "--who", "Alex Example", "--who", "pat.person@example.com", "--who", "Nobody Known",
            "--since", "2026-11-13", "--json"));
        Assert.StartsWith("unavailable: User.ReadBasic.All isn't consented", (string?)Json(env)["directory"]);
        var alex = Person(env, "Alex Example");
        Assert.Equal("chats", (string?)alex["match"]);
        Assert.Equal(4, (int)alex["count"]!);
        var pat = Person(env, "pat.person@example.com");
        Assert.Equal("Pat Person", (string?)pat["person"]!["name"]);
        Assert.Equal(2, (int)pat["count"]!);
        Assert.Contains("the directory couldn't be read", (string?)Person(env, "Nobody Known")["why"]);
        Assert.Empty(env.SignIns);
    }

    [Fact]
    public void Personnel_and_never_terms_withhold_the_preview()
    {
        using var env = Scene(Env.Settings + "\n[quiet]\nnever_terms = ['\\bbluebell\\b']\n");
        env.Teams.Say(AlexChat, People.Alex, "<p>Bluebell is go</p>", "2026-11-16T16:00:00Z");
        Assert.Equal(0, env.Run("from", "--who", "Pat Person", "--who", "Alex Example", "--since", "2026-11-16", "--json"));
        var pat = Person(env, "Pat Person");
        var review = pat["messages"]!.AsArray().Single(m => (string?)m!["chat"] == PatChat)!;
        Assert.True((bool)review["sensitive"]!);
        Assert.Null(review["text"]);
        Assert.NotNull(review["link"]);
        var bluebell = Person(env, "Alex Example")["messages"]![0]!;
        Assert.True((bool)bluebell["sensitive"]!);
        Assert.Null(bluebell["text"]);
        Assert.DoesNotContain("review form", env.Out.ToString());
        Assert.DoesNotContain("Bluebell", env.Out.ToString());

        Assert.Equal(0, env.Run("from", "--who", "Pat Person", "--since", "2026-11-16"));
        Assert.Contains("(sensitive: the text isn't shown)", env.Out.ToString());
        Assert.DoesNotContain("review form", env.Out.ToString());
    }

    [Fact]
    public void A_group_chat_with_no_name_is_named_by_its_members()
    {
        using var env = Scene();
        Assert.Equal(0, env.Run("from", "--who", "Pat Person", "--since", "2026-11-16T14:30:00Z", "--json"));
        var message = Assert.Single((JsonArray)Person(env, "Pat Person")["messages"]!)!;
        Assert.Equal(Untitled, (string?)message["chat"]);
        Assert.Equal("Pat Person, Sam Sample", (string?)message["chat_name"]);
        Assert.Equal("named", (string?)message["why"]);
    }

    [Fact]
    public void Skip_chats_apply_but_not_to_a_requests_own_chat()
    {
        using var env = Scene(Env.Settings + $"\n[unanswered]\nskip_chats = [\"{AlexChat}\", \"^colour scheme$\"]\n");
        Assert.Equal(0, env.Run("from", "--who", "Alex Example", "--since", "2026-11-13", "--json"));
        Assert.DoesNotContain(Person(env, "Alex Example")["messages"]!.AsArray(), m => (string?)m!["chat"] == AlexChat);
        Assert.DoesNotContain(env.Teams.Requests, r => r.Url.Contains($"/chats/{AlexChat}/messages", StringComparison.Ordinal));

        File.WriteAllText(env.Combine("people.json"), $$"""[{"who": "Sam Sample", "since": "2026-11-16", "chat": "{{Design}}"}]""");
        Assert.Equal(0, env.Run("from", "--in", env.Combine("people.json"), "--json"));
        Assert.Equal(["Colours look fine"], Texts(Person(env, "Sam Sample")));
    }

    [Fact]
    public void It_reads_every_page_back_to_the_date_and_says_when_a_chat_had_more()
    {
        using var env = Scene();
        env.Teams.MessagePageSize = 1;
        env.Teams.ChatPageSize = 2;
        Assert.Equal(0, env.Run("from", "--who", "Alex Example", "--since", "2026-11-13", "--json"));
        Assert.Equal(4, (int)Person(env, "Alex Example")["count"]!);
        Assert.Empty((JsonArray)Json(env)["truncated"]!);

        for (var i = 0; i < 12; i++)
            env.Teams.Say(AlexChat, People.Alex, $"<p>note {i}</p>", $"2026-11-17T0{i % 10}:{i:D2}:00Z");
        Assert.Equal(0, env.Run("from", "--who", "Alex Example", "--since", "2026-11-13", "--json"));
        Assert.Equal([AlexChat], ((JsonArray)Json(env)["truncated"]!).Select(t => (string)t!));
    }

    [Fact]
    public void A_date_too_far_back_reads_from_ninety_days_ago()
    {
        using var env = Scene();
        Assert.Equal(0, env.Run("from", "--who", "Alex Example", "--since", "2026-01-05", "--json"));
        var alex = Person(env, "Alex Example");
        Assert.True((bool)alex["clamped"]!);
        Assert.Equal("2026-08-19T10:30:00+00:00", (string?)alex["read_from"]);
        Assert.Equal(5, (int)alex["count"]!);
    }

    [Fact]
    public void The_text_output_says_the_same()
    {
        using var env = Scene();
        Assert.Equal(0, env.Run("from", "--who", "Alex Example", "--who", "Chris Twin", "--who", "Nobody Known", "--who", "Sam Rivers",
            "--since", "2026-11-16"));
        var output = env.Out.ToString();
        Assert.Contains("Written to you since: 2 of 4 people have written in your chats", output);
        Assert.Contains("Alex Example, since Mon 16 Nov: 2 messages", output);
        Assert.Contains("  Mon 16 Nov 09:00  Alex Example  (one-to-one; direct)", output);
        Assert.Contains("    Plan attached", output);
        Assert.Contains("Chris Twin: ambiguous: 2 people in the directory are called that", output);
        Assert.Contains("Nobody Known: not found: not in the directory", output);
        Assert.Contains("Sam Rivers (as Samantha Rivers), since Mon 16 Nov: 1 message", output);
    }

    [Theory]
    [InlineData(new[] { "--json" }, "from needs --who NAME --since DATE")]
    [InlineData(new[] { "--who", "Alex Example" }, "argument --since: required")]
    [InlineData(new[] { "--who", "A B", "--who", "C D", "--who", "E F", "--since", "2026-11-01", "--since", "2026-11-02" }, "give one for every --who, or one after each")]
    [InlineData(new[] { "--who", "Alex Example", "--since", "16/11/2026" }, "expected a date (YYYY-MM-DD) or a time")]
    [InlineData(new[] { "--who", "Alex Example", "--since", "2026-02-30" }, "expected a date (YYYY-MM-DD) or a time")]
    [InlineData(new[] { "--who", " ", "--since", "2026-11-01" }, "argument --who: expected a name")]
    [InlineData(new[] { "--in", "x.json", "--who", "Alex Example" }, "argument --in: not with --who or --since")]
    [InlineData(new[] { "--replied" }, "unrecognized arguments: --replied")]
    public void Bad_arguments_are_refused(string[] args, string message)
    {
        using var env = new Env();
        Assert.Equal(2, env.Run(["from", .. args]));
        Assert.Contains(message, env.Err.ToString());
        Assert.Empty(env.Teams.Requests);
    }

    [Theory]
    [InlineData(null, "--in: no file at")]
    [InlineData("{\"who\": \"Alex Example\"}", "must be a JSON list")]
    [InlineData("[", "isn't JSON")]
    [InlineData("[]", "names no one")]
    [InlineData("[{\"who\": \"Alex Example\", \"since\": \"2026-11-01\", \"list\": \"waiting\"}]", "item 1: unknown key 'list'")]
    [InlineData("[{\"who\": \"Alex Example\", \"since\": \"soon\"}]", "item 1: since must be a date")]
    [InlineData("[{\"who\": \"Alex Example\", \"since\": \"2026-11-01\"}, {\"since\": \"2026-11-01\"}]", "item 2: who must be a name")]
    [InlineData("[{\"who\": \"Alex Example\", \"since\": \"2026-11-01\", \"chat\": \"not a chat\"}]", "isn't a chat id")]
    public void A_bad_in_file_is_refused(string? content, string message)
    {
        using var env = new Env();
        var file = env.Combine("people.json");
        if (content is not null)
            File.WriteAllText(file, content);
        Assert.Equal(2, env.Run("from", "--in", file, "--json"));
        Assert.Contains(message, env.Err.ToString());
        Assert.Empty(env.Teams.Requests);
    }

    [Fact]
    public void A_since_is_a_date_from_its_start_or_a_time()
    {
        var day = Commands.ParseSince("2026-11-20")!.Value;
        Assert.Equal(new DateTime(2026, 11, 20), day.LocalDateTime);
        Assert.Equal(new DateTimeOffset(2026, 11, 20, 9, 0, 0, TimeSpan.Zero), Commands.ParseSince("2026-11-20T09:00:00Z"));
        Assert.Equal(new DateTimeOffset(2026, 11, 20, 9, 0, 0, TimeSpan.FromHours(1)), Commands.ParseSince("2026-11-20T09:00:00+01:00"));
        Assert.Null(Commands.ParseSince("20 Nov"));
        Assert.Null(Commands.ParseSince("2026-13-01"));
    }
}
