using System.Text.Json.Nodes;

namespace TeamsPost.Tests;

/// <summary>System events as Microsoft's documentation gives them (the system-messages page's examples and each
/// eventMessageDetail type's page): sample data, with made-up ids and names.</summary>
internal static class Sample
{
    private const string Graph = "#microsoft.graph.";

    public static JsonObject Detail(string type, params (string Name, JsonNode? Value)[] fields)
    {
        var detail = new JsonObject { ["@odata.type"] = Graph + type + "EventMessageDetail" };
        foreach (var (name, value) in fields)
            detail[name] = value;
        return detail;
    }

    /// <summary>An identity set, as an event's initiator or meetingOrganizer: Graph usually leaves displayName null.</summary>
    public static JsonObject Identity(string id, string? name = null) => new()
    {
        ["application"] = null,
        ["device"] = null,
        ["user"] = new JsonObject
        {
            ["@odata.type"] = Graph + "teamworkUserIdentity", ["id"] = id, ["displayName"] = name, ["userIdentityType"] = "aadUser",
        },
    };

    public static JsonObject Member(string id, string? name = null) => new()
    {
        ["id"] = id, ["displayName"] = name, ["userIdentityType"] = "aadUser", ["tenantId"] = null,
    };

    public static JsonArray Members(params JsonObject[] members) => new([.. members]);

    public static JsonObject Recording(string status = "success", string? duration = "PT40M19.26S", string? name = "Sample meeting-20261117_100000-Meeting Recording.mp4") =>
        Detail("callRecording",
            ("callId", "1f8a2c00-0000-4000-8000-000000000001"),
            ("callRecordingDisplayName", name),
            ("callRecordingUrl", "https://example-my.sharepoint.com/personal/sample/Documents/Recordings/sample.mp4"),
            ("callRecordingDuration", duration),
            ("callRecordingStatus", status),
            ("meetingOrganizer", Identity("user-organiser")),
            ("initiator", Identity("user-recorder")));

    public static JsonObject Transcript() =>
        Detail("callTranscript",
            ("callId", "1f8a2c00-0000-4000-8000-000000000001"),
            ("callTranscriptICalUid", "040000008200E00074C5B7101A82E00800000000SAMPLE"),
            ("meetingOrganizer", Identity("user-organiser")));

    public static JsonObject CallEnded(string? duration = "PT42M10S", int participants = 0, string type = "meeting")
    {
        var people = new JsonArray();
        for (var i = 0; i < participants; i++)
            people.Add((JsonNode)new JsonObject { ["participant"] = Identity($"user-{i}") });
        return Detail("callEnded",
            ("callId", "1f8a2c00-0000-4000-8000-000000000001"),
            ("callDuration", duration),
            ("callEventType", type),
            ("callParticipants", people),
            ("initiator", Identity("user-organiser")));
    }

    public static JsonObject CallStarted(string? type = "meeting") =>
        Detail("callStarted", ("callEventType", type), ("callId", "1f8a2c00-0000-4000-8000-000000000001"), ("initiator", Identity("user-organiser")));

    public static JsonObject MembersAdded(string? initiator, params JsonObject[] members) =>
        Detail("membersAdded",
            ("visibleHistoryStartDateTime", "0001-01-01T00:00:00Z"),
            ("members", Members(members)),
            ("initiator", Identity("user-sam", initiator)));

    public static JsonObject ChatRenamed(string? name = "Sample project") =>
        Detail("chatRenamed", ("chatId", Env.Marketing), ("chatDisplayName", name), ("initiator", Identity("user-sam")));
}

public class EventWordsTests
{
    private static string Words(JsonObject? detail) => Events.Describe(detail);

    [Fact]
    public void A_recording_says_what_became_of_it()
    {
        Assert.Equal("recording available, 40 min: Sample meeting-20261117_100000-Meeting Recording.mp4", Words(Sample.Recording()));
        Assert.Equal("recording available, 40 min", Words(Sample.Recording(name: null)));
        Assert.Equal("recording available: clip.mp4", Words(Sample.Recording(duration: null, name: "clip.mp4")));
        Assert.Equal("recording failed", Words(Sample.Recording("failure")));
        Assert.Equal("recording started", Words(Sample.Recording("initial")));
        Assert.Equal("recording in progress", Words(Sample.Recording("chunkFinished")));
    }

    [Fact]
    public void A_recording_status_it_doesnt_know_is_printed_as_given()
    {
        Assert.Equal("recording (unknownFutureValue)", Words(Sample.Recording("unknownFutureValue")));
        Assert.Equal("recording (archived)", Words(Sample.Recording("archived")));
        Assert.Equal("recording", Words(Sample.Detail("callRecording")));
    }

    [Fact]
    public void A_transcript_is_available()
    {
        Assert.Equal("transcript available", Words(Sample.Transcript()));
    }

    [Fact]
    public void A_call_starting_says_which_kind()
    {
        Assert.Equal("call started", Words(Sample.CallStarted("call")));
        Assert.Equal("meeting started", Words(Sample.CallStarted("meeting")));
        Assert.Equal("screen share started", Words(Sample.CallStarted("screenShare")));
        Assert.Equal("call started", Words(Sample.CallStarted(null)));
        Assert.Equal("call started (unknownFutureValue)", Words(Sample.CallStarted("unknownFutureValue")));
    }

    [Fact]
    public void A_call_ending_says_how_long_and_how_many()
    {
        Assert.Equal("call ended, 42 min", Words(Sample.CallEnded()));
        Assert.Equal("call ended, 42 min, 6 people", Words(Sample.CallEnded(participants: 6)));
        Assert.Equal("call ended, 59 s, 1 person", Words(Sample.CallEnded("PT59S", 1, "call")));
        Assert.Equal("call ended", Words(Sample.CallEnded(duration: null)));
        Assert.Equal("call ended", Words(Sample.CallEnded(duration: "about an hour")));
    }

    [Theory]
    [InlineData("PT40M19.26S", "40 min")]
    [InlineData("PT40M30S", "41 min")]
    [InlineData("PT1H2M", "62 min")]
    [InlineData("P1DT1M", "1441 min")]
    [InlineData("PT59S", "59 s")]
    [InlineData("PT4.203S", "4 s")]
    [InlineData("PT59.7S", "1 min")]
    [InlineData("PT0S", "0 s")]
    [InlineData("PT", null)]
    [InlineData("P", null)]
    [InlineData("42 minutes", null)]
    [InlineData("", null)]
    [InlineData(null, null)]
    public void A_duration_rounds_to_minutes_or_seconds_under_one(string? iso, string? expected)
    {
        Assert.Equal(expected, Events.Duration(iso));
    }

    [Fact]
    public void Members_are_named_or_counted_when_Graph_gives_no_name()
    {
        Assert.Equal("Sam Sample added Alex Example, Jo Bloggs",
            Words(Sample.MembersAdded("Sam Sample", Sample.Member("user-alex", "Alex Example"), Sample.Member("user-jo", "Jo Bloggs"))));
        // Microsoft's own example: no display names at all
        Assert.Equal("2 people added", Words(Sample.MembersAdded(null, Sample.Member("user-alex"), Sample.Member("user-jo"))));
        Assert.Equal("1 person added", Words(Sample.MembersAdded(null, Sample.Member("user-alex"))));
        // one name missing: counted, not half a list
        Assert.Equal("Sam Sample added 2 people", Words(Sample.MembersAdded("Sam Sample", Sample.Member("user-alex", "Alex Example"), Sample.Member("user-jo"))));
        Assert.Equal("Alex Example added", Words(Sample.MembersAdded(null, Sample.Member("user-alex", "Alex Example"))));

        var removed = Sample.Detail("membersDeleted", ("members", Sample.Members(Sample.Member("user-alex", "Alex Example"))), ("initiator", Sample.Identity("user-sam", "Sam Sample")));
        Assert.Equal("Sam Sample removed Alex Example", Words(removed));
        Assert.Equal("1 person removed", Words(Sample.Detail("membersDeleted", ("members", Sample.Members(Sample.Member("user-alex"))), ("initiator", Sample.Identity("user-sam")))));

        Assert.Equal("Alex Example joined", Words(Sample.Detail("membersJoined", ("members", Sample.Members(Sample.Member("user-alex", "Alex Example"))))));
        Assert.Equal("1 person joined", Words(Sample.Detail("membersJoined", ("members", Sample.Members(Sample.Member("user-alex"))))));
        Assert.Equal("Alex Example left", Words(Sample.Detail("membersLeft", ("members", Sample.Members(Sample.Member("user-alex", "Alex Example"))))));
        Assert.Equal("2 people left", Words(Sample.Detail("membersLeft", ("members", Sample.Members(Sample.Member("a"), Sample.Member("b"))))));
    }

    [Fact]
    public void The_other_chat_events_have_words()
    {
        Assert.Equal("chat renamed to \"Sample project\"", Words(Sample.ChatRenamed()));
        Assert.Equal("chat renamed", Words(Sample.ChatRenamed(null)));
        Assert.Equal("message pinned", Words(Sample.Detail("messagePinned", ("eventDateTime", "2026-11-17T10:00:00Z"), ("initiator", Sample.Identity("user-sam")))));
        Assert.Equal("message unpinned", Words(Sample.Detail("messageUnpinned")));
        Assert.Equal("meeting chat settings changed", Words(Sample.Detail("meetingPolicyUpdated", ("meetingChatEnabled", true), ("meetingChatId", Env.Marketing))));
        Assert.Equal("app added: Sample App", Words(Sample.Detail("teamsAppInstalled", ("teamsAppId", "app-1"), ("teamsAppDisplayName", "Sample App"))));
        Assert.Equal("app removed: Sample App", Words(Sample.Detail("teamsAppRemoved", ("teamsAppDisplayName", "Sample App"))));
        Assert.Equal("app updated: Sample App", Words(Sample.Detail("teamsAppUpgraded", ("teamsAppDisplayName", "Sample App"))));
        Assert.Equal("app added", Words(Sample.Detail("teamsAppInstalled", ("teamsAppId", "app-1"))));
    }

    [Theory]
    [InlineData("#microsoft.graph.tabUpdatedEventMessageDetail", "tabUpdated")]
    [InlineData("#microsoft.graph.teamRenamedEventMessageDetail", "teamRenamed")]          // a team's event: no words, chats only
    [InlineData("#microsoft.graph.channelAddedEventMessageDetail", "channelAdded")]
    [InlineData("#microsoft.graph.somethingNewNextYearEventMessageDetail", "somethingNewNextYear")]
    [InlineData("#microsoft.graph.somethingElse", "somethingElse")]
    [InlineData("#contoso.other", "contoso.other")]
    public void A_type_it_doesnt_know_prints_its_trimmed_name(string type, string expected)
    {
        Assert.Equal(expected, Words(new JsonObject { ["@odata.type"] = type, ["anything"] = new JsonObject { ["nested"] = 1 } }));
    }

    [Fact]
    public void No_detail_or_a_malformed_one_is_a_system_event_and_never_throws()
    {
        Assert.Equal("system event", Words(null));
        Assert.Equal("system event", Words([]));                                                        // no @odata.type
        Assert.Equal("system event", Words(new JsonObject { ["@odata.type"] = null }));
        Assert.Equal("system event", Words(new JsonObject { ["@odata.type"] = "" }));
        Assert.Equal("system event", Words(new JsonObject { ["@odata.type"] = 7 }));                    // the type isn't text
        Assert.Equal("system event", Words(new JsonObject { ["@odata.type"] = new JsonObject() }));
        // a field of the wrong kind
        Assert.Equal("system event", Words(Sample.Detail("callRecording", ("callRecordingStatus", 3))));
        Assert.Equal("system event", Words(Sample.Detail("callRecording", ("callRecordingStatus", "success"), ("callRecordingDuration", new JsonArray()))));
        Assert.Equal("system event", Words(Sample.Detail("callEnded", ("callDuration", 42))));
        Assert.Equal("system event", Words(Sample.Detail("membersAdded", ("members", "everyone"))));
        Assert.Equal("system event", Words(Sample.Detail("membersAdded", ("members", new JsonArray(1, 2)))));
        Assert.Equal("system event", Words(Sample.Detail("chatRenamed", ("chatDisplayName", new JsonObject()))));
        Assert.Equal("system event", Words(Sample.Detail("membersAdded", ("members", Sample.Members(Sample.Member("a"))), ("initiator", new JsonObject { ["user"] = "sam" }))));
        Assert.Null(Events.Initiator(new JsonObject { ["initiator"] = "sam" }));
        Assert.Null(Events.Initiator(new JsonObject { ["initiator"] = new JsonObject { ["user"] = new JsonObject { ["displayName"] = 5 } } }));
        Assert.Null(Events.Initiator(null));
    }

    [Fact]
    public void A_name_with_line_breaks_stays_on_one_line()
    {
        Assert.Equal("chat renamed to \"Two lines\"", Words(Sample.ChatRenamed("Two\r\n  lines")));
    }
}

public class ShowEventTests
{
    private static string[] Headings(Env env) =>
        env.Out.ToString().Split('\n').Select(l => l.TrimEnd('\r')).Where(l => l.Length > 0 && !l.StartsWith(' ')).ToArray();

    [Fact]
    public void Show_names_each_system_event_on_its_heading()
    {
        using var env = new Env();
        env.Teams.Event(Env.Marketing, Sample.CallStarted(), "2026-11-17T09:00:00.000Z");
        env.Teams.Event(Env.Marketing, Sample.MembersAdded(null, Sample.Member("user-alex"), Sample.Member("user-jo")), "2026-11-17T09:01:00.000Z");
        env.Teams.Add(Env.Marketing, "<p>hello</p>").Created = "2026-11-17T09:02:00.000Z";
        env.Teams.Event(Env.Marketing, Sample.CallEnded(participants: 6), "2026-11-17T09:42:00.000Z");
        env.Teams.Event(Env.Marketing, Sample.Recording(), "2026-11-17T09:43:00.000Z");
        var transcript = env.Teams.Event(Env.Marketing, Sample.Transcript(), "2026-11-17T09:44:00.000Z");

        Assert.Equal(0, env.Run("show", "marketing", "--last", "50"));
        var headings = Headings(env);
        Assert.Equal(6, headings.Length);
        Assert.EndsWith("  (system)  [meeting started]", headings[0]);
        Assert.EndsWith("  (system)  [2 people added]", headings[1]);
        Assert.EndsWith("  Test User", headings[2]);
        Assert.EndsWith("  (system)  [call ended, 42 min, 6 people]", headings[3]);
        Assert.EndsWith("  (system)  [recording available, 40 min: Sample meeting-20261117_100000-Meeting Recording.mp4]", headings[4]);
        Assert.EndsWith("  (system)  [transcript available]", headings[5]);
        Assert.StartsWith($"{transcript.Id}  ", headings[5]);
        Assert.DoesNotContain("unknownFutureValue", env.Out.ToString());
        Assert.DoesNotContain("systemEventMessage", env.Out.ToString());
        Assert.Contains("  hello", env.Out.ToString());
        Assert.Equal(0, env.Teams.Writes);
    }

    [Fact]
    public void The_header_ignored_the_events_are_still_named()
    {
        using var env = new Env();
        env.Teams.HonourPrefer = false;   // Graph answers unknownFutureValue, as it did before the header was sent
        env.Teams.Event(Env.Marketing, Sample.Recording());
        env.Teams.Event(Env.Marketing, Sample.Recording("failure"), messageType: "unknownFutureValue");
        Assert.Equal(0, env.Run("show", "marketing"));
        Assert.Contains("[recording available, 40 min: ", env.Out.ToString());
        Assert.Contains("[recording failed]", env.Out.ToString());
        Assert.DoesNotContain("unknownFutureValue", env.Out.ToString());
    }

    [Theory]
    [InlineData("systemEventMessage")]
    [InlineData("unknownFutureValue")]
    public void A_system_message_with_no_detail_is_a_system_event(string messageType)
    {
        using var env = new Env();
        env.Teams.Event(Env.Marketing, null, messageType: messageType);
        Assert.Equal(0, env.Run("show", "marketing"));
        Assert.EndsWith("  (system)  [system event]", Assert.Single(ShowEventTests.Headings(env)));
    }

    [Fact]
    public void An_unknown_type_and_a_malformed_detail_are_printed_never_dropped()
    {
        using var env = new Env();
        env.Teams.Event(Env.Marketing, new JsonObject { ["@odata.type"] = "#microsoft.graph.tabUpdatedEventMessageDetail" }, "2026-11-17T09:00:00.000Z");
        env.Teams.Event(Env.Marketing, new JsonObject { ["callRecordingStatus"] = "success" }, "2026-11-17T09:01:00.000Z");
        env.Teams.Event(Env.Marketing, Sample.Detail("callEnded", ("callDuration", 42), ("initiator", "nobody")), "2026-11-17T09:02:00.000Z");
        Assert.Equal(0, env.Run("show", "marketing"));
        var headings = Headings(env);
        Assert.Equal(3, headings.Length);
        Assert.EndsWith("  (system)  [tabUpdated]", headings[0]);
        Assert.EndsWith("  (system)  [system event]", headings[1]);
        Assert.EndsWith("  (system)  [system event]", headings[2]);
        Assert.Equal("", env.Err.ToString());
    }

    [Fact]
    public void The_initiator_replaces_system_when_Graph_names_them()
    {
        using var env = new Env();
        env.Teams.Event(Env.Marketing, Sample.MembersAdded("Sam Sample", Sample.Member("user-alex", "Alex Example")));
        Assert.Equal(0, env.Run("show", "marketing"));
        Assert.EndsWith("  Sam Sample  [Sam Sample added Alex Example]", Assert.Single(Headings(env)));
    }

    [Fact]
    public void One_system_event_by_id_has_the_same_heading_and_a_deleted_one_says_so()
    {
        using var env = new Env();
        var ended = env.Teams.Event(Env.General, Sample.CallEnded());
        Assert.Equal(0, env.Run("show", "general", ended.Id));
        Assert.EndsWith("  (system)  [call ended, 42 min]", Assert.Single(Headings(env)));

        ended.Deleted = true;
        Assert.Equal(0, env.Run("show", "general", ended.Id));
        Assert.Contains("  (deleted)", env.Out.ToString());
    }

    [Fact]
    public void Another_message_type_is_still_printed_as_Graph_gave_it()
    {
        using var env = new Env();
        env.Teams.Add(Env.Marketing, "").MessageType = "chatEvent";
        Assert.Equal(0, env.Run("show", "marketing"));
        Assert.EndsWith("  (system)  [chatEvent]", Assert.Single(Headings(env)));
    }

    [Fact]
    public void Nothing_about_an_event_is_written_to_the_log_or_the_record()
    {
        using var env = new Env();
        env.Teams.Event(Env.Marketing, Sample.MembersAdded("Sam Sample", Sample.Member("user-alex", "Alex Example")));
        env.Teams.Event(Env.Marketing, Sample.Recording());
        Assert.Equal(0, env.Run("show", "marketing"));
        var log = env.Combine("teams-post.log");
        var logged = File.Exists(log) ? File.ReadAllText(log) : "";
        Assert.DoesNotContain("Sam Sample", logged);
        Assert.DoesNotContain("Alex Example", logged);
        Assert.DoesNotContain("Recording", logged);
        Assert.Empty(env.Records);
    }
}

public class ChatHeaderTests
{
    private const string Prefer = "include-unknown-enum-members";

    private static bool ChatRead(string url) =>
        url.StartsWith("/v1.0/me/chats", StringComparison.Ordinal)
        || url.StartsWith("/v1.0/chats/", StringComparison.Ordinal) && !url.Contains("/members", StringComparison.Ordinal);

    [Fact]
    public void Show_sends_the_header_on_the_list_and_on_one_message()
    {
        using var env = new Env();
        var message = env.Teams.Add(Env.Marketing, "<p>first</p>");
        Assert.Equal(0, env.Run("show", "marketing"));
        Assert.Equal(0, env.Run("show", "marketing", message.Id));
        Assert.Equal(2, env.Teams.Prefers.Count);
        Assert.All(env.Teams.Prefers, r => Assert.Equal(Prefer, r.Prefer));
    }

    [Fact]
    public void Unanswered_sends_it_on_every_chat_read_and_not_on_me()
    {
        using var env = new Env();
        env.Teams.ChatPageSize = 2;   // so /me/chats is read in pages, by @odata.nextLink
        env.Teams.AddChat(People.AlexChat, "oneOnOne", null, People.Alex);
        env.Teams.Say(People.AlexChat, People.Alex, "<p>Any news?</p>", "2026-11-17T09:00:00Z");
        env.Teams.AddChat(People.Design, "group", "Design review", People.Sam);
        env.Teams.Say(People.Design, People.Sam, "<p>And here?</p>", "2026-11-17T08:00:00Z");
        env.Teams.AddChat(People.PatChat, "oneOnOne", null, People.Pat);
        env.Teams.Say(People.PatChat, People.Pat, "<p>Hello?</p>", "2026-11-17T07:00:00Z");
        Assert.Equal(0, env.Run("unanswered", "--json"));

        var reads = env.Teams.Prefers;
        Assert.All(reads, r => Assert.Equal("GET", r.Method));
        Assert.Equal(2, reads.Count(r => r.Url.StartsWith("/v1.0/me/chats", StringComparison.Ordinal)));
        Assert.Equal(3, reads.Count(r => r.Url.Contains("/messages", StringComparison.Ordinal)));
        Assert.All(reads.Where(r => ChatRead(r.Url)), r => Assert.Equal(Prefer, r.Prefer));
        var me = Assert.Single(reads, r => r.Url.StartsWith("/v1.0/me?", StringComparison.Ordinal));
        Assert.Null(me.Prefer);
    }

    [Fact]
    public void A_post_with_a_file_sends_it_on_the_chat_reads_only()
    {
        using var env = new Env();
        env.Teams.AddChat(People.Project, "group", "Project chat", People.Alex);
        var attachment = env.Combine("notes.md");
        File.WriteAllText(attachment, "notes");
        Assert.Equal(0, env.Run("post", "--chat", People.Project, env.MessageFile, "--attach", attachment, "--yes"));

        var requests = env.Teams.Prefers;
        // the chat itself and the read-back carry it
        Assert.Contains(requests, r => r.Method == "GET" && r.Url == $"/v1.0/chats/{People.Project}" && r.Prefer == Prefer);
        Assert.Contains(requests, r => r.Method == "GET" && r.Url.Contains("/messages/", StringComparison.Ordinal) && r.Prefer == Prefer);
        // /me, the members, the drive reads and every write don't
        Assert.Contains(requests, r => r.Url.Contains("/me/drive/", StringComparison.Ordinal) && r.Method == "GET");
        Assert.All(requests.Where(r => r.Method != "GET" || !ChatRead(r.Url)), r => Assert.Null(r.Prefer));
        Assert.All(requests.Where(r => r.Method == "GET" && ChatRead(r.Url)), r => Assert.Equal(Prefer, r.Prefer));
    }
}

public class UnansweredWithEventsTests
{
    /// <summary>A chat whose newest messages are system events, after someone else's question.</summary>
    private static void Scene(FakeTeams teams, string eventType)
    {
        teams.AddChat(People.Events, "group", "Events", People.Alex);
        teams.Say(People.Events, People.Me, "<p>done</p>", "2026-11-16T09:00:00Z");
        teams.Say(People.Events, People.Alex, "<p>thanks, and the rest?</p>", "2026-11-17T06:00:00Z");
        teams.Event(People.Events, Sample.MembersAdded("Alex Example", Sample.Member("user-jo", "Jo Bloggs")), "2026-11-17T09:00:00Z", eventType);
        teams.Event(People.Events, Sample.Recording(), "2026-11-17T10:00:00Z", eventType);

        // only events since his last word: not listed
        teams.AddChat(People.Sync, "group", "Quiet", People.Sam);
        teams.Say(People.Sync, People.Sam, "<p>ok?</p>", "2026-11-17T05:00:00Z");
        teams.Say(People.Sync, People.Me, "<p>ok</p>", "2026-11-17T05:30:00Z");
        teams.Event(People.Sync, Sample.CallEnded(), "2026-11-17T09:30:00Z", eventType);
    }

    private static string Run(string eventType, bool honour, params string[] args)
    {
        using var env = new Env();
        env.Teams.HonourPrefer = honour;
        Scene(env.Teams, eventType);
        Assert.Equal(0, env.Run(args));
        Assert.Equal(0, env.Teams.Writes);
        return env.Out.ToString();
    }

    [Theory]
    [InlineData("systemEventMessage", true)]
    [InlineData("systemEventMessage", false)]
    [InlineData("unknownFutureValue", true)]
    public void Unanswered_json_is_the_same_whatever_Graph_calls_a_system_event(string eventType, bool honour)
    {
        var json = JsonNode.Parse(Run(eventType, honour, "unanswered", "--json"))!;
        var chat = Assert.Single((JsonArray)json["chats"]!)!;
        Assert.Equal(People.Events, (string?)chat["chat"]);
        var message = Assert.Single((JsonArray)chat["messages"]!)!;
        Assert.Equal("thanks, and the rest?", (string?)message["text"]);
        Assert.Equal("Alex Example", (string?)message["from"]);
        Assert.Equal((string?)message["id"], (string?)chat["replyTo"]);
        // nothing of an event in it: no new keys, no event text
        Assert.Equal(["id", "from", "created", "text"], message.AsObject().Select(p => p.Key).ToArray());
        Assert.DoesNotContain("recording", json.ToJsonString(), StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("Jo Bloggs", json.ToJsonString());
    }

    [Fact]
    public void Unanswered_reads_the_same_with_and_without_the_header_honoured()
    {
        var expected = Run("systemEventMessage", true, "unanswered", "--json");
        Assert.Equal(expected, Run("systemEventMessage", false, "unanswered", "--json"));
        Assert.Equal(expected, Run("unknownFutureValue", true, "unanswered", "--json"));
        var text = Run("systemEventMessage", true, "unanswered");
        Assert.Equal(text, Run("unknownFutureValue", false, "unanswered"));
        Assert.DoesNotContain("recording", text, StringComparison.OrdinalIgnoreCase);
    }
}
