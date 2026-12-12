using System.Text.Json.Nodes;

namespace TeamsPost.Tests;

/// <summary>quiet: the inverse of unanswered's fixtures. Env's clock is Tue 17 Nov 2026 10:30 UTC, so the default
/// window (2 to 15 working days back) runs from Tue 27 Oct 10:30 to Fri 13 Nov 10:30. Every name is made up.</summary>
public class QuietTests
{
    private static readonly (string, string) Robin = ("user-robin", "Robin Outside");
    private static readonly (string, string) Jordan = ("user-jordan", "Jordan Doe");
    private static readonly (string, string) Casey = ("user-casey", "Casey Crowd");
    private static readonly (string, string) Lee = ("user-lee", "Lee Lister");

    private const string AlexChat = People.AlexChat;
    private const string Project = People.Project;
    private const string Design = People.Design;
    private const string Ops = "19:ops0000000000000000000000000000000@thread.v2";
    private const string Sync = People.Sync;
    private const string Standup = People.Standup;
    private const string PatChat = People.PatChat;
    private const string Events = People.Events;
    private const string BotChat = People.BotChat;
    private const string Gone = People.Gone;
    private const string SamChat = "19:sam_me@unq.gbl.spaces";
    private const string OldChat = "19:old_me@unq.gbl.spaces";
    private const string DeckChat = "19:deck_me@unq.gbl.spaces";
    private const string FyiChat = "19:fyi_me@unq.gbl.spaces";
    private const string RobinChat = "19:robin_me@unq.gbl.spaces";
    private const string JordanChat = "19:jordan_me@unq.gbl.spaces";
    private const string Crowd = "19:crowd000000000000000000000000000@thread.v2";
    private const string Everyone = "19:everyone0000000000000000000000@thread.v2";
    private const string Lunch = "19:lunch000000000000000000000000000@thread.v2";
    private const string Quoted = "19:quoted_me@unq.gbl.spaces";

    private static JsonNode Json(Env env) => JsonNode.Parse(env.Out.ToString())!;

    private static List<string> Listed(Env env) =>
        ((JsonArray)Json(env)["candidates"]!).Select(c => (string)c!["chat"]!).ToList();

    private static JsonNode Ask(Env env, string chat) =>
        ((JsonArray)Json(env)["candidates"]!).Single(c => (string?)c!["chat"] == chat)!;

    private static int Excluded(Env env, string why) => (int?)Json(env)["excluded"]![why] ?? 0;

    private static JsonArray Mentions(params (string Id, string Name)[] people)
    {
        var array = new JsonArray();
        for (var i = 0; i < people.Length; i++)
            array.Add((JsonNode)new JsonObject
            {
                ["id"] = i, ["mentionText"] = people[i].Name,
                ["mentioned"] = new JsonObject { ["user"] = new JsonObject { ["id"] = people[i].Id, ["displayName"] = people[i].Name } },
            });
        return array;
    }

    /// <summary>Every case at once.</summary>
    private static void Scene(FakeTeams teams)
    {
        // 1:1, his ask (two messages) on Wed 11 Nov, no answer: listed, direct, a question and a request
        teams.AddChat(AlexChat, "oneOnOne", null, People.Alex);
        teams.Say(AlexChat, People.Alex, "<p>hi</p>", "2026-11-10T09:00:00Z");
        teams.Say(AlexChat, People.Me, "<p>morning</p>", "2026-11-11T08:50:00Z");
        teams.Say(AlexChat, People.Me, "<p>Can you send the figures?</p>", "2026-11-11T09:00:00Z");

        // Alex has written since, in another chat (last there, so not even read): contact_since
        teams.AddChat(Lunch, "group", "Lunch", People.Alex, People.Pat);
        teams.Say(Lunch, People.Alex, "<p>Anyone for lunch?</p>", "2026-11-16T11:00:00Z");

        // group, Sam named (not @mentioned): listed, asked of Sam alone
        teams.AddChat(Project, "group", "Project chat", People.Alex, People.Sam);
        teams.Say(Project, People.Me, "<p>Sam, could you check the plan by Friday?</p>", "2026-11-12T11:00:00Z");

        // group, no one named or @mentioned: left out (decision 9)
        teams.AddChat(Design, "group", "Design review", People.Sam, People.Pat);
        teams.Say(Design, People.Me, "<p>any thoughts on this?</p>", "2026-11-12T09:00:00Z");

        // group, Pat @mentioned: listed with the mention
        teams.AddChat(Ops, "group", "Ops", People.Sam, People.Pat);
        teams.Say(Ops, People.Me, "<p><at id=\"0\">Pat Person</at> can you approve the change</p>", "2026-11-10T14:00:00Z",
            FakeTeams.MentionOf("user-pat", "Pat Person"));

        // meeting chats: only with an @mention
        teams.AddChat(Sync, "meeting", "Weekly sync", People.Sam);
        teams.Say(Sync, People.Me, "<p>Slides up?</p>", "2026-11-11T07:00:00Z");
        teams.AddChat(Standup, "meeting", "Standup", People.Alex);
        teams.Say(Standup, People.Me, "<p><at id=\"0\">Alex Example</at> can you cover Friday?</p>", "2026-11-11T07:30:00Z",
            FakeTeams.MentionOf("user-alex", "Alex Example"));

        // 1:1, Pat answered: not listed, and not read (unless --replied)
        teams.AddChat(PatChat, "oneOnOne", null, People.Pat);
        teams.Say(PatChat, People.Me, "<p>Can you send it?</p>", "2026-11-09T09:00:00Z");
        teams.Say(PatChat, People.Pat, "<p>Sent</p>", "2026-11-10T09:00:00Z");

        // a system event after his ask: it doesn't count
        teams.AddChat(Events, "oneOnOne", null, People.Alex);
        teams.Say(Events, People.Me, "<p>Could you share the notes?</p>", "2026-11-11T10:00:00Z");
        teams.Say(Events, People.Alex, "", "2026-11-16T10:00:00Z").MessageType = "systemEventMessage";

        // a bot after his ask: it doesn't count
        teams.AddChat(BotChat, "group", "Bot chat", People.Sam);
        teams.Say(BotChat, People.Me, "<p>Sam, can you confirm the date?</p>", "2026-11-12T08:00:00Z");
        teams.Say(BotChat, People.Bot, "<p>Approval needed?</p>", "2026-11-16T09:30:00Z").App = true;

        // Pat's answer deleted: still quiet
        teams.AddChat(Gone, "group", "Gone", People.Pat);
        teams.Say(Gone, People.Me, "<p>Pat, please send the link</p>", "2026-11-12T06:00:00Z");
        teams.Say(Gone, People.Pat, "<p>here</p>", "2026-11-13T06:05:00Z").Deleted = true;

        // too recent (Mon 16 Nov): not yet quiet for two working days
        teams.AddChat(SamChat, "oneOnOne", null, People.Sam);
        teams.Say(SamChat, People.Me, "<p>Can you call me?</p>", "2026-11-16T09:00:00Z");

        // too old (Mon 26 Oct): before the window
        teams.AddChat(OldChat, "oneOnOne", null, People.Pat);
        teams.Say(OldChat, People.Me, "<p>Can you look?</p>", "2026-10-26T09:00:00Z");

        // no ask signal
        teams.AddChat(DeckChat, "oneOnOne", null, People.Sam);
        teams.Say(DeckChat, People.Me, "<p>Here's the deck.</p>", "2026-11-12T09:30:00Z");

        // an FYI
        teams.AddChat(FyiChat, "oneOnOne", null, People.Pat);
        teams.Say(FyiChat, People.Me, "<p>FYI the release moved to Thursday, can you note it</p>", "2026-11-12T09:40:00Z");

        // outside the organisation
        teams.Outsiders.Add("user-robin");
        teams.AddChat(RobinChat, "oneOnOne", null, Robin);
        teams.Say(RobinChat, People.Me, "<p>Can you confirm the order?</p>", "2026-11-12T10:00:00Z");

        // personnel: listed, but the text is kept out
        teams.AddChat(JordanChat, "oneOnOne", null, Jordan);
        teams.Say(JordanChat, People.Me, "<p>Can you send me the review form?</p>", "2026-11-12T10:05:00Z");

        // a crowd: four people @mentioned
        teams.AddChat(Crowd, "group", "Crowd", People.Alex, People.Sam, People.Pat, Casey);
        teams.Say(Crowd, People.Me, "<p>can you all check?</p>", "2026-11-12T10:10:00Z",
            Mentions(People.Alex, People.Sam, People.Pat, Casey));

        // @everyone (a conversation mention): a crowd
        teams.AddChat(Everyone, "group", "Everyone", People.Alex, Lee);
        teams.Say(Everyone, People.Me, "<p><at id=\"0\">Everyone</at> please fill in the form</p>", "2026-11-12T10:15:00Z",
            [new JsonObject { ["id"] = 0, ["mentionText"] = "Everyone", ["mentioned"] = new JsonObject {
                ["conversation"] = new JsonObject { ["id"] = Everyone, ["conversationIdentityType"] = "chat" } } }]);

        // his message quotes Alex's question, and his only "?" is in a link: no signal
        teams.AddChat(Quoted, "oneOnOne", null, People.Alex);
        teams.Say(Quoted, People.Alex, "<p>Is it done?</p>", "2026-11-09T09:00:00Z");
        teams.Say(Quoted, People.Me, "<attachment id=\"1\"></attachment><p>Done, see https://x.example/a?b=c</p>", "2026-11-09T09:05:00Z");
    }

    [Fact]
    public void Lists_his_asks_with_no_reply_oldest_first_and_sends_nothing()
    {
        using var env = new Env();
        Scene(env.Teams);
        Assert.Equal(0, env.Run("quiet", "--json"));
        Assert.Equal([Ops, Standup, AlexChat, Events, Gone, BotChat, JordanChat, Project], Listed(env));

        var root = Json(env);
        Assert.Equal("chat", (string?)root["channel"]);
        Assert.Equal("2 to 15 working days", (string?)root["window"]);
        Assert.Equal("2026-10-27T10:30:00+00:00", (string?)root["since"]);
        Assert.Equal("2026-11-13T10:30:00+00:00", (string?)root["until"]);

        var alex = Ask(env, AlexChat);
        var asked = env.Teams.Messages.Single(m => m.Chat == AlexChat && m.Html.Contains("figures", StringComparison.Ordinal));
        Assert.Equal($"{AlexChat}/{asked.Id}", (string?)alex["key"]);
        Assert.Equal(asked.Id, (string?)alex["message"]);
        Assert.Equal(2, ((JsonArray)alex["messages"]!).Count);
        Assert.Contains(Uri.EscapeDataString(AlexChat), (string?)alex["link"]);
        Assert.Equal("Alex Example", (string?)alex["title"]);
        Assert.Equal("oneOnOne", (string?)alex["chat_type"]);
        Assert.Equal("2026-11-11T09:00:00+00:00", (string?)alex["asked"]);
        Assert.Equal("2026-11-11T08:50:00+00:00", (string?)alex["first_asked"]);
        Assert.Equal(4, (int)alex["working_days_quiet"]!);
        var who = Assert.Single((JsonArray)alex["who"]!)!;
        Assert.Equal("Alex Example", (string?)who["name"]);
        Assert.Equal("alex.example@example.com", (string?)who["email"]);
        Assert.Equal("user-alex", (string?)who["user_id"]);
        Assert.False((bool)who["external"]!);
        Assert.True((bool)alex["flags"]!["direct"]!);
        Assert.True((bool)alex["flags"]!["question"]!);
        Assert.Empty((JsonArray)alex["flags"]!["mentions"]!);
        Assert.Equal(["question", "request: can you"], ((JsonArray)alex["signals"]!).Select(s => (string)s!));
        Assert.False((bool)alex["sensitive"]!);
        Assert.Equal("morning\nCan you send the figures?", (string?)alex["text"]);
        Assert.False((bool)alex["replied"]!);
        Assert.Null(alex["reply"]);
        var contact = Assert.Single((JsonArray)alex["contact_since"]!)!;
        Assert.Equal("chat", (string?)contact["channel"]);
        Assert.Equal(Lunch, (string?)contact["chat"]);
        Assert.Equal("2026-11-16T11:00:00+00:00", (string?)contact["when"]);
        Assert.Equal("Anyone for lunch?", (string?)contact["text"]);
        Assert.False((bool)contact["sensitive"]!);

        // a named person in a group, and an @mention
        var project = Ask(env, Project);
        Assert.Equal(["Sam Sample"], ((JsonArray)project["who"]!).Select(w => (string)w!["name"]!));
        Assert.Contains("request: by friday", ((JsonArray)project["signals"]!).Select(s => (string)s!));
        var ops = Ask(env, Ops);
        Assert.Equal(["Pat Person"], ((JsonArray)ops["who"]!).Select(w => (string)w!["name"]!));
        Assert.Equal(["Pat Person"], ((JsonArray)ops["flags"]!["mentions"]!).Select(w => (string)w!));
        Assert.Contains("mention", ((JsonArray)ops["signals"]!).Select(s => (string)s!));
        Assert.False((bool)ops["flags"]!["question"]!);

        // the reasons, counted (no content)
        Assert.Equal(1, Excluded(env, "no one @mentioned or named"));
        Assert.Equal(1, Excluded(env, "meeting chat with no @mention"));
        Assert.Equal(1, Excluded(env, "not quiet long enough yet"));
        Assert.Equal(2, Excluded(env, "no ask signal"));
        Assert.Equal(1, Excluded(env, "fyi (skip_phrases)"));
        Assert.Equal(1, Excluded(env, "external"));
        Assert.Equal(1, Excluded(env, "crowd (more than max_recipients)"));
        Assert.Equal(1, Excluded(env, "crowd (@everyone)"));

        // reads only: nothing written, the answered chat not read, only Chat.Read and User.Read asked for
        Assert.Equal(0, env.Teams.Writes);
        Assert.All(env.Teams.Requests, r => Assert.Equal("GET", r.Method));
        Assert.DoesNotContain(env.Teams.Requests, r => r.Url.Contains(PatChat, StringComparison.Ordinal));
        Assert.All(env.Teams.Scopes, s => Assert.True(s.All(x => x is "Chat.Read" or "User.Read"), string.Join(",", s)));
    }

    [Fact]
    public void A_personnel_thread_or_a_never_term_keeps_the_text_out()
    {
        using var env = new Env(Env.Settings + "\n[quiet]\nnever_terms = ['\\bbluebird\\b']\n");
        Scene(env.Teams);
        env.Teams.AddChat("19:bird_me@unq.gbl.spaces", "oneOnOne", null, People.Sam);
        env.Teams.Say("19:bird_me@unq.gbl.spaces", People.Me, "<p>Any news on Bluebird?</p>", "2026-11-12T10:20:00Z");
        Assert.Equal(0, env.Run("quiet", "--json"));
        foreach (var chat in new[] { JordanChat, "19:bird_me@unq.gbl.spaces" })
        {
            var ask = Ask(env, chat);
            Assert.True((bool)ask["sensitive"]!);
            Assert.Null(ask["text"]);
        }
        Assert.DoesNotContain("review form", env.Out.ToString());
        Assert.DoesNotContain("Bluebird", env.Out.ToString());

        // a contact since that's sensitive keeps its text out too, and says so
        env.Teams.AddChat("19:catchup0000000000000000000000000@thread.v2", "group", "Catch-up", People.Alex);
        env.Teams.Say("19:catchup0000000000000000000000000@thread.v2", People.Alex, "<p>Back from sick leave</p>", "2026-11-16T12:00:00Z");
        Assert.Equal(0, env.Run("quiet", "--json"));
        var sick = ((JsonArray)Ask(env, AlexChat)["contact_since"]!).Single(c => (string?)c!["chat"] == "19:catchup0000000000000000000000000@thread.v2")!;
        Assert.True((bool)sick["sensitive"]!);
        Assert.Null(sick["text"]);
        Assert.DoesNotContain("sick leave", env.Out.ToString());

        Assert.Equal(0, env.Run("quiet"));
        Assert.Contains("(sensitive: the text isn't shown)", env.Out.ToString());
        Assert.DoesNotContain("review form", env.Out.ToString());
    }

    [Fact]
    public void Replied_also_lists_the_answered_asks_marked_with_who_answered()
    {
        using var env = new Env();
        Scene(env.Teams);
        // in a group, someone not asked answers for Sam
        env.Teams.Say(Project, People.Alex, "<p>Sam's away, I'll check it</p>", "2026-11-13T09:00:00Z");
        Assert.Equal(0, env.Run("quiet", "--json"));
        Assert.DoesNotContain(PatChat, Listed(env));
        Assert.DoesNotContain(Project, Listed(env));

        Assert.Equal(0, env.Run("quiet", "--json", "--replied"));
        var pat = Ask(env, PatChat);
        Assert.True((bool)pat["replied"]!);
        Assert.False((bool)pat["replied_by_other"]!);
        Assert.Equal("Pat Person", (string?)pat["reply"]!["from"]);
        Assert.Equal("2026-11-10T09:00:00+00:00", (string?)pat["reply"]!["when"]);
        Assert.True((bool)pat["reply"]!["by_asked"]!);
        var project = Ask(env, Project);
        Assert.True((bool)project["replied"]!);
        Assert.True((bool)project["replied_by_other"]!);
        Assert.False((bool)Ask(env, AlexChat)["replied"]!);
    }

    [Fact]
    public void The_window_moves_with_the_command_line_and_days_off()
    {
        using var env = new Env();
        Scene(env.Teams);
        // Fri 13 Nov off: two working days back is Thu 12 10:30, so Thursday 11:00's ask isn't quiet yet
        Assert.Equal(0, env.Run("quiet", "--json", "--days-off", "2026-11-13"));
        Assert.DoesNotContain(Project, Listed(env));
        Assert.Equal("2026-11-12T10:30:00+00:00", (string?)Json(env)["until"]);
        Assert.Equal(["2026-11-13"], ((JsonArray)Json(env)["days_off"]!).Select(d => (string)d!));
        Assert.Equal(3, (int)Ask(env, AlexChat)["working_days_quiet"]!);

        // three working days back at most: Thu 12 10:30 onwards
        Assert.Equal(0, env.Run("quiet", "--json", "--max-working-days", "3"));
        Assert.Equal([Project], Listed(env));

        // one working day: Monday's ask is quiet enough
        Assert.Equal(0, env.Run("quiet", "--json", "--min-working-days", "1"));
        Assert.Contains(SamChat, Listed(env));

        // and the settings, the backtest's 30 working days reaching Mon 26 Oct
        using var wide = new Env(Env.Settings + "\n[quiet]\nmin_working_days = 3\nmax_working_days = 30\n");
        Scene(wide.Teams);
        Assert.Equal(0, wide.Run("quiet", "--json"));
        Assert.Contains(OldChat, Listed(wide));
        Assert.DoesNotContain(Project, Listed(wide));   // Thu 12 11:00 is under three working days
        Assert.Equal("3 to 30 working days", (string?)Json(wide)["window"]);
    }

    [Fact]
    public void Working_days_skip_weekends_and_days_off()
    {
        var tuesday = new DateTimeOffset(2026, 12, 29, 9, 0, 0, TimeSpan.Zero);
        HashSet<DateOnly> off = [new(2026, 12, 25), new(2026, 12, 28)];
        Assert.Equal(new DateTimeOffset(2026, 12, 23, 9, 0, 0, TimeSpan.Zero), QuietSettings.WorkingDaysBack(tuesday, 2, off));
        Assert.Equal(new DateTimeOffset(2026, 12, 25, 9, 0, 0, TimeSpan.Zero), QuietSettings.WorkingDaysBack(tuesday, 2, new HashSet<DateOnly>()));
        Assert.Equal(2, QuietSettings.WorkingDaysSince(tuesday, new DateTimeOffset(2026, 12, 23, 8, 0, 0, TimeSpan.Zero), off));
        Assert.Equal(0, QuietSettings.WorkingDaysSince(tuesday, tuesday.AddHours(-1), off));
    }

    [Fact]
    public void External_people_are_left_out_unless_the_settings_say()
    {
        using var env = new Env(Env.Settings + "\n[quiet]\nexternal = true\n");
        Scene(env.Teams);
        Assert.Equal(0, env.Run("quiet", "--json"));
        var robin = Ask(env, RobinChat);
        Assert.True((bool)robin["external"]!);
        Assert.True((bool)robin["who"]![0]!["external"]!);
    }

    [Fact]
    public void Without_require_signal_a_plain_message_counts_but_a_short_thanks_doesnt()
    {
        using var env = new Env(Env.Settings + "\n[quiet]\nrequire_signal = false\n");
        Scene(env.Teams);
        env.Teams.AddChat("19:thanks_me@unq.gbl.spaces", "oneOnOne", null, People.Sam);
        env.Teams.Say("19:thanks_me@unq.gbl.spaces", People.Me, "<p>Thanks Sam, that's great</p>", "2026-11-12T10:30:00Z");
        Assert.Equal(0, env.Run("quiet", "--json"));
        Assert.Contains(DeckChat, Listed(env));
        Assert.Empty((JsonArray)Ask(env, DeckChat)["signals"]!);
        Assert.DoesNotContain("19:thanks_me@unq.gbl.spaces", Listed(env));
        Assert.Equal(1, Excluded(env, "thanks"));
    }

    [Fact]
    public void The_unanswered_skip_lists_apply()
    {
        using var env = new Env(Env.Settings + $"\n[unanswered]\nskip_chats = [\"{AlexChat}\", \"^ops$\"]\nskip_senders = [\"jordan doe\"]\n");
        Scene(env.Teams);
        Assert.Equal(0, env.Run("quiet", "--json"));
        var listed = Listed(env);
        Assert.DoesNotContain(AlexChat, listed);
        Assert.DoesNotContain(Ops, listed);
        Assert.DoesNotContain(JordanChat, listed);
        Assert.Contains(Project, listed);
    }

    [Fact]
    public void It_reads_every_page_of_chats_back_to_the_window()
    {
        using var env = new Env();
        Scene(env.Teams);
        env.Teams.ChatPageSize = 2;
        Assert.Equal(0, env.Run("quiet", "--json"));
        Assert.Equal([Ops, Standup, AlexChat, Events, Gone, BotChat, JordanChat, Project], Listed(env));
    }

    [Fact]
    public void The_text_output_lists_the_same()
    {
        using var env = new Env();
        Scene(env.Teams);
        Assert.Equal(0, env.Run("quiet"));
        var output = env.Out.ToString();
        Assert.Contains("(2 to 15 working days back): 8 asks of yours with no reply.", output);
        Assert.Contains("Alex Example  (one-to-one; direct, question, request: can you)", output);
        Assert.Contains("  asked Alex Example, Wed 11 Nov ", output);
        Assert.Contains("(4 working days quiet)", output);
        Assert.Contains($"  chat {AlexChat}", output);
        Assert.Contains("    Can you send the figures?", output);
        Assert.Contains("Left out: ", output);
        Assert.DoesNotContain("Weekly sync", output);
    }

    [Fact]
    public void A_long_run_keeps_the_newest_text_within_the_limit()
    {
        using var env = new Env();
        env.Teams.AddChat(AlexChat, "oneOnOne", null, People.Alex);
        for (var i = 0; i < 5; i++)
            env.Teams.Say(AlexChat, People.Me, $"<p>{i}{new string('x', 499)}</p>", $"2026-11-11T0{i}:00:00Z");
        env.Teams.Say(AlexChat, People.Me, "<p>So can you?</p>", "2026-11-11T08:00:00Z");
        Assert.Equal(0, env.Run("quiet", "--json"));
        var text = (string)Ask(env, AlexChat)["text"]!;
        Assert.True(text.Length <= 1500, text.Length.ToString(System.Globalization.CultureInfo.InvariantCulture));
        Assert.EndsWith("\nSo can you?", text);
        Assert.DoesNotContain("0xxx", text);
    }

    [Theory]
    [InlineData("min_working_days = 5\nmax_working_days = 3", "is more than max_working_days")]
    [InlineData("days = 2", "unknown setting 'days'")]
    [InlineData("max_working_days = 61", "max_working_days must be a whole number from 1 to 60")]
    [InlineData("require_signal = \"yes\"", "require_signal must be true or false")]
    [InlineData("personnel_patterns = [\"(\"]", "personnel_patterns \"(\" isn't a regular expression")]
    [InlineData("never_terms = \"x\"", "never_terms must be a list of regular expressions")]
    public void Bad_settings_are_refused(string settings, string message)
    {
        using var env = new Env(Env.Settings + "\n[quiet]\n" + settings + "\n");
        Assert.Equal(2, env.Run("quiet"));
        Assert.Contains(message, env.Err.ToString());
    }

    [Theory]
    [InlineData("--days-off", "13/11/2026", "expected dates as YYYY-MM-DD")]
    [InlineData("--max-working-days", "0", "expected a number from 1 to 60")]
    [InlineData("--min-working-days", "x", "expected a number from 1 to 60")]
    [InlineData("--hours", "3", "unrecognized arguments: --hours")]
    public void Bad_arguments_are_refused(string option, string value, string message)
    {
        using var env = new Env();
        Assert.Equal(2, env.Run("quiet", option, value));
        Assert.Contains(message, env.Err.ToString());
    }

    [Fact]
    public void A_window_the_wrong_way_round_is_refused()
    {
        using var env = new Env();
        Assert.Equal(2, env.Run("quiet", "--min-working-days", "5", "--max-working-days", "3"));
        Assert.Contains("no more than the second", env.Err.ToString());
    }
}
