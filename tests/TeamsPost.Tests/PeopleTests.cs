using System.Text.Json.Nodes;

namespace TeamsPost.Tests;

/// <summary>post --people: a file posted to named people, in the chat with exactly them and the sender, or in a new
/// one created as part of the send. Everything against the fake Teams and directory.</summary>
public class PeopleTests
{
    private const string AlexAndSam = "19:alexsam0000000000000000000000@thread.v2";
    private static readonly (string Id, string Name) Twin1 = ("user-twin1", "Chris Twin");
    private static readonly (string Id, string Name) Twin2 = ("user-twin2", "Chris Twin");
    private static readonly (string Id, string Name) Gus = ("user-gus", "Gus Guest");

    private static Env Scene(string settings = Env.Settings)
    {
        var env = new Env(settings);
        foreach (var person in new[] { People.Alex, People.Sam, People.Pat, Twin1, Twin2 })
            env.Teams.Person(person);
        env.Teams.Person(Gus, guest: true);
        env.Teams.Directory.Add((FakeTeams.MeId, FakeTeams.MeName, "me@example.com", "me@example.com"));
        File.WriteAllText(env.MessageFile, "Notes from today\n");
        return env;
    }

    private static List<string> Lines(Env env) => env.Out.ToString().Split('\n').Select(l => l.TrimEnd('\r')).ToList();

    private static JsonNode Created(Env env) => Assert.Single(env.Teams.CreatedChats);

    [Fact]
    public void One_person_goes_to_the_existing_one_to_one_not_a_group_or_meeting_chat_with_them()
    {
        using var env = Scene();
        env.Teams.AddChat("19:meeting_alex@thread.v2", "meeting", "Catch-up", People.Alex);
        env.Teams.AddChat("19:groupalex@thread.v2", "group", "Just us", People.Alex);
        env.Teams.AddChat(People.AlexChat, "oneOnOne", null, People.Alex);

        Assert.Equal(0, env.Run("post", "--people", "Alex Example", env.MessageFile));
        Assert.Equal($"To the existing one-to-one with Alex Example (chat {People.AlexChat}):", Lines(env)[0]);
        Assert.Contains("  Notes from today", Lines(env));
        Assert.Equal(0, env.Teams.Writes);

        Assert.Equal(0, env.Run("post", "--people", "alex example", env.MessageFile, "--yes"));
        Assert.Equal(People.AlexChat, Assert.Single(env.Teams.Messages).Chat);
        Assert.Empty(env.Teams.CreatedChats);
        var record = Assert.Single(env.Records);
        Assert.Equal((Commands.ChatTarget, People.AlexChat, "posted"), (record.Target, record.Chat, record.Status));
    }

    [Fact]
    public void Several_people_go_to_the_group_chat_with_exactly_them_by_name_or_address()
    {
        using var env = Scene();
        env.Teams.AddChat("19:withpat@thread.v2", "group", "Plus Pat", People.Alex, People.Sam, People.Pat);   // someone else in it
        env.Teams.AddChat("19:meeting_alexsam@thread.v2", "meeting", "Design review", People.Alex, People.Sam);
        env.Teams.AddChat("19:justalex@thread.v2", "group", "Alex only", People.Alex);
        env.Teams.AddChat(AlexAndSam, "group", null, People.Sam, People.Alex);

        Assert.Equal(0, env.Run("post", "--people", "sam.sample@example.com, ALEX EXAMPLE", env.MessageFile, "--yes"));
        Assert.Equal($"To the existing group chat with Sam Sample, Alex Example (chat {AlexAndSam}):", Lines(env)[0]);
        Assert.Equal(AlexAndSam, Assert.Single(env.Teams.Messages).Chat);
        Assert.Empty(env.Teams.CreatedChats);
        Assert.Contains("Read back OK.", env.Out.ToString());
    }

    [Fact]
    public void Of_several_chats_with_exactly_those_people_the_most_recently_active_is_used_and_it_says_so()
    {
        using var env = Scene();
        env.Teams.AddChat("19:older@thread.v2", "group", "Older", People.Alex, People.Sam);
        env.Teams.Say("19:older@thread.v2", People.Alex, "<p>old</p>", "2026-11-01T09:00:00Z");
        env.Teams.AddChat(AlexAndSam, "group", "Newer", People.Alex, People.Sam);
        env.Teams.Say(AlexAndSam, People.Sam, "<p>new</p>", "2026-11-16T09:00:00Z");
        env.Teams.ChatPageSize = 1;   // and across pages

        Assert.Equal(0, env.Run("post", "--people", "Alex Example, Sam Sample", env.MessageFile, "--topic", "Ignored", "--yes"));
        var lines = Lines(env);
        Assert.Equal($"To the existing group chat with Alex Example, Sam Sample (chat {AlexAndSam}):", lines[0]);
        Assert.StartsWith("(2 chats have exactly these members; this is the most recently active, last message ", lines[1]);
        Assert.Equal("(--topic isn't used: the chat already exists, named \"Newer\".)", lines[2]);
        Assert.Single(env.Teams.Messages, m => m.Chat == AlexAndSam && m.FromId == FakeTeams.MeId);
        Assert.Empty(env.Teams.CreatedChats);
    }

    [Fact]
    public void With_no_such_chat_the_preview_says_one_would_be_created_and_creates_nothing()
    {
        using var env = Scene();
        env.Teams.AddChat("19:withpat@thread.v2", "group", "Plus Pat", People.Alex, People.Sam, People.Pat);
        File.WriteAllText(env.Combine("a.pdf"), "pdf");
        File.WriteAllText(env.Combine("a.md"), "the source of a.pdf");   // what the outbound guard reads in its place
        Assert.Equal(0, env.Run("post", "--people", "Alex Example, Sam Sample", env.MessageFile, "--topic", "Plans", "--attach", env.Combine("a.pdf"), "--source", env.Combine("a.md")));
        var lines = Lines(env);
        Assert.Equal("A new group chat would be created with: Alex Example, Sam Sample, named \"Plans\".", lines[0]);
        Assert.Contains("Attached: a.pdf (3 bytes)", lines);
        Assert.Contains("Uploaded to your OneDrive (Microsoft Teams Chat Files) and shared, read-only, with 2 by name: Alex Example, Sam Sample.", lines);
        Assert.Contains("Nothing has been sent. Run again with --yes to send this post.", lines);
        Assert.Empty(env.Teams.CreatedChats);
        Assert.Equal(0, env.Teams.Writes);
        Assert.Empty(env.Records);
    }

    [Fact]
    public void Yes_creates_the_group_chat_after_the_files_are_shared_posts_into_it_once_and_edit_works_from_the_file()
    {
        using var env = Scene();
        File.WriteAllText(env.Combine("a.pdf"), "pdf");
        File.WriteAllText(env.Combine("a.md"), "the source of a.pdf");   // what the outbound guard reads in its place
        Assert.Equal(0, env.Run("post", "--people", "Alex Example, Sam Sample", env.MessageFile, "--topic", "Plans", "--yes"));

        var create = Created(env);
        Assert.Equal("group", (string?)create["chatType"]);
        Assert.Equal("Plans", (string?)create["topic"]);
        var members = create["members"]!.AsArray();
        Assert.Equal([$"https://graph.microsoft.com/v1.0/users('{FakeTeams.MeId}')", "https://graph.microsoft.com/v1.0/users('user-alex')",
            "https://graph.microsoft.com/v1.0/users('user-sam')"], members.Select(m => (string?)m!["user@odata.bind"]).ToList());
        Assert.All(members, m =>
        {
            Assert.Equal("#microsoft.graph.aadUserConversationMember", (string?)m!["@odata.type"]);
            Assert.Equal("owner", (string?)Assert.Single(m["roles"]!.AsArray()));
        });
        Assert.Contains(env.Teams.Scopes, s => s.SequenceEqual(["Chat.ReadWrite"]));

        var chatId = "19:created1@thread.v2";
        Assert.Contains($"Created the group chat with Alex Example, Sam Sample (chat {chatId}).", Lines(env));
        Assert.Equal(chatId, Assert.Single(env.Teams.Messages).Chat);
        Assert.Contains("Read back OK.", env.Out.ToString());
        var record = Assert.Single(env.Records);
        Assert.Equal((Commands.ChatTarget, chatId), (record.Target, record.Chat));

        // the same file again: the chat is found now, and the post refused, pointing to edit
        Assert.Equal(1, env.Run("post", "--people", "Alex Example, Sam Sample", env.MessageFile, "--yes"));
        Assert.Equal($"To the existing group chat with Alex Example, Sam Sample (chat {chatId}):", Lines(env)[0]);
        Assert.Contains("was already sent to this chat", env.Out.ToString());
        Assert.Contains($"To change that message: teams-post edit \"{env.MessageFile}\". To send it again anyway: add --again.", env.Out.ToString());
        Assert.Single(env.Teams.CreatedChats);
        Assert.Single(env.Teams.Messages);

        File.WriteAllText(env.MessageFile, "Notes from today, corrected\n");
        Assert.Equal(0, env.Run("edit", env.MessageFile, "--yes"));
        Assert.Equal("<p>Notes from today, corrected</p>", Assert.Single(env.Teams.Messages).Html);
    }

    [Fact]
    public void One_person_with_no_chat_gets_a_new_one_to_one_with_no_topic()
    {
        using var env = Scene();
        Assert.Equal(0, env.Run("post", "--people", "pat.person@example.com", env.MessageFile));
        Assert.Equal("A new one-to-one would be created with: Pat Person.", Lines(env)[0]);
        Assert.Empty(env.Teams.CreatedChats);

        Assert.Equal(0, env.Run("post", "--people", "pat.person@example.com", env.MessageFile, "--yes"));
        Assert.Equal("A new one-to-one will be created with: Pat Person.", Lines(env)[0]);
        var create = Created(env);
        Assert.Equal("oneOnOne", (string?)create["chatType"]);
        Assert.Null(create["topic"]);
        Assert.Equal(2, create["members"]!.AsArray().Count);
        Assert.Equal($"19:{FakeTeams.MeId}_user-pat@unq.gbl.spaces", Assert.Single(env.Teams.Messages).Chat);
    }

    [Fact]
    public void Files_go_to_a_new_chat_as_to_any_other_shared_with_its_members_before_it_is_created()
    {
        using var env = Scene();
        File.WriteAllText(env.Combine("a.pdf"), "pdf");
        File.WriteAllText(env.Combine("a.md"), "the source of a.pdf");   // what the outbound guard reads in its place
        Assert.Equal(0, env.Run("post", "--people", "Alex Example, Sam Sample", env.MessageFile, "--attach", env.Combine("a.pdf"), "--source", env.Combine("a.md"), "--yes"));
        var writes = env.Teams.Requests.Where(r => r.Method is "PUT" or "POST").Select(r => (r.Method, r.Url)).ToList();
        Assert.Equal([
            ("PUT", "/v1.0/me/drive/root:/Microsoft Teams Chat Files/a.pdf:/content"),
            ("POST", "/v1.0/me/drive/items/item-1/invite"),
            ("POST", "/v1.0/chats"),
            ("POST", "/v1.0/chats/19:created1@thread.v2/messages"),
        ], writes);
        Assert.Equal(["alex.example@example.com", "sam.sample@example.com"],
            env.Teams.Shared.Where(s => s.Item == "item-1").Select(s => s.Who).ToList());
        Assert.Equal(["item-1"], Assert.Single(env.Records).Attachments);
    }

    [Fact]
    public void A_chat_that_cant_be_created_stops_before_anything_is_posted_and_says_what_is_uploaded()
    {
        using var env = Scene();
        File.WriteAllText(env.Combine("a.pdf"), "pdf");
        File.WriteAllText(env.Combine("a.md"), "the source of a.pdf");   // what the outbound guard reads in its place
        env.Teams.RefuseCreateChat = System.Net.HttpStatusCode.Forbidden;
        Assert.Equal(1, env.Run("post", "--people", "Alex Example, Sam Sample", env.MessageFile, "--attach", env.Combine("a.pdf"), "--source", env.Combine("a.md"), "--yes"));
        var output = env.Out.ToString();
        Assert.Contains("Not sent: the group chat couldn't be created: Teams refused POST /chats (403)", output);
        Assert.Contains("Nothing was posted. Already uploaded to your OneDrive (Microsoft Teams Chat Files): a.pdf, shared with the chat's members.", output);
        Assert.Single(env.Teams.CreatedChats);
        Assert.Empty(env.Teams.Messages);
        Assert.Empty(env.Records);
    }

    [Fact]
    public void A_create_whose_answer_never_came_posts_nothing_and_a_second_run_finds_the_chat()
    {
        using var env = Scene();
        env.Teams.LoseCreateChat = true;
        Assert.Equal(1, env.Run("post", "--people", "Alex Example, Sam Sample", env.MessageFile, "--yes"));
        Assert.Contains("No answer from Teams creating the group chat", env.Out.ToString());
        Assert.Contains("It may have been created, so nothing was posted; running it again posts into it if it was.", env.Out.ToString());
        Assert.Empty(env.Teams.Messages);
        Assert.Empty(env.Records);

        Assert.Equal(0, env.Run("post", "--people", "Alex Example, Sam Sample", env.MessageFile, "--yes"));
        Assert.Equal("To the existing group chat with Alex Example, Sam Sample (chat 19:created1@thread.v2):", Lines(env)[0]);
        Assert.Single(env.Teams.CreatedChats);
        Assert.Single(env.Teams.Messages);
    }

    [Theory]
    [InlineData("Alex Exampel", "No one in your organisation's directory is called 'Alex Exampel'. Did you mean: Alex Example (alex.example@example.com)? Nothing was sent.")]
    [InlineData("Nobody Here", "No one in your organisation's directory is called 'Nobody Here'. Nothing was sent.")]
    [InlineData("nobody@example.com", "No one in your organisation's directory has the address 'nobody@example.com'. Nothing was sent.")]
    [InlineData("Alex Example, Chris Twin", "'Chris Twin' matches 2 people: Chris Twin (chris.twin@example.com), Chris Twin (chris.twin@example.com). Give their email address instead. Nothing was sent.")]
    [InlineData("Me Example", "'Me Example' is you: name only the others. Nothing was sent.")]
    public void An_unknown_ambiguous_or_own_name_is_refused_before_anything_is_sent(string people, string said)
    {
        using var env = Scene();
        Assert.Equal(1, env.Run("post", "--people", people, env.MessageFile, "--yes"));
        Assert.Contains(said, env.Err.ToString());
        Assert.Equal(0, env.Teams.Writes);
        Assert.Empty(env.Teams.CreatedChats);
        Assert.Empty(env.Records);
    }

    [Fact]
    public void A_guest_from_outside_the_organisation_needs_external_and_joins_a_new_chat_as_a_guest()
    {
        using var env = Scene();
        Assert.Equal(1, env.Run("post", "--people", "Alex Example, Gus Guest", env.MessageFile, "--yes"));
        Assert.Contains("Not sent: Gus Guest is a guest from outside your organisation. Add --external to post to them anyway.", env.Out.ToString());
        Assert.Equal(0, env.Teams.Writes);

        Assert.Equal(0, env.Run("post", "--people", "Alex Example, Gus Guest", env.MessageFile, "--external", "--yes"));
        var roles = Created(env)["members"]!.AsArray().Select(m => (string?)m!["roles"]![0]).ToList();
        Assert.Equal(["owner", "owner", "guest"], roles);
        Assert.Single(env.Teams.Messages);
    }

    [Theory]
    [InlineData("post --people A --chat 19:x@thread.v2 FILE", "not with --chat")]
    [InlineData("post --people A marketing FILE", "not with a target")]
    [InlineData("post --people A --topic T FILE", "a one-to-one chat has no name")]
    [InlineData("post --topic T marketing FILE", "--topic: goes with --people")]
    [InlineData("post --chat 19:x@thread.v2 --topic T FILE", "--topic: goes with --people")]
    [InlineData("post --people A,,B FILE", "a name or email address between each comma")]
    public void Arguments_that_dont_fit_are_refused(string line, string said)
    {
        using var env = Scene();
        var args = line.Split(' ').Select(a => a == "FILE" ? env.MessageFile : a).ToArray();
        Assert.Equal(2, env.Run(args));
        Assert.Contains(said, env.Err.ToString());
        Assert.Empty(env.Teams.Requests);
    }

    [Fact]
    public void More_than_twenty_people_are_refused()
    {
        using var env = Scene();
        var many = string.Join(", ", Enumerable.Range(1, Commands.MaxPeople + 1).Select(n => $"Person {n}"));
        Assert.Equal(2, env.Run("post", "--people", many, env.MessageFile));
        Assert.Contains("up to 20 people", env.Err.ToString());
    }

    // ---------------------------------------------------------------- lookup_scope (0.10.1)

    private const string ReadAll = "lookup_scope = \"User.Read.All\"\n" + Env.Settings;

    [Fact]
    public void People_are_looked_up_with_User_ReadBasic_All_by_default()
    {
        using var env = Scene();
        env.Teams.AddChat(People.AlexChat, "oneOnOne", null, People.Alex);
        Assert.Equal(0, env.Run("post", "--people", "Alex Example", env.MessageFile));
        Assert.Equal(1, env.Run("post", "--people", "Nobody Known", env.MessageFile));   // a miss asks for suggestions too
        var directory = env.Teams.Scopes.Where(s => s.Any(x => x.StartsWith("User.Read", StringComparison.Ordinal) && x != "User.Read")).ToList();
        Assert.NotEmpty(directory);
        Assert.All(directory, s => Assert.Equal(["User.ReadBasic.All"], s));
    }

    [Fact]
    public void People_are_looked_up_with_the_lookup_scope_set()
    {
        using var env = Scene(ReadAll);
        env.Teams.AddChat(People.AlexChat, "oneOnOne", null, People.Alex);
        Assert.Equal(0, env.Run("post", "--people", "alex.example@example.com", env.MessageFile, "--yes"));
        Assert.Equal(People.AlexChat, Assert.Single(env.Teams.Messages).Chat);
        Assert.Contains(env.Teams.Scopes, s => s.SequenceEqual(["User.Read.All"]));
        Assert.DoesNotContain(env.Teams.Scopes, s => s.Contains("User.ReadBasic.All"));

        // a name that matches no one: the suggestions are looked up the same way
        Assert.Equal(1, env.Run("post", "--people", "Alex Exampel", env.MessageFile));
        Assert.Contains("Did you mean: Alex Example", env.Err.ToString());
        Assert.DoesNotContain(env.Teams.Scopes, s => s.Contains("User.ReadBasic.All"));
    }

    [Fact]
    public void A_lookup_permission_not_consented_is_named_with_the_fix_and_lookup_scope()
    {
        using var env = Scene();
        env.Teams.Unconsented.Add("User.ReadBasic.All");
        Assert.Equal(2, env.Run("post", "--people", "Alex Example", env.MessageFile, "--yes"));
        var said = env.Err.ToString();
        Assert.StartsWith("Looking people up for post --people needs the User.ReadBasic.All permission, and no sign-in holds it: "
                          + "User.ReadBasic.All not consented (it may need an admin) (AADSTS65001): run `teams-post sign-in --people` at a console", said);
        Assert.Contains("ask IT to approve User.ReadBasic.All (delegated, Microsoft Graph)", said);
        Assert.Contains($". Or set lookup_scope in {env.ConfigPath} to a permission your organisation has granted, such as User.Read.All. Nothing was sent.", said);
        Assert.DoesNotContain("At a console, run: teams-post sign-in", said);
        Assert.Equal(0, env.Teams.Writes);
        Assert.Empty(env.Records);
    }

    [Fact]
    public void The_consent_message_names_the_permission_actually_asked_for()
    {
        using var env = Scene(ReadAll);
        env.Teams.Unconsented.Add("User.Read.All");
        Assert.Equal(2, env.Run("post", "--people", "Alex Example", env.MessageFile));
        var said = env.Err.ToString();
        Assert.StartsWith("Looking people up for post --people needs the User.Read.All permission, and no sign-in holds it: User.Read.All not consented", said);
        Assert.DoesNotContain("User.ReadBasic.All", said);
        Assert.Contains($". Or set lookup_scope in {env.ConfigPath} to a permission your organisation has granted. Nothing was sent.", said);
        Assert.Equal(0, env.Teams.Writes);
    }

    [Fact]
    public void Sign_in_people_asks_for_the_lookup_scope_set()
    {
        using var env = Scene(ReadAll);
        Assert.Equal(0, env.Run("sign-in", "--people"));
        Assert.Equal(["sign-in --people (User.Read.All)"], env.SignIns);
        Assert.Equal("Signed in, with User.Read.All.\n  Files.ReadWrite (post --attach): granted\n", env.Out.ToString().ReplaceLineEndings("\n"));

        Assert.Equal(0, env.Run("sign-in", "--files", "--people"));
        Assert.Equal(["sign-in --people (User.Read.All)", "sign-in --files", "sign-in --people (User.Read.All)"], env.SignIns);
        Assert.Equal("Signed in, with Files.ReadWrite and User.Read.All.\n", env.Out.ToString().ReplaceLineEndings("\n"));

        Assert.Equal(0, env.Run("sign-in"));
        Assert.Equal("Signed in.\n  Files.ReadWrite (post --attach): granted\n  User.Read.All (post --people, from): granted\n", env.Out.ToString().ReplaceLineEndings("\n"));
    }
}
