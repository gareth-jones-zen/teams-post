using System.Text;
using System.Text.Json.Nodes;
using WinBackground;

namespace TeamsPost.Tests;

/// <summary>The write door (0.12.0): right-hand's pause and the outbound guard before every post, reply and edit,
/// against the fake Teams. Fictional terms only: "Bluebell" is the need-to-know term, "code name A" its alias.</summary>
public class GateTests
{
    private const string Chat = "19:project_room0000000000000000000@thread.v2";
    private const string Term = "Bluebell";
    private const string Alias = "code name A";
    private const string OwnerTier = "[[term]]\nalias = \"code name A\"\nterm = \"Bluebell\"\nheard = [\"blue bell\"]\nwhy = \"a test term\"\n";

    private static readonly DateTimeOffset Now = new(2026, 11, 17, 10, 30, 0, TimeSpan.Zero);

    private const string GateSettings =
        "login_hint = \"me@example.com\"\nstate_file = \"posts.json\"\nlog_file = \"teams-post.log\"\n"
        + "pause_file = \"pause.json\"\njournal_file = \"journal.jsonl\"\norg_domains = [\"example.com\"]\n\n"
        + "[review]\nfile = \"review.json\"\n\n"
        + "[target.marketing]\nchat = \"" + Env.Marketing + "\"\n";

    /// <summary>A chat with Alex and Sam (both at example.com, so internal), the owner's tier with the fixture term,
    /// and a message file.</summary>
    private static Env Scene(string message = "Plans for the launch on Friday.\n", string settings = GateSettings, bool ownerTier = true)
    {
        var env = new Env(settings);
        env.Teams.AddChat(Chat, "group", "Project room", People.Alex, People.Sam);
        if (ownerTier)
            File.WriteAllText(env.Combine("outbound-guard.toml"), OwnerTier, new UTF8Encoding(false));
        File.WriteAllText(env.MessageFile, message, new UTF8Encoding(false));
        return env;
    }

    private static void Pause(Env env, bool hard = false, string[]? tools = null, string? text = null)
    {
        if (text is not null)
            File.WriteAllText(env.Combine("pause.json"), text);
        else
            PauseFile.Pause(env.Combine("pause.json"), tools, Now.AddHours(-1), until: Now.AddDays(3), reason: "a quiet week", hard: hard);
    }

    private static int Posts(Env env) => env.Teams.Requests.Count(r => r.Method == "POST");

    private static string Read(Env env, string name) => File.Exists(env.Combine(name)) ? File.ReadAllText(env.Combine(name)) : "";

    private static JsonArray Items(Env env) =>
        File.Exists(env.Combine("review.json")) ? JsonNode.Parse(Read(env, "review.json"))!["items"]!.AsArray() : [];

    /// <summary>The fixture term (and its heard form) is nowhere the tool writes or prints: the console, the log, the
    /// review queue, the journal.</summary>
    private static void NoTermAnywhere(Env env)
    {
        foreach (var text in new[] { env.Out.ToString(), env.Err.ToString(), Read(env, "teams-post.log"), Read(env, "review.json"), Read(env, "journal.jsonl") })
        {
            Assert.DoesNotContain(Term, text, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("blue bell", text, StringComparison.OrdinalIgnoreCase);
        }
    }

    // ---------------------------------------------------------------- the pause

    [Fact]
    public void Paused_an_unattended_post_is_held_with_exit_2_nothing_sent_and_one_pause_held_item_counted()
    {
        using var env = Scene();
        Pause(env);
        Assert.Equal(2, env.Run("post", "--chat", Chat, env.MessageFile, "--by", "auto", "--yes"));
        Assert.Equal(0, env.Teams.Writes);
        Assert.Empty(env.Records);
        Assert.Contains("held, nothing sent", env.Err.ToString());

        // a second held post is the same item, its count kept current
        Assert.Equal(2, env.Run("reply", Chat, env.MessageFile, "--by", "auto", "--yes"));
        var item = Assert.Single(Items(env));
        Assert.Equal(("pause", "held", "teams-post"), ((string?)item!["source"], (string?)item["type"], (string?)item["tool"]));
        Assert.Equal(1, (int?)item["counts"]!["post"]);
        Assert.Equal(1, (int?)item["counts"]!["reply"]);
        Assert.Equal("teams-post: 1 post and 1 reply held while paused", (string?)item["title"]);
        Assert.Equal(0, env.Teams.Writes);
    }

    [Fact]
    public void Soft_paused_a_post_by_hand_goes_and_says_so()
    {
        using var env = Scene();
        Pause(env);
        Assert.Equal(0, env.Run("post", "--chat", Chat, env.MessageFile, "--yes"));
        Assert.Equal(1, Posts(env));
        Assert.Contains("this goes because you ran it by hand", env.Out.ToString());
        Assert.Empty(Items(env));

        // and the preview says it would go
        var another = env.Combine("another.md");
        File.WriteAllText(another, "Another note.\n");
        Assert.Equal(0, env.Run("post", "--chat", Chat, another));
        Assert.Contains("with --yes by hand, this goes", env.Out.ToString());
    }

    [Fact]
    public void Hard_paused_a_post_by_hand_is_refused_with_exit_2_and_nothing_sent()
    {
        using var env = Scene();
        Pause(env, hard: true);
        Assert.Equal(2, env.Run("post", "--chat", Chat, env.MessageFile, "--yes"));
        Assert.Equal(0, env.Teams.Writes);
        Assert.Contains("`right-hand resume` first", env.Err.ToString());
        Assert.Empty(Items(env));   // a by-hand hold raises nothing: the person is there

        // the target post and the edit are held the same way
        Assert.Equal(2, env.Run("post", "marketing", env.MessageFile, "--yes"));
        Assert.Equal(0, env.Teams.Writes);
    }

    [Fact]
    public void Another_tools_pause_doesnt_hold_it_and_its_own_does()
    {
        using var env = Scene();
        Pause(env, tools: ["mail-triage"]);
        Assert.Equal(0, env.Run("post", "--chat", Chat, env.MessageFile, "--by", "auto", "--yes"));
        Assert.Equal(1, Posts(env));

        PauseFile.Resume(env.Combine("pause.json"), null, Now);
        Pause(env, tools: ["teams-post"]);
        var second = env.Combine("second.md");
        File.WriteAllText(second, "A second note.\n");
        Assert.Equal(2, env.Run("post", "--chat", Chat, second, "--by", "auto", "--yes"));
        Assert.Equal(1, Posts(env));
    }

    [Fact]
    public void A_pause_file_that_wont_read_holds_every_send_by_hand_too()
    {
        using var env = Scene();
        Pause(env, text: "{ not json");
        Assert.Equal(2, env.Run("post", "--chat", Chat, env.MessageFile, "--yes"));
        Assert.Equal(0, env.Teams.Writes);
        Assert.Contains("The pause file", env.Err.ToString());
    }

    // ---------------------------------------------------------------- the outbound guard

    [Fact]
    public void A_need_to_know_term_holds_the_post_with_exit_2_zero_writes_and_is_never_printed_logged_or_queued()
    {
        using var env = Scene($"The {Term} launch moves to Friday.\n");
        Assert.Equal(2, env.Run("post", "--chat", Chat, env.MessageFile, "--yes"));
        Assert.Equal(0, env.Teams.Writes);
        Assert.Empty(env.Records);
        var err = env.Err.ToString();
        Assert.Contains("outbound guard (internal): held, nothing sent", err);
        Assert.Contains($"need-to-know {Alias}", err);
        Assert.Contains($"--allow-term \"{Alias}\"", err);
        Assert.Contains("█████", err);
        Assert.Empty(Items(env));   // by hand: exit 2 tells the person
        NoTermAnywhere(env);
    }

    [Fact]
    public void A_heard_form_holds_it_too()
    {
        using var env = Scene("The blue bell launch moves to Friday.\n");
        Assert.Equal(2, env.Run("post", "--chat", Chat, env.MessageFile, "--yes"));
        Assert.Equal(0, env.Teams.Writes);
        NoTermAnywhere(env);
    }

    [Fact]
    public void Unattended_a_held_post_is_raised_as_outbound_held_by_alias_only()
    {
        using var env = Scene($"The {Term} launch moves to Friday.\n");
        Assert.Equal(2, env.Run("post", "--chat", Chat, env.MessageFile, "--by", "auto", "--yes"));
        Assert.Equal(0, env.Teams.Writes);
        var item = Assert.Single(Items(env));
        Assert.Equal(("outbound", "held"), ((string?)item!["source"], (string?)item["type"]));
        Assert.Contains($"need-to-know {Alias}", (string?)item["title"]);
        Assert.Contains("unattended: nothing sent", env.Err.ToString());
        NoTermAnywhere(env);
    }

    [Fact]
    public void The_preview_shows_what_would_be_held_masked_and_exits_2_writing_nothing()
    {
        using var env = Scene($"The {Term} launch moves to Friday.\n");
        Assert.Equal(2, env.Run("post", "--chat", Chat, env.MessageFile));
        var output = env.Out.ToString();
        Assert.Contains($"The [{Alias}] launch moves to Friday.", output);   // the message itself, redacted
        Assert.Contains("with --yes this post would be held", output);
        Assert.Equal(0, env.Teams.Writes);
        Assert.Empty(Items(env));
        NoTermAnywhere(env);
    }

    [Fact]
    public void An_override_by_hand_sends_once_and_journals_it_by_alias()
    {
        using var env = Scene($"The {Term} launch moves to Friday.\n");
        Assert.Equal(0, env.Run("post", "--chat", Chat, env.MessageFile, "--allow-term", Alias, "--yes"));
        Assert.Equal(1, Posts(env));
        Assert.Contains(Term, env.Teams.Messages.Single().Html);   // what was sent is the message as written
        Assert.Contains($"overridden by hand: need-to-know {Alias}", env.Out.ToString());
        var line = JsonNode.Parse(Read(env, "journal.jsonl").Trim())!;
        Assert.Equal(("teams-post", "override", "hand"), ((string?)line["tool"], (string?)line["what"], (string?)line["by"]));
        Assert.Equal($"need-to-know {Alias}", (string?)line["rule"]);
        Assert.Equal("private", (string?)line["sensitivity"]);
        NoTermAnywhere(env);
    }

    [Fact]
    public void An_override_counts_only_with_yes_and_never_with_by_auto()
    {
        using var env = Scene($"The {Term} launch moves to Friday.\n");
        Assert.Equal(2, env.Run("post", "--chat", Chat, env.MessageFile, "--allow-term", Alias));
        Assert.Contains("goes with --yes", env.Err.ToString());
        Assert.Equal(2, env.Run("post", "--chat", Chat, env.MessageFile, "--allow-term", Alias, "--by", "auto", "--yes"));
        Assert.Contains("only ever by hand", env.Err.ToString());
        Assert.Equal(2, env.Run("post", "--chat", Chat, env.MessageFile, "--by", "robot", "--yes"));
        Assert.Contains("argument --by", env.Err.ToString());
        Assert.Equal(0, env.Teams.Writes);
        Assert.Empty(env.Teams.Requests);   // refused before anything was read
    }

    [Fact]
    public void A_file_name_with_the_term_in_it_is_logged_as_its_alias()
    {
        using var env = Scene();
        var file = env.Combine($"{Term.ToLowerInvariant()}-update.md");
        File.WriteAllText(file, "Plans for Friday.\n");
        Assert.Equal(0, env.Run("post", "--chat", Chat, file, "--yes"));
        Assert.Equal(1, Posts(env));
        Assert.Contains($"[{Alias}]-update.md", Read(env, "teams-post.log"));
        NoTermAnywhere(env);
    }

    [Fact]
    public void The_chats_members_decide_internal_or_external()
    {
        // a mobile number goes to colleagues (every member at an org domain), and is held for anyone outside
        const string message = "Call me on 07700 900123 if it slips.\n";
        using var env = Scene(message);
        Assert.Equal(0, env.Run("post", "--chat", Chat, env.MessageFile, "--yes"));
        Assert.Equal(1, Posts(env));

        // the same members, with the organisation's domain elsewhere: they're outside it
        using var external = Scene(message, GateSettings.Replace("org_domains = [\"example.com\"]", "org_domains = [\"example.org\"]"));
        Assert.Equal(2, external.Run("post", "--chat", Chat, external.MessageFile, "--yes"));
        Assert.Contains("outbound guard (external)", external.Err.ToString());
        Assert.Contains("a phone number", external.Err.ToString());
        Assert.Equal(0, external.Teams.Writes);
    }

    [Fact]
    public void A_target_whose_members_cant_be_read_counts_as_external()
    {
        using var env = Scene("Call me on 07700 900123 if it slips.\n");   // the target's chat isn't in the fake: 404
        Assert.Equal(2, env.Run("post", "marketing", env.MessageFile, "--yes"));
        Assert.Contains("outbound guard (external)", env.Err.ToString());
        Assert.Equal(0, env.Teams.Writes);
        Assert.Equal(0, env.Run("post", "marketing", env.MessageFile, "--allow", "personal-data-1", "--yes"));
        Assert.Equal(1, Posts(env));
    }

    [Fact]
    public void A_reply_with_the_term_is_held_and_sends_nothing()
    {
        using var env = Scene($"Yes, {Term} is on track.\n");
        Assert.Equal(2, env.Run("reply", Chat, env.MessageFile, "--yes"));
        Assert.Equal(0, env.Teams.Writes);
        NoTermAnywhere(env);
    }

    [Fact]
    public void An_edit_that_adds_the_term_is_held_and_patches_nothing()
    {
        using var env = Scene();
        Assert.Equal(0, env.Run("post", "--chat", Chat, env.MessageFile, "--yes"));
        File.WriteAllText(env.MessageFile, $"Plans for the {Term} launch on Friday.\n");
        Assert.Equal(2, env.Run("edit", env.MessageFile, "--yes"));
        Assert.DoesNotContain(env.Teams.Requests, r => r.Method == "PATCH");
        Assert.Contains($"[{Alias}]", env.Out.ToString());   // the diff, redacted
        NoTermAnywhere(env);

        // soft paused, an unattended edit is held too
        File.WriteAllText(env.MessageFile, "Plans for the launch on Saturday.\n");
        Pause(env);
        Assert.Equal(2, env.Run("edit", env.MessageFile, "--by", "auto", "--yes"));
        Assert.DoesNotContain(env.Teams.Requests, r => r.Method == "PATCH");
        Assert.Equal(0, env.Run("edit", env.MessageFile, "--yes"));
        Assert.Single(env.Teams.Requests, r => r.Method == "PATCH");
    }

    [Fact]
    public void An_attachment_is_checked_before_anything_is_uploaded()
    {
        using var env = Scene();
        File.WriteAllText(env.Combine("notes.md"), $"Notes on {Term}.\n");
        Assert.Equal(2, env.Run("post", "--chat", Chat, env.MessageFile, "--attach", env.Combine("notes.md"), "--yes"));
        Assert.Equal(0, env.Teams.Writes);
        Assert.Empty(env.Teams.Files);
        Assert.Contains($"need-to-know {Alias}: notes.md line 1", env.Err.ToString());
        NoTermAnywhere(env);
    }

    [Fact]
    public void A_pdf_is_read_through_its_source_and_held_without_one()
    {
        using var env = Scene();
        File.WriteAllText(env.Combine("pack.pdf"), "%PDF-1.7 (fake)");
        File.WriteAllText(env.Combine("pack.md"), $"The {Term} pack.\n");
        Assert.Equal(2, env.Run("post", "--chat", Chat, env.MessageFile, "--attach", env.Combine("pack.pdf"), "--yes"));
        Assert.Contains("unread:pack.pdf", env.Err.ToString());
        Assert.Equal(2, env.Run("post", "--chat", Chat, env.MessageFile, "--attach", env.Combine("pack.pdf"), "--source", env.Combine("pack.md"), "--yes"));
        Assert.Contains($"need-to-know {Alias}: pack.pdf", env.Err.ToString());
        Assert.Equal(0, env.Teams.Writes);

        File.WriteAllText(env.Combine("pack.md"), "The launch pack.\n");
        Assert.Equal(0, env.Run("post", "--chat", Chat, env.MessageFile, "--attach", env.Combine("pack.pdf"), "--source", env.Combine("pack.md"), "--yes"));
        Assert.Single(env.Teams.Messages);

        Assert.Equal(1, env.Run("post", "--chat", Chat, env.MessageFile, "--attach", env.Combine("pack.pdf"), "--source", env.Combine("gone.md"), "--again", "--yes"));
        Assert.Contains("No file at", env.Err.ToString());
        Assert.Equal(2, env.Run("post", "--chat", Chat, env.MessageFile, "--source", env.Combine("pack.md")));
        Assert.Contains("goes after the --attach", env.Err.ToString());
    }

    [Fact]
    public void A_post_to_people_is_checked_before_the_chat_is_created()
    {
        using var env = Scene($"Kick-off for {Term}.\n");
        env.Teams.Person(People.Alex);
        env.Teams.Person(People.Pat);
        Assert.Equal(2, env.Run("post", "--people", "Alex Example, Pat Person", env.MessageFile, "--yes"));
        Assert.Empty(env.Teams.CreatedChats);
        Assert.Equal(0, env.Teams.Writes);
        NoTermAnywhere(env);
    }

    [Fact]
    public void Frontmatter_marking_the_file_personnel_holds_it_though_the_frontmatter_isnt_sent()
    {
        using var env = Scene("---\ndata-sensitivity: personnel\n---\nThe rota for next week.\n");
        Assert.Equal(2, env.Run("post", "--chat", Chat, env.MessageFile, "--yes"));
        Assert.Contains("personnel-1", env.Err.ToString());
        Assert.Equal(0, env.Teams.Writes);
    }

    [Fact]
    public void A_file_from_the_owners_personnel_folders_is_held()
    {
        using var env = Scene();
        var folder = env.Combine("team", "alex");
        Directory.CreateDirectory(folder);
        var file = Path.Combine(folder, "note.md");
        File.WriteAllText(file, "Thanks for today.\n");
        var settings = env.Combine("config.toml");
        File.WriteAllText(settings, "owner_folder = \".\"\n" + File.ReadAllText(settings));
        Assert.Equal(2, env.Run("post", "--chat", Chat, file, "--yes"));
        Assert.Contains("a file from the owner's team/ folder", env.Err.ToString());
        Assert.Equal(0, env.Teams.Writes);
    }

    [Fact]
    public void Without_the_kit_tier_every_send_is_held_and_config_writes_it()
    {
        using var env = Scene();
        File.Delete(env.Combine("outbound-guard-kit.toml"));
        Assert.Equal(2, env.Run("post", "--chat", Chat, env.MessageFile, "--yes"));
        Assert.Contains("kit's tier", env.Err.ToString());
        Assert.Equal(0, env.Teams.Writes);

        Assert.Equal(0, env.Run("config"));
        Assert.Contains("Wrote the outbound guard's kit tier", env.Out.ToString());
        Assert.Equal(BackgroundTools.Outbound.OutboundGuard.KitTierText, File.ReadAllText(env.Combine("outbound-guard-kit.toml")));
        Assert.Equal(0, env.Run("post", "--chat", Chat, env.MessageFile, "--yes"));
        Assert.Equal(1, Posts(env));
    }

    [Fact]
    public void An_owner_tier_that_wont_read_holds_every_send_and_unattended_raises_it_once()
    {
        using var env = Scene();
        File.WriteAllText(env.Combine("outbound-guard.toml"), "[[term]]\nalias = \"code name A\"\n");   // no term
        Assert.Equal(2, env.Run("post", "--chat", Chat, env.MessageFile, "--by", "auto", "--yes"));
        Assert.Equal(0, env.Teams.Writes);
        Assert.Contains("can't read its settings", (string?)Assert.Single(Items(env))!["title"]);
    }

    [Fact]
    public void Reads_open_no_door()
    {
        using var env = Scene();
        File.Delete(env.Combine("outbound-guard-kit.toml"));
        Pause(env, hard: true);
        Assert.Equal(0, env.Run("show", Chat));
        Assert.Equal(0, env.Run("unanswered"));
        Assert.Equal(0, env.Run("quiet"));
    }

    [Fact]
    public void Capabilities_names_pause_and_the_outbound_guard()
    {
        using var env = new Env();
        Assert.Equal(0, env.Run("capabilities"));
        Assert.Equal(["pause", "outbound-guard"], env.Out.ToString().Split('\n', StringSplitOptions.RemoveEmptyEntries).Select(l => l.TrimEnd('\r')).ToList());
    }
}
