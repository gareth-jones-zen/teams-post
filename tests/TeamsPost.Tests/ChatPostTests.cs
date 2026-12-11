using System.Text.Json.Nodes;

namespace TeamsPost.Tests;

/// <summary>post --chat: a file posted into any chat by its id, and --attach: a file uploaded to the sender's OneDrive,
/// shared with the chat's members by name, and attached. Everything against the fake Teams and OneDrive.</summary>
public class ChatPostTests
{
    private const string Chat = "19:meeting_review0000000000000000000@thread.v2";

    private static Env Scene()
    {
        var env = new Env();
        env.Teams.AddChat(Chat, "meeting", "Design review", People.Alex, People.Sam);
        File.WriteAllText(env.MessageFile, "Transcript of Design review, 17 Nov 2026: speech-to-text, so names and terms may be wrong\n");
        File.WriteAllText(env.Combine("transcript.md"), "**Alex Example** 0:01\nShall we start?\n");
        return env;
    }

    private static JsonNode Posted(Env env) => JsonNode.Parse(env.Teams.Requests.Last(r => r.Method == "POST" && r.Url.Contains("/messages")).Body!)!;

    [Fact]
    public void A_preview_sends_nothing()
    {
        using var env = Scene();
        Assert.Equal(0, env.Run("post", "--chat", Chat, env.MessageFile));
        Assert.Equal(0, env.Teams.Writes);
        Assert.Empty(env.Records);
        Assert.Contains($"To Design review (meeting chat, chat {Chat}):", env.Out.ToString());
        Assert.Contains("Nothing has been sent", env.Out.ToString());
    }

    [Fact]
    public void Yes_posts_without_quoting_once_and_reads_back()
    {
        using var env = Scene();
        Assert.Equal(0, env.Run("post", "--chat", Chat, env.MessageFile, "--yes"));
        var body = Posted(env);
        Assert.Equal("<p>Transcript of Design review, 17 Nov 2026: speech-to-text, so names and terms may be wrong</p>", (string?)body["body"]!["content"]);
        Assert.Null(body["attachments"]);
        Assert.Contains("Read back OK.", env.Out.ToString());
        var record = Assert.Single(env.Records);
        Assert.Equal((Commands.ChatTarget, Chat, "posted"), (record.Target, record.Chat, record.Status));
        Assert.Empty(record.Attachments);

        // never twice: the same file to the same chat is refused, whether by post or reply, unless --again
        Assert.Equal(1, env.Run("post", "--chat", Chat, env.MessageFile, "--yes"));
        Assert.Contains("was already sent to this chat", env.Out.ToString());
        Assert.Equal(1, env.Run("reply", Chat, env.MessageFile, "--yes"));
        Assert.Single(env.Teams.Messages);
        Assert.Equal(0, env.Run("post", "--chat", Chat, env.MessageFile, "--yes", "--again"));
        Assert.Equal(2, env.Teams.Messages.Count);
    }

    [Fact]
    public void A_post_by_chat_id_can_be_edited_from_its_file()
    {
        using var env = Scene();
        Assert.Equal(0, env.Run("post", "--chat", Chat, env.MessageFile, "--yes"));
        File.WriteAllText(env.MessageFile, "Corrected line\n");
        Assert.Equal(0, env.Run("edit", env.MessageFile, "--yes"));
        Assert.Equal("<p>Corrected line</p>", Assert.Single(env.Teams.Messages).Html);
    }

    [Fact]
    public void Attach_previews_who_it_would_be_shared_with_and_uploads_nothing()
    {
        using var env = Scene();
        Assert.Equal(0, env.Run("post", "--chat", Chat, env.MessageFile, "--attach", env.Combine("transcript.md"), "--name", "Design review 2026-11-17 transcript.md"));
        Assert.Equal(0, env.Teams.Writes);
        Assert.Empty(env.Teams.Files);
        Assert.DoesNotContain(env.Teams.Scopes, s => s.Contains("Files.ReadWrite"));
        Assert.Contains("Attached: Design review 2026-11-17 transcript.md (", env.Out.ToString());
        Assert.Contains("read-only, with 2 by name: Alex Example, Sam Sample.", env.Out.ToString());
    }

    [Fact]
    public void Attach_uploads_shares_with_the_members_by_name_and_posts_a_reference()
    {
        using var env = Scene();
        var name = "Design review 2026-11-17 transcript.md";
        Assert.Equal(0, env.Run("post", "--chat", Chat, env.MessageFile, "--attach", env.Combine("transcript.md"), "--name", name, "--yes"));

        // the order: upload, read the item, share, then post
        var writes = env.Teams.Requests.Where(r => r.Method is "PUT" or "POST").Select(r => (r.Method, r.Url)).ToList();
        Assert.Equal([
            ("PUT", $"/v1.0/me/drive/root:/Microsoft Teams Chat Files/{name}:/content"),
            ("POST", "/v1.0/me/drive/items/item-1/invite"),
            ("POST", $"/v1.0/chats/{Chat}/messages"),
        ], writes);
        Assert.Equal("**Alex Example** 0:01\nShall we start?\n", System.Text.Encoding.UTF8.GetString(env.Teams.Files["item-1"].Content));

        // shared with each member but the sender, by name, read-only, sign-in required, no email, no link
        var (item, invite) = Assert.Single(env.Teams.Invites);
        Assert.Equal("item-1", item);
        Assert.Equal(["alex.example@example.com", "sam.sample@example.com"],
            invite["recipients"]!.AsArray().Select(r => (string?)r!["email"]).ToList());
        Assert.Equal((true, false, "read"), ((bool)invite["requireSignIn"]!, (bool)invite["sendInvitation"]!, (string?)invite["roles"]![0]));
        Assert.Null(invite["type"]);
        Assert.Null(invite["scope"]);
        Assert.DoesNotContain(env.Teams.Requests, r => r.Url.Contains("createLink", StringComparison.OrdinalIgnoreCase));

        // the message: the attachment tag at the end of the body, and a reference attachment from the item
        var body = Posted(env);
        var guid = FakeTeams.GuidOf("item-1").ToLowerInvariant();
        Assert.EndsWith($"</p><attachment id=\"{guid}\"></attachment>", (string?)body["body"]!["content"]);
        var attachment = Assert.Single(body["attachments"]!.AsArray())!;
        Assert.Equal(guid, (string?)attachment["id"]);
        Assert.Equal("reference", (string?)attachment["contentType"]);
        Assert.Equal($"https://example-my.sharepoint.com/personal/me_example_com/Documents/Microsoft Teams Chat Files/{name}", (string?)attachment["contentUrl"]);
        Assert.Equal(name, (string?)attachment["name"]);

        Assert.Contains("Read back OK.", env.Out.ToString());
        var record = Assert.Single(env.Records);
        Assert.Equal(["item-1"], record.Attachments);
        Assert.Equal([name], record.AttachmentNames);
        Assert.Contains(env.Teams.Scopes, s => s.SequenceEqual(["Files.ReadWrite"]));
    }

    [Fact]
    public void Without_Files_ReadWrite_nothing_is_uploaded_or_sent_and_the_exit_code_says_so()
    {
        using var env = Scene();
        env.Teams.RefuseFiles = true;
        Assert.Equal(3, env.Run("post", "--chat", Chat, env.MessageFile, "--attach", env.Combine("transcript.md"), "--yes"));
        Assert.Equal(0, env.Teams.Writes);
        Assert.Empty(env.Records);
        Assert.Contains("Files.ReadWrite", env.Err.ToString());
        Assert.Contains("teams-post sign-in --files", env.Err.ToString());
        Assert.Contains("no sign-in holds it: Files.ReadWrite not consented (it may need an admin) (AADSTS65001): run `teams-post sign-in --files` at a console", env.Err.ToString());
    }

    [Fact]
    public void Someone_outside_the_organisation_needs_external()
    {
        using var env = Scene();
        env.Teams.Outsiders.Add("user-sam");
        Assert.Equal(1, env.Run("post", "--chat", Chat, env.MessageFile, "--attach", env.Combine("transcript.md")));
        Assert.Contains("Sam Sample is outside your organisation", env.Out.ToString());
        Assert.Equal(1, env.Run("post", "--chat", Chat, env.MessageFile, "--attach", env.Combine("transcript.md"), "--yes"));
        Assert.Equal(0, env.Teams.Writes);

        Assert.Equal(0, env.Run("post", "--chat", Chat, env.MessageFile, "--attach", env.Combine("transcript.md"), "--external", "--yes"));
        Assert.Equal(2, Assert.Single(env.Teams.Invites).Body["recipients"]!.AsArray().Count);
    }

    [Fact]
    public void A_share_that_fails_for_anyone_posts_nothing()
    {
        using var env = Scene();
        env.Teams.ShareFails.Add("sam.sample@example.com");
        Assert.Equal(1, env.Run("post", "--chat", Chat, env.MessageFile, "--attach", env.Combine("transcript.md"), "--yes"));
        Assert.Contains("couldn't be shared with Sam Sample", env.Out.ToString());
        Assert.Empty(env.Teams.Messages);
        Assert.Empty(env.Records);
    }

    [Fact]
    public void A_read_back_without_the_attachment_is_different()
    {
        using var env = Scene();
        env.Teams.DropAttachments = true;
        Assert.Equal(1, env.Run("post", "--chat", Chat, env.MessageFile, "--attach", env.Combine("transcript.md"), "--yes"));
        Assert.Contains("the attached file transcript.md isn't there", env.Out.ToString());
    }

    [Fact]
    public void A_post_with_a_file_is_not_edited()
    {
        using var env = Scene();
        Assert.Equal(0, env.Run("post", "--chat", Chat, env.MessageFile, "--attach", env.Combine("transcript.md"), "--yes"));
        Assert.Equal(1, env.Run("edit", env.MessageFile, "--yes"));
        Assert.Contains("with a file attached", env.Out.ToString());
    }

    [Fact]
    public void Sign_in_files_asks_for_Files_ReadWrite()
    {
        using var env = Scene();
        Assert.Equal(0, env.Run("sign-in", "--files"));
        Assert.Equal(0, env.Run("sign-in"));
        Assert.Equal(["sign-in --files", "sign-in"], env.SignIns);
    }

    [Fact]
    public void Attach_options_need_chat_and_attach()
    {
        using var env = Scene();
        Assert.Equal(2, env.Run("post", "marketing", env.MessageFile, "--attach", "x.md"));
        Assert.Equal(2, env.Run("post", "--chat", Chat, env.MessageFile, "--external"));
        Assert.Equal(2, env.Run("post", "--chat", Chat, env.MessageFile, "--attach", env.Combine("transcript.md"), "--name", "a/b.md"));
        Assert.Equal(1, env.Run("post", "--chat", Chat, env.MessageFile, "--attach", env.Combine("missing.md")));
    }

    // ---------------------------------------------------------------- several files in one post

    /// <summary>Writes these files beside the message (content: the name) and returns their paths.</summary>
    private static string[] Files(Env env, params string[] names)
    {
        foreach (var name in names)
        {
            File.WriteAllText(env.Combine(name), $"content of {name}\n");
            if (name.EndsWith(".pdf", StringComparison.Ordinal))
                File.WriteAllText(env.Combine(name + ".md"), $"the markdown {name} was made from\n");   // what the outbound guard reads
        }
        return names.Select(n => env.Combine(n)).ToArray();
    }

    /// <summary>Each file as --attach, and a PDF's source (--source) after it, as a caller that made the PDF gives it.</summary>
    private static string[] AttachArgs(params string[] files) =>
        files.SelectMany(f => f.EndsWith(".pdf", StringComparison.Ordinal) ? new[] { "--attach", f, "--source", f + ".md" } : ["--attach", f]).ToArray();

    /// <summary>A file the outbound guard can't read (a zip, a .bin) is held unless it's allowed, by hand, on this send.</summary>
    private static string[] AllowUnread(params string[] names) => names.SelectMany(n => new[] { "--allow", "unread:" + n }).ToArray();

    [Fact]
    public void Each_name_pairs_with_the_attach_before_it_and_a_file_without_one_keeps_its_own()
    {
        using var env = Scene();
        var (a, b, c) = (env.Combine("a.pdf"), env.Combine("b.md"), env.Combine("c.txt"));
        Files(env, "a.pdf", "b.md", "c.txt");
        Assert.Equal(0, env.Run("post", "--chat", Chat, env.MessageFile,
            "--attach", a, "--name", "Review.pdf", "--source", a + ".md", "--attach", b, "--attach", c, "--name=Notes.txt"));
        var lines = env.Out.ToString().Split('\n').Select(l => l.TrimEnd('\r')).ToList();
        Assert.Equal(["Attached: Review.pdf (17 bytes)", "Attached: b.md (16 bytes)", "Attached: Notes.txt (17 bytes)"],
            lines.Where(l => l.StartsWith("Attached:", StringComparison.Ordinal)).ToList());
        Assert.Contains("All 3 uploaded to your OneDrive (Microsoft Teams Chat Files) and shared, read-only, with 2 by name: Alex Example, Sam Sample.", lines);
        Assert.Equal(0, env.Teams.Writes);
    }

    [Theory]
    [InlineData("--name First.pdf --attach a.pdf")]                                 // a --name before any --attach
    [InlineData("--attach a.pdf --name A.pdf --name B.pdf")]                        // two names for one file
    [InlineData("--attach a.pdf --name Same.md --attach b.md --name same.md")]      // two files, one name
    [InlineData("--attach a.pdf --attach a.pdf")]                                   // the same file twice, same name
    [InlineData("--attach a.pdf --attach b.md --name bad|name.md")]                 // a name OneDrive refuses
    public void Names_that_dont_pair_or_clash_are_refused_before_anything_is_sent(string options)
    {
        using var env = Scene();
        Files(env, "a.pdf", "b.md");
        var args = options.Split(' ').Select(o => o is "a.pdf" or "b.md" ? env.Combine(o) : o);
        Assert.Equal(2, env.Run(["post", "--chat", Chat, env.MessageFile, .. args, "--yes"]));
        Assert.Equal(0, env.Teams.Writes);
        Assert.Empty(env.Teams.Files);
    }

    [Fact]
    public void Ten_files_is_the_limit_and_eleven_are_refused_with_nothing_uploaded()
    {
        using var env = Scene();
        var ten = Files(env, [.. Enumerable.Range(1, 10).Select(n => $"f{n}.md")]);
        Assert.Equal(0, env.Run(["post", "--chat", Chat, env.MessageFile, .. AttachArgs(ten)]));
        Assert.Contains("All 10 uploaded", env.Out.ToString());

        var eleven = Files(env, [.. Enumerable.Range(1, 11).Select(n => $"f{n}.md")]);
        Assert.Equal(2, env.Run(["post", "--chat", Chat, env.MessageFile, .. AttachArgs(eleven), "--yes"]));
        Assert.Contains("a post takes up to 10 files", env.Err.ToString());
        Assert.Equal(0, env.Teams.Writes);
        Assert.Empty(env.Teams.Files);
        Assert.Empty(env.Records);

        // and the same limit holds for a caller that doesn't come through the command line
        var request = new AttachRequest([.. eleven.Select(f => new AttachFile(f, null))], false);
        Assert.Throws<UsageException>(() => Commands.ReadAttachments(request));
    }

    [Fact]
    public void Every_file_is_checked_before_the_first_is_uploaded()
    {
        using var env = Scene();
        var (a, b) = (Files(env, "a.pdf")[0], Files(env, "b.md")[0]);

        // the third is missing: the first two aren't uploaded
        Assert.Equal(1, env.Run(["post", "--chat", Chat, env.MessageFile, .. AttachArgs(a, b, env.Combine("missing.md")), "--yes"]));
        Assert.Contains("No file to attach at", env.Err.ToString());
        Assert.Contains("missing.md", env.Err.ToString());

        // the third is over the cap (250 MB; made sparse, so nothing is written): the same
        using (var big = File.Create(env.Combine("big.bin")))
            big.SetLength(Commands.MaxAttachBytes + 1);
        Assert.Equal(1, env.Run(["post", "--chat", Chat, env.MessageFile, .. AttachArgs(a, b, env.Combine("big.bin")), "--yes"]));
        Assert.Contains("big.bin is 250.0 MB: --attach takes files up to 250 MB. Nothing was uploaded or sent.", env.Err.ToString());
        Assert.Empty(env.Teams.Sessions);

        Assert.Equal(0, env.Teams.Writes);
        Assert.Empty(env.Teams.Files);
        Assert.Empty(env.Records);
        Assert.DoesNotContain(env.Teams.Scopes, s => s.Contains("Files.ReadWrite"));
    }

    [Fact]
    public void Several_files_are_each_uploaded_and_shared_then_posted_in_one_message_and_all_read_back()
    {
        using var env = Scene();
        var files = Files(env, "a.pdf", "b.md", "c.txt");
        Assert.Equal(0, env.Run(["post", "--chat", Chat, env.MessageFile, "--attach", files[0], "--name", "Review.pdf", "--source", files[0] + ".md", "--attach", files[1], "--attach", files[2], "--yes"]));

        // each file uploaded then shared, in order, then one message
        var writes = env.Teams.Requests.Where(r => r.Method is "PUT" or "POST").Select(r => (r.Method, r.Url)).ToList();
        Assert.Equal([
            ("PUT", "/v1.0/me/drive/root:/Microsoft Teams Chat Files/Review.pdf:/content"),
            ("POST", "/v1.0/me/drive/items/item-1/invite"),
            ("PUT", "/v1.0/me/drive/root:/Microsoft Teams Chat Files/b.md:/content"),
            ("POST", "/v1.0/me/drive/items/item-2/invite"),
            ("PUT", "/v1.0/me/drive/root:/Microsoft Teams Chat Files/c.txt:/content"),
            ("POST", "/v1.0/me/drive/items/item-3/invite"),
            ("POST", $"/v1.0/chats/{Chat}/messages"),
        ], writes);
        Assert.All(env.Teams.Invites, invite => Assert.Equal(2, invite.Body["recipients"]!.AsArray().Count));

        // one message: a tag per file at the end of the body, and a reference attachment per file, in order
        var body = Posted(env);
        var guids = new[] { "item-1", "item-2", "item-3" }.Select(i => FakeTeams.GuidOf(i).ToLowerInvariant()).ToList();
        Assert.EndsWith("</p>" + string.Concat(guids.Select(g => $"<attachment id=\"{g}\"></attachment>")), (string?)body["body"]!["content"]);
        var attachments = body["attachments"]!.AsArray();
        Assert.Equal<string?>(guids, attachments.Select(a => (string?)a!["id"]).ToList());
        Assert.Equal(["Review.pdf", "b.md", "c.txt"], attachments.Select(a => (string?)a!["name"]).ToList());
        Assert.All(attachments, a => Assert.Equal("reference", (string?)a!["contentType"]));
        Assert.Single(env.Teams.Messages);

        Assert.Contains("Read back OK.", env.Out.ToString());
        var record = Assert.Single(env.Records);
        Assert.Equal(["item-1", "item-2", "item-3"], record.Attachments);
        Assert.Equal(["Review.pdf", "b.md", "c.txt"], record.AttachmentNames);

        // recorded once per chat, and not edited by teams-post
        Assert.Equal(1, env.Run(["post", "--chat", Chat, env.MessageFile, .. AttachArgs(files), "--yes"]));
        Assert.Contains("was already sent to this chat", env.Out.ToString());
        Assert.Equal(1, env.Run("edit", env.MessageFile, "--yes"));
        Assert.Contains("with 3 files attached (Review.pdf, b.md, c.txt)", env.Out.ToString());
        Assert.Single(env.Teams.Messages);
    }

    [Fact]
    public void Without_Files_ReadWrite_none_of_several_files_is_uploaded()
    {
        using var env = Scene();
        env.Teams.RefuseFiles = true;
        Assert.Equal(3, env.Run(["post", "--chat", Chat, env.MessageFile, .. AttachArgs(Files(env, "a.pdf", "b.md")), "--yes"]));
        Assert.Equal(0, env.Teams.Writes);
        Assert.Empty(env.Records);
    }

    [Fact]
    public void An_upload_that_fails_part_way_posts_nothing_and_says_what_is_already_uploaded()
    {
        using var env = Scene();
        env.Teams.UploadRefused.Add("c.txt");
        Assert.Equal(1, env.Run(["post", "--chat", Chat, env.MessageFile, .. AttachArgs(Files(env, "a.pdf", "b.md", "c.txt")), "--yes"]));
        var output = env.Out.ToString();
        Assert.Contains("Not sent: the upload of c.txt failed", output);
        Assert.Contains("Nothing was posted. Already uploaded to your OneDrive (Microsoft Teams Chat Files): a.pdf, b.md, shared with the chat's members.", output);
        Assert.Empty(env.Teams.Messages);
        Assert.Empty(env.Records);
        Assert.Equal(["Microsoft Teams Chat Files/a.pdf", "Microsoft Teams Chat Files/b.md"], env.Teams.Files.Values.Select(f => f.Path).ToList());
    }

    [Fact]
    public void A_share_that_fails_part_way_posts_nothing_and_says_which_file_is_unshared()
    {
        using var env = Scene();
        var files = Files(env, "a.pdf", "b.md");
        // the second file's invite fails for Sam: the first is shared, the second uploaded but not
        var share = 0;
        env.Teams.BeforeInvite = () =>
        {
            if (++share == 2)
                env.Teams.ShareFails.Add("sam.sample@example.com");
        };
        Assert.Equal(1, env.Run(["post", "--chat", Chat, env.MessageFile, .. AttachArgs(files), "--yes"]));
        Assert.Contains("Not sent: b.md couldn't be shared with Sam Sample", env.Out.ToString());
        Assert.Contains("Already uploaded to your OneDrive (Microsoft Teams Chat Files): a.pdf, b.md; shared with the chat's members: a.pdf.", env.Out.ToString());
        Assert.Empty(env.Teams.Messages);
        Assert.Empty(env.Records);
    }

    [Fact]
    public void A_read_back_missing_one_of_several_files_says_which()
    {
        using var env = Scene();
        env.Teams.DropAttachmentNamed = "b.md";
        Assert.Equal(1, env.Run(["post", "--chat", Chat, env.MessageFile, .. AttachArgs(Files(env, "a.pdf", "b.md")), "--yes"]));
        Assert.Contains("Read back DIFFERENT: the attached file b.md isn't there", env.Out.ToString());
        Assert.Single(env.Teams.Messages);   // and it isn't sent again
        Assert.Equal(1, env.Run(["post", "--chat", Chat, env.MessageFile, .. AttachArgs(Files(env, "a.pdf", "b.md")), "--yes"]));
        Assert.Single(env.Teams.Messages);
    }

    [Fact]
    public void A_record_from_0_5_with_one_attachment_reads_as_a_list_and_still_blocks_a_second_post_and_an_edit()
    {
        using var env = Scene();
        var state = env.Combine("posts.json");
        File.WriteAllText(state, new JsonArray(new JsonObject
        {
            ["file"] = env.MessageFile, ["target"] = Commands.ChatTarget, ["chat"] = Chat, ["id"] = "1763371234567",
            ["created"] = "2026-11-17T10:30:01Z", ["sha256"] = "0", ["status"] = "posted", ["posted_at"] = "2026-11-17T10:30:00+00:00",
            ["attachment"] = "item-9", ["attachment_name"] = "transcript.md",
        }).ToJsonString());

        var record = Assert.Single(env.Records);
        Assert.Equal(["item-9"], record.Attachments);
        Assert.Equal(["transcript.md"], record.AttachmentNames);

        Assert.Equal(1, env.Run("post", "--chat", Chat, env.MessageFile, "--yes"));
        Assert.Contains("was already sent to this chat", env.Out.ToString());
        Assert.Equal(1, env.Run("edit", env.MessageFile, "--yes"));
        Assert.Contains("was posted with a file attached (transcript.md)", env.Out.ToString());
        Assert.Equal(0, env.Teams.Writes);

        // saved again (as any later post does), it's written as lists, and still reads the same
        var store = new PostStore(state);
        store.Save(store.Load());
        var saved = JsonNode.Parse(File.ReadAllText(state))![0]!;
        Assert.Equal(["item-9"], saved["attachments"]!.AsArray().Select(n => (string?)n).ToList());
        Assert.Null(saved["attachment"]);
        Assert.Equal(["transcript.md"], Assert.Single(env.Records).AttachmentNames);
    }

    // ---------------------------------------------------------------- a file over 4 MB, in parts (0.10.0)

    private const int Part = TeamsChat.UploadPartBytes;   // 5 MiB

    /// <summary>A file of this many bytes beside the message, its content not all the same, so a part out of place shows.</summary>
    private static (string Path, byte[] Content) Large(Env env, string name, int bytes)
    {
        var content = new byte[bytes];
        new Random(bytes).NextBytes(content);
        File.WriteAllBytes(env.Combine(name), content);
        return (env.Combine(name), content);
    }

    private static List<string?> PartRanges(Env env) =>
        env.Teams.UploadRequests.Where(r => r.Method == "PUT").Select(r => r.Range).ToList();

    [Fact]
    public void A_file_over_4_MB_is_previewed_as_uploaded_in_parts_and_nothing_is_sent()
    {
        using var env = Scene();
        var (big, _) = Large(env, "recording.zip", 10_700_000);
        // a zip is a file the outbound guard can't read: the preview says --yes would hold it (exit 2)
        Assert.Equal(2, env.Run(["post", "--chat", Chat, env.MessageFile, .. AttachArgs(Files(env, "a.pdf")[0], big)]));
        Assert.Contains("unread:recording.zip", env.Out.ToString());
        Assert.Contains("with --yes this post would be held", env.Out.ToString());
        var lines = env.Out.ToString().Split('\n').Select(l => l.TrimEnd('\r')).ToList();
        Assert.Equal(["Attached: a.pdf (17 bytes)", "Attached: recording.zip (10.2 MB) (uploaded in parts)"],
            lines.Where(l => l.StartsWith("Attached:", StringComparison.Ordinal)).ToList());
        Assert.Equal(0, env.Teams.Writes);
        Assert.Empty(env.Teams.Sessions);
        Assert.Empty(env.Teams.UploadRequests);
    }

    [Fact]
    public void A_file_of_exactly_4_MB_still_goes_in_one_request()
    {
        using var env = Scene();
        var (file, content) = Large(env, "four.bin", (int)TeamsChat.SimpleUploadBytes);
        Assert.Equal(0, env.Run(["post", "--chat", Chat, env.MessageFile, "--attach", file, .. AllowUnread("four.bin"), "--yes"]));
        Assert.Contains(env.Teams.Requests, r => r is { Method: "PUT", Url: "/v1.0/me/drive/root:/Microsoft Teams Chat Files/four.bin:/content" });
        Assert.Empty(env.Teams.Sessions);
        Assert.Equal(content, env.Teams.Files["item-1"].Content);
    }

    [Fact]
    public void A_file_over_4_MB_goes_through_an_upload_session_in_parts_without_the_token_and_is_posted_as_any_other()
    {
        using var env = Scene();
        var small = Files(env, "a.pdf")[0];
        var (big, content) = Large(env, "recording.zip", 2 * Part + 1_000_000);   // two whole parts and a short one
        Assert.Equal(0, env.Run(["post", "--chat", Chat, env.MessageFile, .. AttachArgs(small, big), .. AllowUnread("recording.zip"), "--yes"]));

        // the small file one PUT as before; the large one a session at the same path, replacing a file of that name
        var session = Assert.Single(env.Teams.Sessions);
        Assert.Equal("Microsoft Teams Chat Files/recording.zip", session.Path);
        Assert.Equal("replace", (string?)session.Request!["item"]!["@microsoft.graph.conflictBehavior"]);
        Assert.True(session.Finished);
        var writes = env.Teams.Requests.Where(r => r.Method is "PUT" or "POST").Select(r => (r.Method, r.Url)).ToList();
        Assert.Equal([
            ("PUT", "/v1.0/me/drive/root:/Microsoft Teams Chat Files/a.pdf:/content"),
            ("POST", "/v1.0/me/drive/items/item-1/invite"),
            ("POST", "/v1.0/me/drive/root:/Microsoft Teams Chat Files/recording.zip:/createUploadSession"),
            ("PUT", session.Url),
            ("PUT", session.Url),
            ("PUT", session.Url),
            ("POST", "/v1.0/me/drive/items/item-2/invite"),
            ("POST", $"/v1.0/chats/{Chat}/messages"),
        ], writes);

        // parts of 5 MiB (a multiple of 320 KiB), each with its Content-Range, never with the Authorization header
        Assert.Equal(0, Part % (320 * 1024));
        var total = content.Length;
        Assert.Equal([$"bytes 0-{Part - 1}/{total}", $"bytes {Part}-{2 * Part - 1}/{total}", $"bytes {2 * Part}-{total - 1}/{total}"], PartRanges(env));
        Assert.Equal([Part, Part, 1_000_000L], env.Teams.UploadRequests.Select(r => r.Length ?? -1).ToList());
        Assert.All(env.Teams.UploadRequests, r => Assert.False(r.Authorised));
        Assert.Equal(content, env.Teams.Files["item-2"].Content);

        // then exactly as a small file: shared, attached by its item, read back, recorded
        Assert.Equal(["alex.example@example.com", "sam.sample@example.com"], SharedWith(env, "item-2"));
        Assert.Equal(["a.pdf", "recording.zip"], Posted(env)["attachments"]!.AsArray().Select(a => (string?)a!["name"]).ToList());
        Assert.Contains("Uploaded recording.zip and shared it with 2 people.", env.Out.ToString());
        Assert.Contains("Read back OK.", env.Out.ToString());
        Assert.Equal(["item-1", "item-2"], Assert.Single(env.Records).Attachments);
        Assert.Empty(env.Waits);
    }

    [Fact]
    public void A_part_that_fails_is_tried_again_after_a_wait_and_the_upload_goes_on()
    {
        using var env = Scene();
        var (big, content) = Large(env, "recording.zip", Part + 100);
        env.Teams.FailParts = 2;   // the first part: 503 twice, then accepted
        Assert.Equal(0, env.Run(["post", "--chat", Chat, env.MessageFile, "--attach", big, .. AllowUnread("recording.zip"), "--yes"]));
        Assert.Equal([$"bytes 0-{Part - 1}/{Part + 100}", $"bytes 0-{Part - 1}/{Part + 100}", $"bytes 0-{Part - 1}/{Part + 100}",
            $"bytes {Part}-{Part + 99}/{Part + 100}"], PartRanges(env));
        Assert.Equal([TimeSpan.FromSeconds(5), TimeSpan.FromSeconds(10)], env.Waits);
        // before each try again, the session is asked what it already has
        Assert.Equal(2, env.Teams.UploadRequests.Count(r => r.Method == "GET"));
        Assert.All(env.Teams.UploadRequests, r => Assert.False(r.Authorised));
        Assert.Equal(content, env.Teams.Files["item-1"].Content);
        Assert.Single(env.Teams.Messages);
        Assert.Contains("Read back OK.", env.Out.ToString());
    }

    [Fact]
    public void A_part_whose_answer_was_lost_isnt_sent_again_when_the_session_already_has_it()
    {
        using var env = Scene();
        var (big, content) = Large(env, "recording.zip", Part + 100);
        env.Teams.LoseNextPart = true;   // the first part is kept, but its answer never comes
        Assert.Equal(0, env.Run(["post", "--chat", Chat, env.MessageFile, "--attach", big, .. AllowUnread("recording.zip"), "--yes"]));
        // nextExpectedRanges says the first part is there: the next part follows it
        Assert.Equal([$"bytes 0-{Part - 1}/{Part + 100}", $"bytes {Part}-{Part + 99}/{Part + 100}"], PartRanges(env));
        Assert.Equal(content, env.Teams.Files["item-1"].Content);
        Assert.Single(env.Teams.Messages);
    }

    [Fact]
    public void A_part_that_fails_every_try_cancels_the_session_and_posts_nothing()
    {
        using var env = Scene();
        var small = Files(env, "a.pdf")[0];
        var (big, _) = Large(env, "recording.zip", Part + 100);
        env.Teams.FailParts = TeamsChat.UploadPartTries;
        Assert.Equal(1, env.Run(["post", "--chat", Chat, env.MessageFile, .. AttachArgs(small, big), .. AllowUnread("recording.zip"), "--yes"]));

        Assert.Equal(TeamsChat.UploadPartTries, PartRanges(env).Count);
        Assert.Equal([TimeSpan.FromSeconds(5), TimeSpan.FromSeconds(10), TimeSpan.FromSeconds(20)], env.Waits);
        var session = Assert.Single(env.Teams.Sessions);
        Assert.True(session.Cancelled);
        Assert.Equal(("DELETE", session.Url), env.Teams.UploadRequests.Select(r => (r.Method, r.Url)).Last());
        Assert.All(env.Teams.UploadRequests, r => Assert.False(r.Authorised));

        var output = env.Out.ToString();
        Assert.Contains($"Not sent: the upload of recording.zip failed: Part 0-{Part - 1} of recording.zip failed {TeamsChat.UploadPartTries} times", output);
        Assert.Contains("the upload was cancelled.", output);
        Assert.Contains("Nothing was posted. Already uploaded to your OneDrive (Microsoft Teams Chat Files): a.pdf, shared with the chat's members.", output);
        Assert.Empty(env.Teams.Messages);
        Assert.Empty(env.Records);
        Assert.Equal(["Microsoft Teams Chat Files/a.pdf"], env.Teams.Files.Values.Select(f => f.Path).ToList());
        Assert.Contains("upload of recording.zip failed", Log(env));
    }

    [Fact]
    public void A_part_refused_outright_cancels_the_session_at_once()
    {
        using var env = Scene();
        var (big, _) = Large(env, "recording.zip", Part + 100);
        env.Teams.FailParts = 1;
        env.Teams.PartFailure = System.Net.HttpStatusCode.BadRequest;
        Assert.Equal(1, env.Run(["post", "--chat", Chat, env.MessageFile, "--attach", big, .. AllowUnread("recording.zip"), "--yes"]));
        Assert.Single(PartRanges(env));
        Assert.Empty(env.Waits);
        Assert.True(Assert.Single(env.Teams.Sessions).Cancelled);
        Assert.Contains($"Not sent: the upload of recording.zip failed: OneDrive refused part 0-{Part - 1} of recording.zip (400", env.Out.ToString());
        Assert.Empty(env.Teams.Messages);
        Assert.Empty(env.Teams.Files);
    }

    // ---------------------------------------------------------------- a member whose account is gone (2 Dec 2026)

    private static readonly (string Id, string Name) Leaver = ("user-lee", "Lee Leaver");

    /// <summary>The review chat with a leaver in it, whose account Graph no longer resolves by email or by id.</summary>
    private static Env SceneWithLeaver()
    {
        var env = Scene();
        env.Teams.Chats[Chat].Members.Add(Leaver);
        env.Teams.Unresolvable.UnionWith([FakeTeams.EmailOf(Leaver.Name), Leaver.Id]);
        return env;
    }

    private static string Log(Env env) => File.ReadAllText(env.Combine("teams-post.log"));

    private static List<string> SharedWith(Env env, string item) =>
        env.Teams.Shared.Where(s => s.Item == item).Select(s => s.Who).ToList();

    [Fact]
    public void A_member_whose_account_is_gone_is_left_out_named_and_the_post_goes_ahead()
    {
        using var env = SceneWithLeaver();

        // the preview can't tell (the chat's member record looks like anyone else's), so it lists them as today
        Assert.Equal(0, env.Run("post", "--chat", Chat, env.MessageFile, "--attach", env.Combine("transcript.md")));
        Assert.Contains("read-only, with 3 by name: Alex Example, Sam Sample, Lee Leaver.", env.Out.ToString());
        Assert.Equal(0, env.Teams.Writes);

        Assert.Equal(0, env.Run("post", "--chat", Chat, env.MessageFile, "--attach", env.Combine("transcript.md"), "--yes"));
        var output = env.Out.ToString();
        Assert.Contains("Uploaded transcript.md and shared it with 2 people; not shared with: Lee Leaver (account not found).", output);
        Assert.Contains("Read back OK.", output);
        Assert.Single(env.Teams.Messages);
        Assert.Equal(["alex.example@example.com", "sam.sample@example.com"], SharedWith(env, "item-1"));

        // the whole invite refused (400 noResolvedUsers), then each member in turn, the leaver by email and then by id
        Assert.Equal([["alex.example@example.com", "sam.sample@example.com", "lee.leaver@example.com"],
                ["alex.example@example.com"], ["sam.sample@example.com"], ["lee.leaver@example.com"], ["user-lee"]],
            env.Teams.Invites.Select(i => i.Body["recipients"]!.AsArray().Select(r => (string?)r!["email"] ?? (string?)r!["objectId"]).ToList()).ToList());

        var log = Log(env);
        Assert.Contains("sharing transcript.md refused (400 noResolvedUsers): someone's account wasn't found; sharing with each member in turn", log);
        Assert.Contains("transcript.md not shared with Lee Leaver (account not found: noResolvedUsers), left out", log);
        Assert.Contains("transcript.md attached, not shared with: Lee Leaver (account not found)", log);
        Assert.Equal("posted", Assert.Single(env.Records).Status);
    }

    [Fact]
    public void A_member_found_gone_on_the_first_file_is_left_out_of_the_next_files_invites()
    {
        using var env = SceneWithLeaver();
        Assert.Equal(0, env.Run(["post", "--chat", Chat, env.MessageFile, .. AttachArgs(Files(env, "a.pdf", "b.md")), "--yes"]));
        var output = env.Out.ToString();
        Assert.Contains("Uploaded a.pdf and shared it with 2 people; not shared with: Lee Leaver (account not found).", output);
        Assert.Contains("Uploaded b.md and shared it with 2 people; not shared with: Lee Leaver (account not found).", output);
        // b.md: one invite, to the two who resolve
        var second = Assert.Single(env.Teams.Invites, i => i.Item == "item-2");
        Assert.Equal(2, second.Body["recipients"]!.AsArray().Count);
        Assert.Equal(["alex.example@example.com", "sam.sample@example.com"], SharedWith(env, "item-2"));
        Assert.Single(env.Teams.Messages);
    }

    [Fact]
    public void A_207_saying_noResolvedUsers_for_someone_leaves_just_them_out()
    {
        using var env = SceneWithLeaver();
        env.Teams.UnresolvableAs207 = true;
        Assert.Equal(0, env.Run("post", "--chat", Chat, env.MessageFile, "--attach", env.Combine("transcript.md"), "--yes"));
        Assert.Contains("shared it with 2 people; not shared with: Lee Leaver (account not found).", env.Out.ToString());
        Assert.Equal(3, env.Teams.Invites.Count);   // everyone, then the leaver by email and by id
        Assert.Equal(["alex.example@example.com", "sam.sample@example.com"], SharedWith(env, "item-1"));
        Assert.Single(env.Teams.Messages);
    }

    [Fact]
    public void An_invalidRequest_saying_users_could_not_be_resolved_is_a_leaver_too()
    {
        // 3 Dec 2026: Graph refused the whole invite with 400 invalidRequest, "One or more users could not be resolved",
        // not 2 Dec's noResolvedUsers; the same one-by-one fallback applies.
        using var env = SceneWithLeaver();
        env.Teams.UnresolvedAsInvalidRequest = true;
        Assert.Equal(0, env.Run("post", "--chat", Chat, env.MessageFile, "--attach", env.Combine("transcript.md"), "--yes"));
        Assert.Contains("Uploaded transcript.md and shared it with 2 people; not shared with: Lee Leaver (account not found).", env.Out.ToString());
        Assert.Equal(5, env.Teams.Invites.Count);   // everyone, each in turn, the leaver again by id
        Assert.Equal(["alex.example@example.com", "sam.sample@example.com"], SharedWith(env, "item-1"));
        Assert.Contains("sharing transcript.md refused (400 invalidRequest): someone's account wasn't found; sharing with each member in turn", Log(env));
        Assert.Single(env.Teams.Messages);
    }

    [Fact]
    public void A_207_saying_users_could_not_be_resolved_leaves_just_them_out()
    {
        using var env = SceneWithLeaver();
        env.Teams.UnresolvableAs207 = true;
        env.Teams.UnresolvedAsInvalidRequest = true;
        Assert.Equal(0, env.Run("post", "--chat", Chat, env.MessageFile, "--attach", env.Combine("transcript.md"), "--yes"));
        Assert.Contains("shared it with 2 people; not shared with: Lee Leaver (account not found).", env.Out.ToString());
        Assert.Equal(3, env.Teams.Invites.Count);
        Assert.Single(env.Teams.Messages);
    }

    [Fact]
    public void Another_invalidRequest_still_stops_before_posting()
    {
        using var env = Scene();
        env.Teams.InviteRefusal = (System.Net.HttpStatusCode.BadRequest, "invalidRequest");
        Assert.Equal(1, env.Run("post", "--chat", Chat, env.MessageFile, "--attach", env.Combine("transcript.md"), "--yes"));
        Assert.Single(env.Teams.Invites);   // not retried one by one: "refused (fake)" says nothing of users
        Assert.Empty(env.Teams.Messages);
    }

    [Fact]
    public void An_address_that_doesnt_resolve_for_an_account_that_does_is_shared_by_user_id()
    {
        using var env = Scene();
        env.Teams.Unresolvable.Add("sam.sample@example.com");
        Assert.Equal(0, env.Run("post", "--chat", Chat, env.MessageFile, "--attach", env.Combine("transcript.md"), "--yes"));
        Assert.Contains("Uploaded transcript.md and shared it with 2 people.", env.Out.ToString());
        Assert.DoesNotContain("account not found", env.Out.ToString());
        Assert.Equal(["alex.example@example.com", "user-sam"], SharedWith(env, "item-1"));
        Assert.Single(env.Teams.Messages);
    }

    [Fact]
    public void When_no_member_resolves_nothing_is_posted()
    {
        using var env = Scene();
        env.Teams.Unresolvable.UnionWith(["alex.example@example.com", "user-alex", "sam.sample@example.com", "user-sam"]);
        Assert.Equal(1, env.Run("post", "--chat", Chat, env.MessageFile, "--attach", env.Combine("transcript.md"), "--yes"));
        var output = env.Out.ToString();
        Assert.Contains("Not sent: transcript.md couldn't be shared with anyone in the chat: no account was found for Alex Example, Sam Sample.", output);
        Assert.Contains("Nothing was posted. Already uploaded to your OneDrive (Microsoft Teams Chat Files): transcript.md, not shared.", output);
        Assert.Empty(env.Teams.Messages);
        Assert.Empty(env.Records);
        Assert.Empty(env.Teams.Shared);
    }

    [Fact]
    public void Another_refusal_of_the_invite_stops_as_before()
    {
        using var env = SceneWithLeaver();
        env.Teams.InviteRefusal = (System.Net.HttpStatusCode.BadRequest, "invalidRequest");
        Assert.Equal(1, env.Run("post", "--chat", Chat, env.MessageFile, "--attach", env.Combine("transcript.md"), "--yes"));
        var output = env.Out.ToString();
        Assert.Contains("Not sent: sharing transcript.md with the chat's members failed: Teams refused POST /me/drive/items/item-1/invite (400)", output);
        Assert.Contains("Nothing was posted. Already uploaded to your OneDrive (Microsoft Teams Chat Files): transcript.md, not shared.", output);
        Assert.Single(env.Teams.Invites);   // not tried one by one
        Assert.Empty(env.Teams.Messages);
        Assert.Empty(env.Records);
    }

    [Fact]
    public void Another_refusal_for_one_person_while_sharing_one_by_one_stops()
    {
        using var env = SceneWithLeaver();
        env.Teams.ShareFails.Add("sam.sample@example.com");
        Assert.Equal(1, env.Run("post", "--chat", Chat, env.MessageFile, "--attach", env.Combine("transcript.md"), "--yes"));
        Assert.Contains("Not sent: transcript.md couldn't be shared with Sam Sample, so they couldn't open it.", env.Out.ToString());
        Assert.Empty(env.Teams.Messages);
        Assert.Empty(env.Records);
    }

    [Fact]
    public void A_post_without_files_records_no_attachments()
    {
        using var env = Scene();
        Assert.Equal(0, env.Run("post", "--chat", Chat, env.MessageFile, "--yes"));
        var saved = JsonNode.Parse(File.ReadAllText(env.Combine("posts.json")))![0]!.AsObject();
        Assert.False(saved.ContainsKey("attachments"));
        Assert.False(saved.ContainsKey("attachment"));
    }
}
