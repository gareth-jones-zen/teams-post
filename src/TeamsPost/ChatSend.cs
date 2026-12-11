using System.Text.Json.Nodes;
using M365Graph;

namespace TeamsPost;

/// <summary>One file to attach (--attach FILE, with the --name and --source after it): the file, the name it's uploaded
/// and shown as (null: its own name), and the file it was made from (null: none), which the outbound guard reads in
/// place of one it can't read, such as a PDF made from markdown.</summary>
public sealed record AttachFile(string File, string? Name, string? Source = null);

/// <summary>The files to attach to a post (post --chat --attach, up to MaxAttachments), and whether people outside
/// the organisation may be given them.</summary>
public sealed record AttachRequest(IReadOnlyList<AttachFile> Files, bool External);

/// <summary>reply, and post --chat: a file sent into any chat the signed-in person is in, by its id, once per chat,
/// read back; a reply can quote the message it answers, a post can carry files.</summary>
public static partial class Commands
{
    /// <summary>The state file's target for a post --chat (not a valid target name, so it can't clash with one).</summary>
    public const string ChatTarget = "(chat)";

    /// <summary>The largest file --attach uploads: 250 MB, well within OneDrive's own limit (250 GB), and enough for a
    /// recording or a pack of documents. Up to TeamsChat.SimpleUploadBytes (4 MB) a file goes in one request; a larger
    /// one in parts, through an upload session.</summary>
    public const long MaxAttachBytes = 250L * 1024 * 1024;

    /// <summary>The most files one post carries (Teams' own limit on files per message).</summary>
    public const int MaxAttachments = 10;

    /// <summary>reply: preview, or (yes) post the file into a chat the signed-in person is in, once, optionally
    /// quoting the message it answers, and read it back.</summary>
    public static int Reply(Session session, string chatId, string file, string? toId, bool yes, bool again) =>
        SendInChat(session, chatId, file, toId, null, yes, again, ReplyTarget);

    /// <summary>post --chat: preview, or (yes) post the file into a chat the signed-in person is in, by its id, once,
    /// with files attached if asked (each uploaded to their OneDrive and shared with the chat's members by name, all
    /// checked before the first is uploaded), and read it back.</summary>
    public static int PostToChat(Session session, string chatId, string file, AttachRequest? attach, bool yes, bool again) =>
        SendInChat(session, chatId, file, null, attach, yes, again, ChatTarget);

    private static readonly char[] BadNameCharacters = ['/', '\\', ':', '*', '?', '"', '<', '>', '|'];

    /// <summary>The chat post --people creates when there's none with exactly those members: its type (oneOnOne or
    /// group), its topic (a group's, if --topic), the signed-in person, and the people it's with.</summary>
    public sealed record NewChat(string ChatType, string? Topic, ChatMember Me, IReadOnlyList<DirectoryUser> People);

    /// <summary>heading replaces the "To ..." line (post --people says which chat, or that one would be created).
    /// create: there's no chat yet (chatId unused); it's created once every check has passed and every file is
    /// uploaded and shared, just before the message is posted, so a refusal anywhere leaves no chat behind.</summary>
    private static int SendInChat(Session session, string chatId, string file, string? toId, AttachRequest? attach, bool yes, bool again,
        string recordTarget, string? heading = null, NewChat? create = null)
    {
        var verb = recordTarget == ReplyTarget ? "reply" : "post";
        if (create is null)
            CheckChatId(chatId);
        if (toId is not null)
            CheckMessageId(toId);
        var config = session.Config;
        string markdown, html;
        try
        {
            markdown = TeamsMarkdown.MessageText(File.ReadAllText(file), file, config.DraftMarker, config.StripFrontmatter);
            html = TeamsMarkdown.ToHtml(markdown);
        }
        catch (Exception error) when (error is FileNotFoundException or DirectoryNotFoundException)
        {
            throw new RefusedException($"No file at {PostStore.Normalise(file)}.");
        }
        var full = PostStore.Normalise(file);
        var files = attach is null ? [] : ReadAttachments(attach);
        var output = session.Out;

        var chat = session.Chat();
        ChatSummary info;
        string me;
        IReadOnlyList<ChatMember> members;
        if (create is null)
        {
            try
            {
                info = chat.Chat(chatId);
            }
            catch (GraphRefusedException error) when (error.Status is 400 or 403 or 404)
            {
                output.WriteLine($"Not sent: {chatId} isn't a chat you can read ({error.Status}). {verb} only sends to chats you're in, not channels.");
                return 1;
            }
            (me, _) = chat.Me();
            members = chat.Members(chatId);
        }
        else
        {
            info = new ChatSummary("", create.Topic, create.ChatType, null);
            me = create.Me.UserId!;
            members = [create.Me, .. create.People.Select(p => new ChatMember(p.Id, p.Name) { Email = p.Mail })];
        }
        var where = create is null ? chatId : "(new chat)";   // for the log, until the chat exists
        var mine = members.FirstOrDefault(m => m.UserId == me);
        if (mine is null)
        {
            output.WriteLine($"Not sent: you aren't a member of {chatId}.");
            return 1;
        }
        var others = members.Where(m => m.UserId != me).ToList();
        var names = others.Select(m => m.Name ?? "?").ToList();
        var title = info.Topic is { Length: > 0 } topic ? topic
            : names.Count == 0 ? "(just you)"
            : string.Join(", ", names.Take(4)) + (names.Count > 4 ? $" and {names.Count - 4} more" : "");

        ChatMessage? quoted = null;
        if (toId is not null)
        {
            try
            {
                quoted = chat.Get(chatId, toId);
            }
            catch (GraphRefusedException error) when (error.Status is 400 or 403 or 404)
            {
                // Graph answers 403, not 404, for a message id that isn't in the chat
                output.WriteLine($"Not sent: there's no message {toId} in that chat (Teams said {error.Status}).");
                return 1;
            }
            if (quoted.Deleted || quoted.MessageType != "message")
            {
                output.WriteLine($"Not sent: message {toId} is {(quoted.Deleted ? "deleted" : "a system event")}, so it can't be quoted.");
                return 1;
            }
        }

        output.WriteLine(heading ?? $"To {title} ({ChatTypeName(info.ChatType)}, chat {chatId}):");
        if (quoted is not null)
            output.WriteLine($"Replying to {quoted.From ?? "?"}, {When(quoted.CreatedAt)}: \"{Trim(TextOf(quoted.Html).Replace('\n', ' '), QuotePreviewLimit)}\"");
        output.WriteLine();
        foreach (var line in PlainText.Lines(html))
            output.WriteLine("  " + line);
        output.WriteLine();

        if (attach is not null)
        {
            // Shared by name with each member, so only someone outside the organisation needs saying yes to.
            var outside = create is not null
                ? others.Where(m => create.People.Any(p => p.Id == m.UserId && p.Guest)).ToList()
                : others.Where(m => m.UserId is null || (m.TenantId is { Length: > 0 } tenant && mine.TenantId is { Length: > 0 } own
                                                         && !string.Equals(tenant, own, StringComparison.OrdinalIgnoreCase))).ToList();
            var it = files.Count == 1 ? "the file" : "the files";
            foreach (var each in files)
                output.WriteLine($"Attached: {each.Name} ({Size(each.Length)})" + (each.Length > TeamsChat.SimpleUploadBytes ? " (uploaded in parts)" : ""));
            output.WriteLine($"{(files.Count == 1 ? "Uploaded" : $"All {files.Count} uploaded")} to your OneDrive ({TeamsChat.ChatFilesFolder}) and shared, "
                             + (others.Count == 0 ? "with no one (you're the only member)." : $"read-only, with {others.Count} by name: {string.Join(", ", names)}."));
            if (outside.Count > 0)
            {
                var who = string.Join(", ", outside.Select(m => m.Name ?? m.Email ?? "(someone unnamed)"));
                if (!attach.External)
                {
                    output.WriteLine($"Not sent: {who} {(outside.Count == 1 ? "is" : "are")} outside your organisation, and {it} would be shared with them. "
                                     + "Add --external to share with them anyway.");
                    return 1;
                }
                output.WriteLine($"Outside your organisation (--external): {who}.");
            }
            if (others.FirstOrDefault(m => m.Email is null && m.UserId is null) is { } nobody)
            {
                output.WriteLine($"Not sent: {nobody.Name ?? "a member"} has neither an email address nor a user id, so {it} can't be shared with them.");
                return 1;
            }
            output.WriteLine();
        }

        var earlier = create is not null ? [] : session.Store.Load().Where(r => r.Chat == chatId && PostStore.SameFile(r.File, full)).ToList();
        if (earlier.Count > 0 && !again)
        {
            var last = earlier[^1];
            var change = last.Target == ChatTarget && last.Attachments.Count == 0 ? $"To change that message: teams-post edit \"{file}\". " : "";
            output.WriteLine(last.Landed
                ? $"Not sent: {full} was already sent to this chat on {last.PostedAt} (message {last.Id}). {change}To send it again anyway: add --again."
                : $"Not sent: {full} was sent to this chat on {last.PostedAt}, but no answer came back, so it may be there. "
                  + $"Check with: teams-post show {chatId}. To send it anyway: add --again.");
            return 1;
        }
        BackgroundTools.Outbound.OutboundMessage Guarded() => session.Gate!.Message(title, others, markdown, file, GuardFiles(attach));   // everyone but the sender
        if (!yes)
            return Previewed(session, session.Gate is null ? null : Guarded, verb, $"Nothing has been sent. Run again with --yes to send this {verb}.");

        // The door, once, before the first write (an upload, a new chat, the message): held is exit 2, nothing sent.
        var pass = session.Gate?.Check(Guarded(), verb);
        if (pass is { Go: false })
            return Held(session, pass);
        pass?.Say(output);
        try
        {
            return Send(session, chatId, toId, attach, recordTarget, create, verb, full, files, chat, info, me, others, where, html, quoted);
        }
        finally
        {
            // Anything uploaded, shared, created or posted may have reached someone: the overrides are journalled.
            pass?.Sent();
        }
    }

    /// <summary>The attached files as the outbound guard reads them: each by its name as uploaded, its path, and the
    /// file it was made from (--source).</summary>
    private static IReadOnlyList<BackgroundTools.Outbound.OutboundFile> GuardFiles(AttachRequest? attach) =>
        attach is null ? [] : attach.Files.Select(f => new BackgroundTools.Outbound.OutboundFile
        {
            Name = f.Name ?? Path.GetFileName(f.File),
            Path = PostStore.Normalise(f.File),
            Source = f.Source is null ? null : PostStore.Normalise(f.Source),
        }).ToList();

    private static int Send(Session session, string chatId, string? toId, AttachRequest? attach, string recordTarget, NewChat? create,
        string verb, string full, IReadOnlyList<(string Name, string Path, long Length)> files, TeamsChat chat, ChatSummary info, string me,
        List<ChatMember> others, string where, string html, ChatMessage? quoted)
    {
        var output = session.Out;
        var uploaded = new List<DriveFile>();
        var gone = new List<ChatMember>();   // members whose account Graph can't find: skipped for every file
        if (attach is not null)
        {
            chat.RequireFiles();   // FilesConsentException (exit 3) before anything is uploaded
            // One file at a time: uploaded, then shared. The first failure stops it, nothing is posted, and it says
            // which files are already in the sender's OneDrive.
            foreach (var (name, path, _) in files)
            {
                DriveFile? done = null;
                string? failure = null;
                try
                {
                    try
                    {
                        done = chat.Upload(name, path);
                    }
                    catch (Exception error) when (error is GraphRefusedException or DeliveryUnknownException or UploadFailedException)
                    {
                        session.Log($"{verb} {where}: upload of {name} failed ({error.Message})");
                        failure = $"the upload of {name} failed: {error.Message}";
                    }
                    if (done is not null && others.Count > 0)
                    {
                        try
                        {
                            failure = ShareFile(session, chat, $"{verb} {where}", done, others, gone);
                        }
                        catch (Exception error) when (error is GraphRefusedException or DeliveryUnknownException)
                        {
                            session.Log($"{verb} {where}: sharing {name} failed ({error.Message})");
                            failure = $"sharing {name} with the chat's members failed: {error.Message}";
                        }
                    }
                }
                catch (Exception error)
                {
                    // Anything else (a sign-in that lapsed, an answer OneDrive shouldn't give) still stops the run as
                    // it always has, but first says what's already uploaded.
                    session.Log($"{verb} {where}: attaching {name} failed ({error.GetType().Name}: {error.Message})");
                    output.WriteLine("Nothing was posted. " + StoppedPartWay(uploaded, done));
                    throw;
                }
                if (failure is not null)
                {
                    output.WriteLine($"Not sent: {failure}");
                    output.WriteLine("Nothing was posted. " + StoppedPartWay(uploaded, done));
                    return 1;
                }
                uploaded.Add(done!);
                var shared = others.Count - gone.Count;
                output.WriteLine($"Uploaded {done!.Name} and shared it with {shared} {(shared == 1 ? "person" : "people")}"
                                 + (gone.Count == 0 ? "." : $"; not shared with: {NotFound(gone)}."));
            }
        }

        if (create is not null)
        {
            // Every check has passed and every file is shared: only now is the chat made.
            var kind = ChatTypeName(create.ChatType);
            var with = string.Join(", ", create.People.Select(p => p.Name));
            string? stopped = null;
            try
            {
                chatId = chat.CreateChat(create.ChatType, create.Topic, me, create.People);
            }
            catch (GraphRefusedException error)
            {
                session.Log($"{verb} {where}: creating a {kind} with {with} refused ({error.Status})");
                output.WriteLine($"Not sent: the {kind} couldn't be created: {error.Message}");
                stopped = "Nothing was posted.";
            }
            catch (DeliveryUnknownException error)
            {
                session.Log($"{verb} {where}: creating a {kind} with {with}: no answer ({error.Message})");
                output.WriteLine($"No answer from Teams creating the {kind}: {error.Message}");
                stopped = "It may have been created, so nothing was posted; running it again posts into it if it was.";
            }
            if (stopped is not null)
            {
                output.WriteLine(stopped + (uploaded.Count == 0 ? "" : " " + StoppedPartWay(uploaded, null)));
                return 1;
            }
            session.Log($"{verb}: created {kind} {chatId} with {with}");
            output.WriteLine($"Created the {kind} with {with} (chat {chatId}).");
        }

        var payload = ReplyPayload(html, quoted);
        foreach (var each in uploaded)
            Attach(payload, each);
        var sent = (string)payload["body"]!["content"]!;
        var sha = PostStore.Hash(sent);
        var postedAt = Stamp(session.Now());
        PostRecord Record(string? id, string? created, string status) =>
            new(full, recordTarget, chatId, id, created, sha, status, postedAt)
            {
                ReplyTo = toId,
                Attachments = uploaded.Select(f => f.ItemId).ToList(),
                AttachmentNames = uploaded.Select(f => f.Name).ToList(),
            };
        ChatMessage posted;
        try
        {
            posted = chat.Post(chatId, payload);
        }
        catch (DeliveryUnknownException error)
        {
            session.Store.Add(Record(null, null, "unknown"));
            session.Log($"{verb} {chatId}: no answer ({error.Message})");
            output.WriteLine($"No answer from Teams: {error.Message}");
            output.WriteLine($"It may have been sent, so it wasn't sent again. Check with: teams-post show {chatId}");
            return 1;
        }
        catch (GraphRefusedException error)
        {
            session.Log($"{verb} {chatId}: refused ({error.Status})");
            output.WriteLine($"Not sent: {error.Message}");
            return 1;
        }
        if (string.IsNullOrEmpty(posted.Id))
        {
            session.Store.Add(Record(null, null, "unknown"));
            output.WriteLine($"Teams accepted the {verb} but didn't say its id, so it can't be read back. Check with: teams-post show {chatId}");
            return 1;
        }
        session.Store.Add(Record(posted.Id, posted.Created, "posted"));
        session.Log($"{(verb == "reply" ? "replied in" : "posted in")} {chatId} {posted.Id} from {full}"
                    + (uploaded.Count == 0 ? "" : $", {string.Join(", ", uploaded.Select(f => f.Name))} attached")
                    + (gone.Count == 0 ? "" : $", not shared with: {NotFound(gone)}"));
        output.WriteLine($"Sent {posted.Id} at {posted.Created ?? postedAt}.");
        return ReadBack(session, chat, chatId, chatId, posted.Id, sent, Mention.None, toId, uploaded);
    }

    /// <summary>Graph's error code for an invite naming someone it can't resolve: their account is gone (a leaver still
    /// listed in the chat) or disabled. It refuses the whole invite with it (400), or that person in a 207.</summary>
    public const string NoResolvedUsers = "noResolvedUsers";

    private static bool Unresolved(string? code) => string.Equals(code, NoResolvedUsers, StringComparison.OrdinalIgnoreCase);

    private static string Who(ChatMember person) => person.Name ?? person.Email ?? person.UserId ?? "?";

    private static string NotFound(IEnumerable<ChatMember> people) => string.Join(", ", people.Select(p => $"{Who(p)} (account not found)"));

    /// <summary>Shares one uploaded file with the chat's other members by name, leaving out anyone whose account Graph
    /// can't find (they couldn't open it anyway; 2 Dec 2026, a leaver in a meeting chat failed the whole invite with
    /// 400 noResolvedUsers). When the invite is refused with noResolvedUsers, or a 207 gives it for some people, it's
    /// sent again one person at a time (by email, then by user id, since an address may not resolve where the account
    /// does); anyone still refused with it is added to gone, logged, and left out of the later files' invites too.
    /// Returns null when everyone else has the file; otherwise why it stopped: a refusal of any other kind, or every
    /// remaining member unresolvable. Any other refusal of the whole invite, or an answer that never came, is thrown.</summary>
    private static string? ShareFile(Session session, TeamsChat chat, string what, DriveFile file, IReadOnlyList<ChatMember> others,
        List<ChatMember> gone)
    {
        var people = others.Where(m => !gone.Contains(m)).ToList();
        List<ChatMember> oneByOne;
        try
        {
            var refused = chat.Share(file.ItemId, people);
            if (refused.Count == 0)
                return null;
            if (refused.Where(r => !r.Unresolved).Select(r => Who(r.Person)).ToList() is { Count: > 0 } other)
            {
                session.Log($"{what}: {file.Name} not shared with {other.Count} member(s)");
                return $"{file.Name} couldn't be shared with {string.Join(", ", other)}, so they couldn't open it.";
            }
            oneByOne = refused.Select(r => r.Person).ToList();
            session.Log($"{what}: {file.Name}: no account found for {oneByOne.Count} member(s) ({NoResolvedUsers}); sharing with each of them in turn");
        }
        catch (GraphRefusedException error) when (error.Unresolved)
        {
            oneByOne = people;
            session.Log($"{what}: sharing {file.Name} refused ({error.Status} {error.Code}): someone's account wasn't found; sharing with each member in turn");
        }

        var unresolved = new List<ChatMember>();
        foreach (var person in oneByOne)
        {
            var code = ShareOne(chat, file, person, byId: false);
            if (Unresolved(code) && person.Email is not null && person.UserId is not null)
                code = ShareOne(chat, file, person, byId: true);
            if (code is null)
                continue;
            if (!Unresolved(code))
            {
                session.Log($"{what}: {file.Name} not shared with {Who(person)} ({code})");
                return $"{file.Name} couldn't be shared with {Who(person)}, so they couldn't open it.";
            }
            unresolved.Add(person);
        }
        if (unresolved.Count == people.Count)
        {
            session.Log($"{what}: {file.Name} not shared with anyone: no account found for {string.Join(", ", people.Select(Who))}");
            return $"{file.Name} couldn't be shared with anyone in the chat: no account was found for {string.Join(", ", people.Select(Who))}.";
        }
        foreach (var person in unresolved)
            session.Log($"{what}: {file.Name} not shared with {Who(person)} (account not found: {NoResolvedUsers}), left out");
        gone.AddRange(unresolved);
        return null;
    }

    /// <summary>An invite of one person: null when it worked; NoResolvedUsers when they couldn't be resolved, however
    /// Graph said it; else Graph's code for them ("(none)" when it gave none). Any other refusal of the whole invite, or
    /// an answer that never came, is thrown.</summary>
    private static string? ShareOne(TeamsChat chat, DriveFile file, ChatMember person, bool byId)
    {
        try
        {
            return chat.Share(file.ItemId, [person], byId) is [var refused, ..] ? refused.Unresolved ? NoResolvedUsers : refused.Code ?? "(none)" : null;
        }
        catch (GraphRefusedException error) when (error.Unresolved)
        {
            return NoResolvedUsers;
        }
    }

    /// <summary>Every file to attach, read and checked before anything is uploaded: at most MaxAttachments, each one
    /// there and readable, up to MaxAttachBytes, with a name OneDrive takes, and no two with the same name (they'd
    /// replace each other in the Chat Files folder). Each file's name, full path and size, in order; the content is
    /// read as it's uploaded, so ten large files aren't all held in memory.</summary>
    public static IReadOnlyList<(string Name, string Path, long Length)> ReadAttachments(AttachRequest attach)
    {
        if (attach.Files.Count > MaxAttachments)
            throw new UsageException($"{attach.Files.Count} files to attach: a post takes up to {MaxAttachments} (Teams' own limit). Nothing was uploaded or sent.");
        var files = new List<(string Name, string Path, long Length)>();
        foreach (var each in attach.Files)
        {
            var path = PostStore.Normalise(each.File);
            long length;
            try
            {
                // Opened, not just looked at, so a file that can't be read is refused now rather than part-way through.
                using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
                length = stream.Length;
            }
            catch (Exception error) when (error is FileNotFoundException or DirectoryNotFoundException)
            {
                throw new RefusedException($"No file to attach at {path}. Nothing was uploaded or sent.");
            }
            catch (Exception error) when (error is UnauthorizedAccessException or IOException)
            {
                throw new RefusedException($"Can't read the file to attach at {path} ({error.Message}). Nothing was uploaded or sent.");
            }
            if (length > MaxAttachBytes)
                throw new RefusedException($"{path} is {Size(length)}: --attach takes files up to "
                                           + $"{MaxAttachBytes / 1024 / 1024} MB. Nothing was uploaded or sent.");
            if (each.Source is { } source && !File.Exists(PostStore.Normalise(source)))
                throw new RefusedException($"No file at {PostStore.Normalise(source)} (--source for {each.File}). Nothing was uploaded or sent.");
            var name = each.Name ?? Path.GetFileName(each.File);
            if (name.Trim().Length == 0 || name.IndexOfAny(BadNameCharacters) >= 0 || name.EndsWith('.'))
                throw new UsageException($"'{name}' can't be a file's name in OneDrive (no / \\ : * ? \" < > |, and not ending in a dot).");
            if (files.Any(f => string.Equals(f.Name, name, StringComparison.OrdinalIgnoreCase)))
                throw new UsageException($"Two files to attach would both be named '{name}', and OneDrive would keep only one: name one with --name.");
            files.Add((name, path, length));
        }
        return files;
    }

    private static string Size(long bytes) =>
        bytes < 1024 ? $"{bytes} bytes"
        : bytes < 1024 * 1024 ? $"{(bytes + 1023) / 1024} KB"
        : string.Create(System.Globalization.CultureInfo.InvariantCulture, $"{bytes / 1024.0 / 1024:0.0} MB");

    /// <summary>After an upload or a share failed part-way: which files are now in the sender's OneDrive (and which of
    /// those are shared), so a second run isn't made blindly. A second run uploads them again, replacing them.</summary>
    private static string StoppedPartWay(IReadOnlyList<DriveFile> shared, DriveFile? unshared)
    {
        var there = shared.Select(f => f.Name).Concat(unshared is null ? [] : [unshared.Name]).ToList();
        if (there.Count == 0)
            return "Running it again uploads it again (replacing anything of that name).";
        return $"Already uploaded to your OneDrive ({TeamsChat.ChatFilesFolder}): {string.Join(", ", there)}"
               + (shared.Count == 0 ? ", not shared" : unshared is null ? ", shared with the chat's members"
                   : $"; shared with the chat's members: {string.Join(", ", shared.Select(f => f.Name))}")
               + ". Running it again uploads and shares them again, replacing them.";
    }

    /// <summary>A file attached as Teams' own attachments are: an attachment tag at the end of the body, and a
    /// "reference" attachment with the id from the file's eTag, its WebDAV URL and its name.</summary>
    public static void Attach(JsonObject payload, DriveFile file)
    {
        var body = (JsonObject)payload["body"]!;
        body["content"] = (string)body["content"]! + $"<attachment id=\"{file.AttachmentId}\"></attachment>";
        if (payload["attachments"] is not JsonArray attachments)
            payload["attachments"] = attachments = [];
        attachments.Add((JsonNode)new JsonObject
        {
            ["id"] = file.AttachmentId,
            ["contentType"] = "reference",
            ["contentUrl"] = file.ContentUrl,
            ["name"] = file.Name,
        });
    }
}
