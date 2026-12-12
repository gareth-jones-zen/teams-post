using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using M365Graph;

namespace TeamsPost;

/// <summary>A message as Graph returns it: the parts teams-post reads.</summary>
public sealed record ChatMessage(string Id, string? Created, string? From, string MessageType, bool Deleted, string Html,
    IReadOnlyList<MentionInfo> Mentions)
{
    /// <summary>The sender's user id; null for an app, a bot or a system event.</summary>
    public string? FromUserId { get; init; }

    /// <summary>Sent by an app or a bot (from.application), not a person.</summary>
    public bool FromApplication { get; init; }

    /// <summary>The sender as Graph gave it (the "from" object), for quoting the message.</summary>
    public JsonObject? FromJson { get; init; }

    /// <summary>The attachments' ids and content types (a quoted message is a "messageReference").</summary>
    public IReadOnlyList<(string? Id, string? ContentType)> Attachments { get; init; } = [];

    /// <summary>What a system event was (Graph's eventDetail, as it gave it); null for an ordinary message.</summary>
    public JsonObject? EventDetail { get; init; }

    /// <summary>A system event (a recording, a call ending, someone added): it carries an eventDetail, or Graph calls
    /// it systemEventMessage (unknownFutureValue when the Prefer header isn't honoured).</summary>
    public bool IsSystemEvent => EventDetail is not null || MessageType is "systemEventMessage" or "unknownFutureValue";

    /// <summary>A message a person wrote: not a system event, not from an app, not deleted.</summary>
    public bool ByPerson => MessageType == "message" && !Deleted && !FromApplication && FromUserId is not null;

    public DateTimeOffset? CreatedAt =>
        DateTimeOffset.TryParse(Created, System.Globalization.CultureInfo.InvariantCulture,
            System.Globalization.DateTimeStyles.AssumeUniversal, out var at) ? at : null;

    public static ChatMessage Parse(JsonNode? json)
    {
        var mentions = new List<MentionInfo>();
        if (json?["mentions"] is JsonArray array)
            foreach (var m in array)
                mentions.Add(new MentionInfo((int?)m?["id"] ?? -1, (string?)m?["mentionText"],
                    (string?)m?["mentioned"]?["conversation"]?["id"], (string?)m?["mentioned"]?["conversation"]?["conversationIdentityType"])
                {
                    UserId = (string?)m?["mentioned"]?["user"]?["id"],
                });
        var attachments = new List<(string?, string?)>();
        if (json?["attachments"] is JsonArray items)
            foreach (var a in items)
                attachments.Add(((string?)a?["id"], (string?)a?["contentType"]));
        var from = json?["from"] as JsonObject;
        return new ChatMessage(
            (string?)json?["id"] ?? "",
            (string?)json?["createdDateTime"],
            (string?)from?["user"]?["displayName"] ?? (string?)from?["application"]?["displayName"],
            (string?)json?["messageType"] ?? "message",
            json?["deletedDateTime"] is JsonValue || json?["isDeleted"] is JsonValue deleted && deleted.TryGetValue<bool>(out var isDeleted) && isDeleted,
            (string?)json?["body"]?["content"] ?? "",
            mentions)
        {
            FromUserId = (string?)from?["user"]?["id"],
            FromApplication = from?["application"] is JsonObject,
            FromJson = (JsonObject?)from?.DeepClone(),
            Attachments = attachments,
            EventDetail = (json?["eventDetail"] as JsonObject)?.DeepClone() as JsonObject,
        };
    }
}

public sealed record MentionInfo(int Id, string? Text, string? ConversationId, string? ConversationType)
{
    /// <summary>The person mentioned, when it's a person.</summary>
    public string? UserId { get; init; }
}

/// <summary>A chat as /me/chats lists it, with its last message's preview (null if it has none).</summary>
public sealed record ChatSummary(string Id, string? Topic, string ChatType, ChatMessage? Last);

/// <summary>Someone in a chat: their user id and name, and (Graph's aadUserConversationMember) email and home tenant.</summary>
public sealed record ChatMember(string? UserId, string? Name)
{
    public string? Email { get; init; }
    public string? TenantId { get; init; }
}

/// <summary>Someone in the organisation's directory (post --people): their user id, display name, email and sign-in
/// name. A guest's sign-in name has #EXT# in it: they're from outside the organisation.</summary>
public sealed record DirectoryUser(string Id, string Name, string? Mail, string? Upn)
{
    public bool Guest => Upn?.Contains("#EXT#", StringComparison.OrdinalIgnoreCase) == true;

    public string Label => Mail ?? Upn ?? Id;
}

/// <summary>A file uploaded for a chat: its drive item id and name, the GUID from its eTag (a reference attachment's
/// id) and its WebDAV URL (the attachment's contentUrl), as Microsoft's "send a message with a file attachment"
/// example takes them.</summary>
public sealed record DriveFile(string ItemId, string Name, string AttachmentId, string ContentUrl, long Size);

/// <summary>Attaching a file needs Files.ReadWrite, and no sign-in holds it (never asked for, refused, or waiting
/// for an admin's approval). Nothing was uploaded or sent.</summary>
public sealed class FilesConsentException(string message, Exception? inner = null) : Exception(message, inner);

/// <summary>Graph answered a request with a refusal (4xx): nothing was changed. A throttle (429) isn't one: a read
/// throttled past Graph's tries stays M365Graph's GraphRequestException, which WinBackground's Settle holds just after
/// a wake.</summary>
public sealed class GraphRefusedException(int status, string message, string? code = null, bool unresolved = false) : Exception(message)
{
    public int Status { get; } = status;

    /// <summary>Graph's error code ("noResolvedUsers", "accessDenied"), when the answer gave one.</summary>
    public string? Code { get; } = code;

    /// <summary>Whether it says someone named couldn't be resolved (an account gone): TeamsChat.UsersUnresolved.</summary>
    public bool Unresolved { get; } = unresolved;
}

/// <summary>Someone the invite didn't give the file to, with Graph's error code for them (null when it gave none).</summary>
public sealed record ShareRefusal(ChatMember Person, string? Code, bool Unresolved = false);

/// <summary>A post or an edit was sent, but whether it was applied isn't known (no answer, or a 5xx). It is never
/// sent again; reading the chat tells the truth.</summary>
public sealed class DeliveryUnknownException(string message, Exception? inner = null) : Exception(message, inner);

/// <summary>The Teams chat calls teams-post makes, through M365Graph.
///
/// The scopes are asked for per call, so each command needs only its own consent: posting needs ChatMessage.Send,
/// reading Chat.Read, and editing Chat.ReadWrite (Graph's only delegated permission for changing a chat message).
///
/// Writes go through SendRawAsync with GraphRetryPolicy.Write: sent again only after a 429 (refused before it was
/// looked at) or a connection that never opened. A timeout, a dropped connection after sending or a 5xx may have
/// been applied, so it's never resent: M365Graph throws GraphDeliveryUnknownException, which becomes
/// DeliveryUnknownException. A 4xx is a refusal (GraphRefusedException): nothing changed. Reads (GET) are retried
/// on a 429, a 5xx or a dropped connection.</summary>
public sealed partial class TeamsChat(GraphClient graph, HttpClient? uploadHttp = null, Action<TimeSpan>? wait = null,
    string? lookupScope = null)
{
    public static readonly string[] SendScopes = ["ChatMessage.Send"];
    public static readonly string[] ReadScopes = ["Chat.Read"];
    public static readonly string[] EditScopes = ["Chat.ReadWrite"];

    /// <summary>Uploading a file to the signed-in person's OneDrive and sharing it (post --attach): asked for only
    /// when first needed, as editing's Chat.ReadWrite is.</summary>
    public static readonly string[] FileScopes = ["Files.ReadWrite"];

    /// <summary>What Files.ReadWrite is for, and the command that asks for it, for a message that says which kind of
    /// problem it is (0.5.1, background-tools-lib's PermissionProblems).</summary>
    public static PermissionContext FilesContext { get; } = new("teams-post")
    {
        Feature = "post --attach: sharing a file in a chat",
        ConsentCommand = "teams-post sign-in --files",
    };

    /// <summary>The folder in a person's OneDrive where Teams keeps the files they attach in chats.</summary>
    public const string ChatFilesFolder = "Microsoft Teams Chat Files";
    public static readonly string[] MeScopes = ["User.Read"];

    /// <summary>What sign-in asks for: enough to post, read back, and know who's signed in.</summary>
    public static readonly string[] SignInScopes = ["ChatMessage.Send", "Chat.Read", "User.Read"];

    /// <summary>Sent with every read of a chat or its messages: without it Graph answers a system event's messageType
    /// (an evolvable enum) as unknownFutureValue rather than systemEventMessage. If Graph ignores it nothing fails:
    /// an event is named from its eventDetail either way.</summary>
    public static IReadOnlyDictionary<string, string> ChatHeaders { get; } =
        new Dictionary<string, string> { ["Prefer"] = "include-unknown-enum-members" };

    public GraphClient Graph { get; } = graph;

    private static string Messages(string chatId) => $"/chats/{chatId}/messages";

    /// <summary>Post a new message; returns it as Graph created it.</summary>
    public ChatMessage Post(string chatId, JsonObject payload) =>
        ChatMessage.Parse(Write(HttpMethod.Post, Messages(chatId), payload, SendScopes));

    /// <summary>Replace a message's body (and mentions).</summary>
    public void Edit(string chatId, string messageId, JsonObject payload) =>
        Write(HttpMethod.Patch, $"{Messages(chatId)}/{messageId}", payload, EditScopes);

    public ChatMessage Get(string chatId, string messageId) =>
        ChatMessage.Parse(Read($"{Messages(chatId)}/{messageId}", ReadScopes, ChatHeaders));

    /// <summary>The newest messages, newest first (Graph allows up to 50 at a time).</summary>
    public IReadOnlyList<ChatMessage> Latest(string chatId, int count)
    {
        var page = Read($"{Messages(chatId)}?$top={count}&$orderby=createdDateTime%20desc", ReadScopes, ChatHeaders);
        return page["value"] is JsonArray items ? items.Select(ChatMessage.Parse).ToList() : [];
    }

    /// <summary>A chat's messages sent since then, newest first, page by page (50 a page) until one is older or pages
    /// run out; complete is false when there were more to read (from, 0.13.0).</summary>
    public (IReadOnlyList<ChatMessage> Messages, bool Complete) MessagesSince(string chatId, DateTimeOffset since, int pages)
    {
        var messages = new List<ChatMessage>();
        string? next = $"{Messages(chatId)}?$top=50&$orderby=createdDateTime%20desc";
        for (var page = 0; page < pages && !string.IsNullOrEmpty(next); page++)
        {
            var reply = Read(next, ReadScopes, ChatHeaders);
            next = (string?)reply["@odata.nextLink"];
            foreach (var item in reply["value"] as JsonArray ?? [])
            {
                var message = ChatMessage.Parse(item);
                if (message.CreatedAt is { } at && at < since)
                    return (messages, true);
                messages.Add(message);
            }
        }
        return (messages, string.IsNullOrEmpty(next));
    }

    /// <summary>Who's signed in: their user id and name (User.Read).</summary>
    public (string Id, string? Name) Me()
    {
        var me = Read("/me?$select=id,displayName", MeScopes);
        return ((string?)me["id"] is { Length: > 0 } id ? id : throw new InvalidOperationException("Graph didn't say who's signed in."),
            (string?)me["displayName"]);
    }

    /// <summary>The signed-in person's chats, the most recently active first, until (and including) the first whose
    /// last message is older than since (or has none). At most pages × 50 chats.</summary>
    public IReadOnlyList<ChatSummary> ChatsSince(DateTimeOffset since, int pages = 20)
    {
        var chats = new List<ChatSummary>();
        string? next = "/me/chats?$expand=lastMessagePreview&$orderby=lastMessagePreview/createdDateTime%20desc&$top=50";
        for (var page = 0; page < pages && !string.IsNullOrEmpty(next); page++)
        {
            var reply = Read(next, ReadScopes, ChatHeaders);
            next = (string?)reply["@odata.nextLink"];
            foreach (var item in reply["value"] as JsonArray ?? [])
            {
                var last = item?["lastMessagePreview"] is JsonObject preview ? ChatMessage.Parse(preview) : null;
                chats.Add(new ChatSummary((string?)item?["id"] ?? "", (string?)item?["topic"], (string?)item?["chatType"] ?? "", last));
                if (last?.CreatedAt is not { } at || at < since)
                    return chats;
            }
        }
        return chats;
    }

    /// <summary>A chat by id: its topic and type. A chat the signed-in person isn't in (or a channel's id) is a
    /// refusal (GraphRefusedException).</summary>
    public ChatSummary Chat(string chatId)
    {
        var chat = Read($"/chats/{chatId}", ReadScopes, ChatHeaders);
        return new ChatSummary((string?)chat["id"] ?? chatId, (string?)chat["topic"], (string?)chat["chatType"] ?? "", null);
    }

    /// <summary>The people in a chat.</summary>
    public IReadOnlyList<ChatMember> Members(string chatId)
    {
        var reply = Read($"/chats/{chatId}/members", ReadScopes);
        return (reply["value"] as JsonArray ?? []).Select(m => new ChatMember((string?)m?["userId"], (string?)m?["displayName"])
        {
            Email = (string?)m?["email"] is { Length: > 0 } email ? email : null,
            TenantId = (string?)m?["tenantId"],
        }).ToList();
    }

    // ---------------------------------------------------------------- post --people: finding or creating the chat

    /// <summary>Looking people up in the directory (post --people): the settings' lookup_scope, User.ReadBasic.All by
    /// default (the permission calendar-report's lookups use too, and its lookup_scope likewise).</summary>
    public string[] LookupScopes { get; } = [lookupScope is { Length: > 0 } scope ? scope : Config.DefaultLookupScope];

    /// <summary>What the lookup permission is for, and the command that asks for it (0.10.1).</summary>
    public static PermissionContext PeopleContext { get; } = new("teams-post")
    {
        Feature = "post --people: looking people up in the directory",
        ConsentCommand = "teams-post sign-in --people",
    };

    /// <summary>How many pages of /me/chats (50 chats each, with their members) post --people looks through.</summary>
    public const int ChatSearchPages = 100;

    private static string Quoted(string value) => Uri.EscapeDataString(value.Replace("'", "''", StringComparison.Ordinal));

    private const string UserFields = "$select=id,displayName,mail,userPrincipalName";

    private static IReadOnlyList<DirectoryUser> Users(JsonObject reply) =>
        (reply["value"] as JsonArray ?? []).Select(u => new DirectoryUser((string?)u?["id"] ?? "", (string?)u?["displayName"] ?? "",
            (string?)u?["mail"] is { Length: > 0 } mail ? mail : null, (string?)u?["userPrincipalName"])).Where(u => u.Id.Length > 0).ToList();

    /// <summary>The people in the directory this names exactly: an email address (mail or sign-in name), or a display
    /// name, matched whole and ignoring case. Empty when no one; several when the name is shared.
    /// <para>silent: never a browser to ask for the permission, whoever is at the console (from, 0.13.0).</para></summary>
    public IReadOnlyList<DirectoryUser> FindUsers(string who, bool silent = false)
    {
        var filter = who.Contains('@', StringComparison.Ordinal)
            ? $"mail eq '{Quoted(who)}' or userPrincipalName eq '{Quoted(who)}'"
            : $"displayName eq '{Quoted(who)}'";
        var found = Users(Read($"/users?$filter={filter}&{UserFields}&$top=20", LookupScopes, null, silent ? false : null));
        return found.Where(u => who.Contains('@', StringComparison.Ordinal)
                ? string.Equals(u.Mail, who, StringComparison.OrdinalIgnoreCase) || string.Equals(u.Upn, who, StringComparison.OrdinalIgnoreCase)
                : string.Equals(u.Name, who, StringComparison.OrdinalIgnoreCase))
            .ToList();
    }

    /// <summary>Up to five people whose display name starts with this, to suggest when a name matches no one.</summary>
    public IReadOnlyList<DirectoryUser> UsersStartingWith(string text) =>
        Users(Read($"/users?$filter=startswith(displayName,'{Quoted(text)}')&{UserFields}&$top=5", LookupScopes));

    /// <summary>Up to 50 people whose surname starts with this, never asking for the permission in a browser (from's
    /// close match, 0.13.0).</summary>
    public IReadOnlyList<DirectoryUser> UsersWithSurname(string surname) =>
        Users(Read($"/users?$filter=startswith(surname,'{Quoted(surname)}')&{UserFields}&$top=50", LookupScopes, null, false));

    /// <summary>The signed-in person's chats with their members' user ids, every page up to ChatSearchPages; complete
    /// is false when there were more. (Graph gives at most 25 members a chat this way, which can't hide an exact
    /// match: post --people names at most 20.)</summary>
    public (IReadOnlyList<(ChatSummary Chat, IReadOnlyList<string> MemberIds)> Chats, bool Complete) ChatsWithMembers()
    {
        var chats = new List<(ChatSummary, IReadOnlyList<string>)>();
        string? next = "/me/chats?$expand=members&$top=50";
        for (var page = 0; page < ChatSearchPages && !string.IsNullOrEmpty(next); page++)
        {
            var reply = Read(next, ReadScopes);
            next = (string?)reply["@odata.nextLink"];
            foreach (var item in reply["value"] as JsonArray ?? [])
            {
                var ids = (item?["members"] as JsonArray ?? []).Select(m => (string?)m?["userId"]).OfType<string>().ToList();
                chats.Add((new ChatSummary((string?)item?["id"] ?? "", (string?)item?["topic"], (string?)item?["chatType"] ?? "", null), ids));
            }
        }
        return (chats, string.IsNullOrEmpty(next));
    }

    /// <summary>When a chat's last message was sent; null if it has none.</summary>
    public DateTimeOffset? LastActivity(string chatId)
    {
        var chat = Read($"/chats/{chatId}?$expand=lastMessagePreview", ReadScopes, ChatHeaders);
        return chat["lastMessagePreview"] is JsonObject preview ? ChatMessage.Parse(preview).CreatedAt : null;
    }

    /// <summary>Creates a chat (oneOnOne or group) of the signed-in person and these people, every one an owner except
    /// a guest in the organisation, who must be a guest (Graph's rule); a topic only for a group chat. Sent once, as
    /// every write is (Chat.ReadWrite, which Graph accepts for creating a chat as well as Chat.Create). Returns its id.
    /// For a one-to-one chat that already exists, Graph returns that one rather than making another.</summary>
    public string CreateChat(string chatType, string? topic, string meId, IReadOnlyList<DirectoryUser> people)
    {
        var members = new JsonArray();
        foreach (var (id, guest) in people.Select(p => (p.Id, p.Guest)).Prepend((meId, false)))
            members.Add((JsonNode)new JsonObject
            {
                ["@odata.type"] = "#microsoft.graph.aadUserConversationMember",
                ["roles"] = new JsonArray(guest ? "guest" : "owner"),
                ["user@odata.bind"] = $"https://graph.microsoft.com/v1.0/users('{id}')",
            });
        var payload = new JsonObject { ["chatType"] = chatType };
        if (topic is not null)
            payload["topic"] = topic;
        payload["members"] = members;
        var reply = Write(HttpMethod.Post, "/chats", payload, EditScopes);
        return (string?)reply?["id"] is { Length: > 0 } created ? created
            : throw new DeliveryUnknownException("Teams accepted the new chat but didn't say its id.");
    }

    /// <summary>A Files.ReadWrite token, or FilesConsentException: checked before anything is uploaded, so a missing
    /// consent stops the run with nothing changed. A browser opens to ask only if someone's at the console, as for
    /// every other scope.</summary>
    public void RequireFiles()
    {
        try
        {
            Graph.TokenAsync(FileScopes).GetAwaiter().GetResult();
        }
        catch (SignInNeededException error)
        {
            // Which kind, and the fix (0.5.1): not consented (sign-in --files), needing an admin, or the sign-in itself.
            var why = Graph.Explain(error, FileScopes, FilesContext);
            throw new FilesConsentException(
                "Attaching a file needs the Files.ReadWrite permission (to upload it to your OneDrive and share it with the "
                + $"chat's members), and no sign-in holds it: {why?.Message ?? error.Message}.",
                error);
        }
    }

    /// <summary>The largest file sent in one request; a larger one goes through an upload session, in parts
    /// (background-tools-lib's DriveUpload since 0.10.3: the same code, moved there so claude-headless uploads the same
    /// way).</summary>
    public const long SimpleUploadBytes = DriveUpload.SimpleUploadBytes;

    /// <summary>Each part of an upload session: 5 MiB.</summary>
    public const int UploadPartBytes = DriveUpload.UploadPartBytes;

    /// <summary>How many times one part is sent before the upload is given up (and its session cancelled).</summary>
    public const int UploadPartTries = DriveUpload.UploadPartTries;

    /// <summary>The upload itself: the library's DriveUpload, with this tool's own requests (Send), so a refusal is a
    /// GraphRefusedException and a 5xx a DeliveryUnknownException as before. uploadHttp is for the upload session's
    /// pre-authenticated URL (no Authorization header); wait is the pause between a part's tries.</summary>
    private DriveUpload Uploader => uploader ??= new DriveUpload(Graph, FileScopes, uploadHttp, wait,
        (method, url, body, contentType, policy) => Send(method, url, body, contentType, policy, FileScopes));

    private DriveUpload? uploader;

    /// <summary>Uploads a file to the signed-in person's "Microsoft Teams Chat Files" folder (replacing one of the same
    /// name, so a run that stopped part-way can simply be run again), then reads what a reference attachment needs.
    /// Up to SimpleUploadBytes it's one PUT; a larger file goes through an upload session (DriveUpload).</summary>
    public DriveFile Upload(string name, string path)
    {
        var length = new FileInfo(path).Length;
        var id = Uploader.Upload(ItemPath(name), path, name);
        var item = Read($"/me/drive/items/{id}?$select=id,name,eTag,webDavUrl,size", FileScopes);
        var etag = (string?)item["eTag"] ?? "";
        var guid = GuidIn().Match(etag);
        if (!guid.Success)
            throw new InvalidOperationException($"The uploaded file's eTag ({etag}) has no GUID to attach it by.");
        var webDav = (string?)item["webDavUrl"] is { Length: > 0 } dav ? dav
            : throw new InvalidOperationException("OneDrive didn't give the uploaded file's webDavUrl.");
        return new DriveFile(id, (string?)item["name"] ?? name, guid.Value.ToLowerInvariant(), webDav, (long?)item["size"] ?? length);
    }

    private static string ItemPath(string name) => $"/me/drive/root:/{Uri.EscapeDataString(ChatFilesFolder)}/{Uri.EscapeDataString(name)}";

    [System.Text.RegularExpressions.GeneratedRegex("[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}")]
    private static partial System.Text.RegularExpressions.Regex GuidIn();

    /// <summary>Shares the file with these people by name, read-only and without an email (driveItem invite:
    /// requireSignIn, sendInvitation false, roles read): never a link that anyone, or the whole organisation, can open.
    /// Sent once, as every write is. Each person by their email address, or their user id when they have none (byId:
    /// by user id whenever they have one). Returns who it couldn't be shared with and why (a 207 says per person);
    /// empty if everyone. A refusal of the whole invite (Graph's 400 noResolvedUsers when someone's account is gone,
    /// say) is a GraphRefusedException with Graph's code.</summary>
    public IReadOnlyList<ShareRefusal> Share(string itemId, IReadOnlyList<ChatMember> people, bool byId = false)
    {
        var recipients = new JsonArray();
        foreach (var person in people)
            recipients.Add((JsonNode)(person.Email is { } email && !(byId && person.UserId is not null)
                ? new JsonObject { ["email"] = email }
                : new JsonObject { ["objectId"] = person.UserId }));
        var payload = new JsonObject
        {
            ["recipients"] = recipients,
            ["requireSignIn"] = true,
            ["sendInvitation"] = false,
            ["roles"] = new JsonArray("read"),
        };
        var reply = Write(HttpMethod.Post, $"/me/drive/items/{itemId}/invite", payload, FileScopes);
        var granted = reply?["value"] as JsonArray ?? [];
        var failed = new List<ShareRefusal>();
        for (var i = 0; i < people.Count; i++)
        {
            var permission = i < granted.Count ? granted[i] : null;
            if (permission is null || permission["error"] is JsonObject)
            {
                var code = (string?)permission?["error"]?["code"];
                failed.Add(new ShareRefusal(people[i], code, UsersUnresolved(code, (string?)permission?["error"]?["message"])));
            }
        }
        return failed;
    }

    /// <summary>A read: retried by M365Graph after a 429, a 5xx or a dropped connection; a 4xx is a
    /// GraphRefusedException, except a throttle that outlasted the tries, which is left as Graph's (Throttled, so held
    /// just after a wake).</summary>
    private JsonObject Read(string url, string[] scopes, IReadOnlyDictionary<string, string>? headers = null, bool? interactive = null)
    {
        try
        {
            return Graph.RequestAsync(url, HttpMethod.Get, null, scopes, headers, interactive).GetAwaiter().GetResult();
        }
        catch (GraphRequestException error) when ((int)error.Status is >= 400 and < 500 && !error.Throttled)
        {
            throw new GraphRefusedException((int)error.Status, error.Message, error.Code);
        }
    }

    /// <summary>Graph's error code and message in a reply's body ({"error":{"code":...,"message":...}}), or nulls.</summary>
    private static (string? Code, string? Message) Error(byte[] body)
    {
        try
        {
            var error = body.Length == 0 ? null : JsonNode.Parse(body)?["error"];
            return ((string?)error?["code"], (string?)error?["message"]);
        }
        catch (Exception error) when (error is JsonException or InvalidOperationException)
        {
            return (null, null);
        }
    }

    /// <summary>Whether a refusal says someone named couldn't be resolved (their account is gone, or disabled). Graph has
    /// said it two ways: code noResolvedUsers (Microsoft.Vroom's NoResolvedUsersVroomException, 2 Dec 2026), and code
    /// invalidRequest with the message "One or more users could not be resolved" (3 Dec 2026).</summary>
    public static bool UsersUnresolved(string? code, string? message) =>
        string.Equals(code, "noResolvedUsers", StringComparison.OrdinalIgnoreCase)
        || message?.Contains("could not be resolved", StringComparison.OrdinalIgnoreCase) == true;

    private JsonNode? Write(HttpMethod method, string url, JsonObject payload, string[] scopes)
        => Send(method, url, Encoding.UTF8.GetBytes(payload.ToJsonString()), "application/json", GraphRetryPolicy.Write, scopes);

    private JsonNode? Send(HttpMethod method, string url, byte[] body, string contentType, GraphRetryPolicy policy, string[] scopes)
    {
        GraphRawResponse reply;
        try
        {
            reply = Graph.SendRawAsync(method, url, body, contentType, policy, scopes).GetAwaiter().GetResult();
        }
        catch (GraphDeliveryUnknownException error)
        {
            throw new DeliveryUnknownException(error.Message, error);
        }
        var status = (int)reply.Status;
        var detail = Encoding.UTF8.GetString(reply.Body);
        if (detail.Length > 300)
            detail = detail[..300];
        if (status >= 500)
            throw new DeliveryUnknownException($"Teams said {status} to {method.Method} {url}: {detail} (not sent again: it may have been applied)");
        if (!reply.IsSuccess)
        {
            var (code, message) = Error(reply.Body);
            throw new GraphRefusedException(status, $"Teams refused {method.Method} {url} ({status}): {detail}", code,
                UsersUnresolved(code, null) || status == 400 && UsersUnresolved(code, message));
        }
        if (reply.Body.Length == 0)
            return null;
        try
        {
            return JsonNode.Parse(reply.Body);
        }
        catch (JsonException)
        {
            return null;
        }
    }
}
