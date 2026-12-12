using System.Net;
using System.Text;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using M365Graph;

namespace TeamsPost.Tests;

/// <summary>The machine's last wake, as the tests want it; no logon.</summary>
public sealed class FakeWakes(DateTime? wakeUtc) : WinBackground.IWakeSource
{
    public DateTime? LastWakeUtc() => wakeUtc;

    public DateTime? LogonUtc() => null;
}

/// <summary>A fake Teams behind a fake HTTP handler, so the real GraphClient (and its retry policy for writes) is
/// what's tested. It keeps each chat's messages, answers POST, PATCH and GET as Graph does, and can be told to lose
/// an answer, fail with a status, or store a message differently from how it was sent.</summary>
public sealed partial class FakeTeams : HttpMessageHandler
{
    public sealed class Message
    {
        public required string Id { get; init; }
        public required string Chat { get; init; }
        public required string Created { get; set; }
        public string From { get; set; } = "Test User";
        public string FromId { get; set; } = "user-test";
        public bool App { get; set; }
        public string MessageType { get; set; } = "message";
        public JsonArray Attachments { get; set; } = [];
        public string Html { get; set; } = "";
        public JsonArray Mentions { get; set; } = [];
        public bool Deleted { get; set; }

        /// <summary>A system event's detail, as Graph gives it (null for an ordinary message).</summary>
        public JsonObject? EventDetail { get; set; }
    }

    /// <summary>Each request's Prefer header (null when it sent none), beside Requests.</summary>
    public List<(string Method, string Url, string? Prefer)> Prefers { get; } = [];

    /// <summary>Whether Graph honours Prefer: include-unknown-enum-members. Without the header, or when it's ignored,
    /// a systemEventMessage comes back as unknownFutureValue, as Graph answers an evolvable enum.</summary>
    public bool HonourPrefer { get; set; } = true;

    private bool allMembers;

    private string TypeOf(Message m) => m.MessageType == "systemEventMessage" && !allMembers ? "unknownFutureValue" : m.MessageType;

    /// <summary>A system event in a chat (no sender, no body), with its detail.</summary>
    public Message Event(string chat, JsonObject? detail, string created = "2026-11-17T10:00:00.000Z", string messageType = "systemEventMessage")
    {
        var message = Add(chat, "");
        message.MessageType = messageType;
        message.EventDetail = detail;
        message.Created = created;
        return message;
    }

    public List<Message> Messages { get; } = [];
    public List<(string Method, string Url, string? Body)> Requests { get; } = [];
    public List<IReadOnlyList<string>> Scopes { get; } = [];
    private long nextId = 1763370000000;

    /// <summary>The next write is applied, then its answer is lost (a dropped connection).</summary>
    public bool LoseNextWrite { get; set; }

    /// <summary>The next write is applied, then the request times out before the answer comes.</summary>
    public bool TimeOutNextWrite { get; set; }

    /// <summary>The next GET gets this status (Graph having a bad moment), and nothing is read.</summary>
    public HttpStatusCode? FailNextRead { get; set; }

    /// <summary>The next this many GETs of a chat's messages are throttled (429 with a Retry-After).</summary>
    public int ThrottleReads { get; set; }

    /// <summary>The next write gets this status, and isn't applied.</summary>
    public HttpStatusCode? FailNextWrite { get; set; }

    /// <summary>The next write is applied, but answered with this status (a 5xx after the work was done).</summary>
    public HttpStatusCode? AppliedButAnswered { get; set; }

    /// <summary>GETs of a single message answer 404 this many times first.</summary>
    public int NotFoundFirst { get; set; }

    /// <summary>Changes the HTML as Teams stores it.</summary>
    public Func<string, string> Store { get; set; } = html => html;

    /// <summary>Drops the mentions as Teams stores them.</summary>
    public bool DropMentions { get; set; }

    [GeneratedRegex(@"^/v1\.0/chats/([^/]+)/messages(?:/(\d+))?$")]
    private static partial Regex Route();

    public GraphClient Client() => new(new GraphClientOptions { Log = _ => { } }, this,
        token: (scopes, _) =>
        {
            Scopes.Add(scopes);
            if (RefuseFiles && scopes.Contains("Files.ReadWrite"))
                throw new SignInNeededException("Files.ReadWrite isn't consented for this sign-in (AADSTS65001). (fake)",
                    PermissionProblems.FromMsal("invalid_grant", "ConsentRequired", "AADSTS65001", ["Files.ReadWrite"], new PermissionContext("x")));
            if (scopes.FirstOrDefault(Unconsented.Contains) is { } refused)
                throw new SignInNeededException($"{refused} isn't consented for this sign-in (AADSTS65001). At a console, run: teams-post sign-in",
                    PermissionProblems.FromMsal("invalid_grant", "ConsentRequired", "AADSTS65001", [refused], new PermissionContext("x")));
            return Task.FromResult("token");
        },
        delay: (_, _) => Task.CompletedTask);

    public const string MeId = "me-id";
    public const string MeName = "Me Example";

    public sealed class Chat
    {
        public required string Id { get; init; }
        public string Type { get; init; } = "group";
        public string? Topic { get; init; }
        public List<(string Id, string Name)> Members { get; init; } = [];
    }

    public Dictionary<string, Chat> Chats { get; } = [];

    /// <summary>How many chats /me/chats gives per page.</summary>
    public int ChatPageSize { get; set; } = 50;

    /// <summary>How many messages a chat's message list gives per page at most (fewer when $top asks for fewer), with
    /// an @odata.nextLink when there are more.</summary>
    public int MessagePageSize { get; set; } = 50;

    /// <summary>Drops a reply's quote (its attachments) as Teams stores it.</summary>
    public bool DropAttachments { get; set; }

    /// <summary>Drops just the attachment of this name as Teams stores the message.</summary>
    public string? DropAttachmentNamed { get; set; }

    public Chat AddChat(string id, string type = "group", string? topic = null, params (string Id, string Name)[] others)
    {
        var chat = new Chat { Id = id, Type = type, Topic = topic, Members = [(MeId, MeName), .. others] };
        Chats[id] = chat;
        return chat;
    }

    /// <summary>A message from someone (or from me, with MeId), at a time.</summary>
    public Message Say(string chat, (string Id, string Name) from, string html, string created, JsonArray? mentions = null)
    {
        var message = Add(chat, html, mentions);
        message.From = from.Name;
        message.FromId = from.Id;
        message.Created = created;
        return message;
    }

    public static JsonArray MentionOf(string userId, string name) =>
        [new JsonObject { ["id"] = 0, ["mentionText"] = name, ["mentioned"] = new JsonObject { ["user"] = new JsonObject { ["id"] = userId, ["displayName"] = name } } }];

    public Message Add(string chat, string html, JsonArray? mentions = null)
    {
        var message = new Message { Id = (nextId++).ToString(System.Globalization.CultureInfo.InvariantCulture), Chat = chat,
            Created = "2026-11-17T10:00:00.000Z", Html = html, Mentions = mentions ?? [] };
        Messages.Add(message);
        return message;
    }

    private static HttpResponseMessage Json(HttpStatusCode status, JsonNode? body) =>
        new(status) { Content = new StringContent(body?.ToJsonString() ?? "", Encoding.UTF8, "application/json") };

    private JsonObject ToJson(Message m) => new()
    {
        ["id"] = m.Id,
        ["createdDateTime"] = m.Created,
        ["deletedDateTime"] = m.Deleted ? "2026-11-17T11:00:00Z" : null,
        ["chatId"] = m.Chat,
        ["messageType"] = TypeOf(m),
        ["from"] = From(m),
        ["eventDetail"] = m.EventDetail?.DeepClone(),
        ["attachments"] = m.Attachments.DeepClone(),
        ["body"] = new JsonObject { ["contentType"] = "html", ["content"] = m.Html },
        ["mentions"] = m.Mentions.DeepClone(),
    };

    private static JsonObject? From(Message m) =>
        m.MessageType != "message" ? null
        : m.App ? new JsonObject { ["application"] = new JsonObject { ["id"] = m.FromId, ["displayName"] = m.From }, ["device"] = null, ["user"] = null }
        : new JsonObject
        {
            ["application"] = null,
            ["device"] = null,
            ["user"] = new JsonObject
            {
                ["@odata.type"] = "#microsoft.graph.teamworkUserIdentity", ["id"] = m.FromId, ["displayName"] = m.From,
                ["userIdentityType"] = "aadUser", ["tenantId"] = "tenant-id",
            },
        };

    private IEnumerable<Message> Newest(string chat) =>
        Messages.Select((m, i) => (m, i)).Where(x => x.m.Chat == chat)
            .OrderByDescending(x => x.m.Created, StringComparer.Ordinal).ThenByDescending(x => x.i).Select(x => x.m);

    private HttpResponseMessage? Other(HttpRequestMessage request, string path, string query)
    {
        if (request.Method != HttpMethod.Get)
            return null;
        if (path == "/v1.0/me")
            return Json(HttpStatusCode.OK, new JsonObject { ["id"] = MeId, ["displayName"] = MeName });
        if (path == "/v1.0/me/chats")
        {
            var skip = Regex.Match(query, @"\$skiptoken=(\d+)") is { Success: true } s ? int.Parse(s.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture) : 0;
            var ordered = Chats.Values.Select(c => (c, last: Newest(c.Id).FirstOrDefault()))
                .OrderByDescending(x => x.last?.Created ?? "", StringComparer.Ordinal).ToList();
            var page = new JsonArray();
            foreach (var (c, last) in ordered.Skip(skip).Take(ChatPageSize))
                page.Add((JsonNode)new JsonObject
                {
                    ["id"] = c.Id, ["topic"] = c.Topic, ["chatType"] = c.Type,
                    ["lastMessagePreview"] = last is null ? null : new JsonObject
                    {
                        ["id"] = last.Id, ["createdDateTime"] = last.Created, ["isDeleted"] = last.Deleted, ["messageType"] = TypeOf(last),
                        ["body"] = new JsonObject { ["contentType"] = "html", ["content"] = last.Html }, ["from"] = From(last),
                        ["eventDetail"] = last.EventDetail?.DeepClone(),
                    },
                });
            var withMembers = query.Contains("$expand=members", StringComparison.Ordinal);
            if (withMembers)
                foreach (var (item, (c, _)) in page.Zip(ordered.Skip(skip).Take(ChatPageSize)))
                {
                    item!["members"] = MembersOf(c);
                    item.AsObject().Remove("lastMessagePreview");   // only what was asked for
                }
            var reply = new JsonObject { ["value"] = page };
            if (skip + ChatPageSize < ordered.Count)
                reply["@odata.nextLink"] = $"https://graph.microsoft.com/v1.0/me/chats?{(withMembers ? "$expand=members&" : "")}$top=50&$skiptoken={skip + ChatPageSize}";
            return Json(HttpStatusCode.OK, reply);
        }
        if (path == "/v1.0/users")
            return Json(HttpStatusCode.OK, new JsonObject { ["value"] = new JsonArray([.. Lookup(query).Select(u => (JsonNode)new JsonObject
            {
                ["id"] = u.Id, ["displayName"] = u.Name, ["mail"] = u.Mail, ["userPrincipalName"] = u.Upn,
            })]) });
        var chat = ChatRoute().Match(path);
        if (!chat.Success)
            return null;
        if (!Chats.TryGetValue(chat.Groups[1].Value, out var found))
            return Json(HttpStatusCode.NotFound, new JsonObject { ["error"] = "no chat (fake)" });
        if (!chat.Groups[2].Success)
        {
            var summary = new JsonObject { ["id"] = found.Id, ["topic"] = found.Topic, ["chatType"] = found.Type };
            if (query.Contains("$expand=lastMessagePreview", StringComparison.Ordinal))
                summary["lastMessagePreview"] = Newest(found.Id).FirstOrDefault() is { } last
                    ? new JsonObject { ["id"] = last.Id, ["createdDateTime"] = last.Created, ["messageType"] = TypeOf(last) }
                    : null;
            return Json(HttpStatusCode.OK, summary);
        }
        return Json(HttpStatusCode.OK, new JsonObject { ["value"] = MembersOf(found) });
    }

    private JsonArray MembersOf(Chat chat)
    {
        var members = new JsonArray();
        foreach (var (id, name) in chat.Members)
            members.Add((JsonNode)new JsonObject
            {
                ["@odata.type"] = "#microsoft.graph.aadUserConversationMember",
                ["userId"] = id, ["displayName"] = name, ["email"] = EmailOf(name),
                ["tenantId"] = Outsiders.Contains(id) ? "other-tenant" : "tenant-id",
            });
        return members;
    }

    // ---------------------------------------------------------------- the directory and new chats, for post --people

    /// <summary>The organisation's directory: each person's id, name, email and sign-in name (a guest's has #EXT#).</summary>
    public List<(string Id, string Name, string? Mail, string? Upn)> Directory { get; } = [];

    /// <summary>A person in the directory, with the email EmailOf gives (as their chat membership says).</summary>
    public void Person((string Id, string Name) who, bool guest = false) =>
        Directory.Add((who.Id, who.Name, EmailOf(who.Name),
            guest ? EmailOf(who.Name).Replace('@', '_') + "#EXT#@example.onmicrosoft.com" : EmailOf(who.Name)));

    [GeneratedRegex(@"'((?:[^']|'')*)'")]
    private static partial Regex Literal();

    /// <summary>/users?$filter=..., as Graph answers the three filters post --people sends and from's surname one (eq
    /// ignores case; a surname is the name's last word).</summary>
    private IEnumerable<(string Id, string Name, string? Mail, string? Upn)> Lookup(string query)
    {
        var value = Literal().Match(query).Groups[1].Value.Replace("''", "'", StringComparison.Ordinal);
        if (query.Contains("startswith(surname,", StringComparison.Ordinal))
            return Directory.Where(u => u.Name.Split(' ')[^1].StartsWith(value, StringComparison.OrdinalIgnoreCase)).Take(50);
        if (query.Contains("startswith(displayName,", StringComparison.Ordinal))
            return Directory.Where(u => u.Name.StartsWith(value, StringComparison.OrdinalIgnoreCase)).Take(5);
        if (query.Contains("displayName eq", StringComparison.Ordinal))
            return Directory.Where(u => string.Equals(u.Name, value, StringComparison.OrdinalIgnoreCase));
        return Directory.Where(u => string.Equals(u.Mail, value, StringComparison.OrdinalIgnoreCase) || string.Equals(u.Upn, value, StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>Each POST /chats body, in order.</summary>
    public List<JsonNode> CreatedChats { get; } = [];

    /// <summary>POST /chats is refused with this status.</summary>
    public HttpStatusCode? RefuseCreateChat { get; set; }

    /// <summary>POST /chats creates the chat, then its answer is lost.</summary>
    public bool LoseCreateChat { get; set; }

    private HttpResponseMessage CreateChat(string body)
    {
        var request = JsonNode.Parse(body)!;
        CreatedChats.Add(request);
        if (RefuseCreateChat is { } refused)
            return Json(refused, new JsonObject { ["error"] = new JsonObject { ["code"] = "Forbidden", ["message"] = "can't create chats (fake)" } });
        var ids = request["members"]!.AsArray().Select(m => Regex.Match((string)m!["user@odata.bind"]!, @"users\('([^']+)'\)").Groups[1].Value).ToList();
        var others = ids.Where(id => id != MeId).Select(id => (id, Directory.FirstOrDefault(u => u.Id == id).Name ?? id)).ToArray();
        var type = (string)request["chatType"]!;
        var id = type == "oneOnOne" ? $"19:{MeId}_{others[0].id}@unq.gbl.spaces" : $"19:created{CreatedChats.Count}@thread.v2";
        AddChat(id, type, (string?)request["topic"], others);
        if (LoseCreateChat)
            throw new IOException("connection reset (fake)");
        return Json(HttpStatusCode.Created, new JsonObject { ["id"] = id, ["chatType"] = type, ["topic"] = request["topic"]?.DeepClone() });
    }

    [GeneratedRegex(@"^/v1\.0/chats/([^/]+)(/members)?$")]
    private static partial Regex ChatRoute();

    protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancel)
    {
        var uri = request.RequestUri!;
        if (uri.Host == UploadHost)
        {
            Requests.Add((request.Method.Method, uri.AbsoluteUri, null));
            return await UploadSession(request, cancel);
        }
        var body = request.Content is null ? null : await request.Content.ReadAsStringAsync(cancel);
        Requests.Add((request.Method.Method, Uri.UnescapeDataString(uri.PathAndQuery), body));
        var prefer = request.Headers.TryGetValues("Prefer", out var values) ? string.Join(", ", values) : null;
        Prefers.Add((request.Method.Method, Uri.UnescapeDataString(uri.PathAndQuery), prefer));
        allMembers = HonourPrefer && prefer?.Contains("include-unknown-enum-members", StringComparison.OrdinalIgnoreCase) == true;
        if (Drive(request, Uri.UnescapeDataString(uri.AbsolutePath), body) is { } drive)
            return drive;
        if (request.Method == HttpMethod.Post && uri.AbsolutePath == "/v1.0/chats")
            return CreateChat(body!);
        if (Other(request, Uri.UnescapeDataString(uri.AbsolutePath), Uri.UnescapeDataString(uri.Query)) is { } other)
            return other;
        var route = Route().Match(Uri.UnescapeDataString(uri.AbsolutePath));
        if (!route.Success)
            return Json(HttpStatusCode.NotFound, new JsonObject { ["error"] = "no route (fake)" });
        var chat = route.Groups[1].Value;
        var id = route.Groups[2].Success ? route.Groups[2].Value : null;

        if (request.Method == HttpMethod.Get)
        {
            if (ThrottleReads > 0)
            {
                ThrottleReads--;
                var throttled = Json(HttpStatusCode.TooManyRequests, new JsonObject { ["error"] = new JsonObject { ["code"] = "TooManyRequests", ["message"] = "throttled (fake)" } });
                throttled.Headers.RetryAfter = new System.Net.Http.Headers.RetryConditionHeaderValue(TimeSpan.FromSeconds(1));
                return throttled;
            }
            if (FailNextRead is { } failRead)
            {
                FailNextRead = null;
                return Json(failRead, new JsonObject { ["error"] = "unavailable (fake)" });
            }
            if (id is null)
            {
                var top = int.Parse(Regex.Match(uri.Query, @"\$top=(\d+)").Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture);
                var skip = Regex.Match(uri.Query, @"\$skiptoken=(\d+)") is { Success: true } s ? int.Parse(s.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture) : 0;
                var size = Math.Min(top, MessagePageSize);
                var all = Newest(chat).ToList();
                var list = new JsonArray();
                foreach (var m in all.Skip(skip).Take(size))
                    list.Add((JsonNode)ToJson(m));
                var page = new JsonObject { ["value"] = list };
                if (skip + size < all.Count)
                    page["@odata.nextLink"] = $"https://graph.microsoft.com/v1.0/chats/{chat}/messages?$top={top}&$orderby=createdDateTime%20desc&$skiptoken={skip + size}";
                return Json(HttpStatusCode.OK, page);
            }
            if (NotFoundFirst > 0)
            {
                NotFoundFirst--;
                return Json(HttpStatusCode.NotFound, new JsonObject { ["error"] = "not yet (fake)" });
            }
            var found = Messages.FirstOrDefault(m => m.Chat == chat && m.Id == id);
            return found is null ? Json(HttpStatusCode.NotFound, new JsonObject { ["error"] = "no message (fake)" }) : Json(HttpStatusCode.OK, ToJson(found));
        }

        if (FailNextWrite is { } fail)
        {
            FailNextWrite = null;
            return Json(fail, new JsonObject { ["error"] = "refused (fake)" });
        }
        var payload = JsonNode.Parse(body!)!;
        Message target;
        HttpResponseMessage answer;
        if (request.Method == HttpMethod.Post && id is null)
        {
            target = Add(chat, "");
            target.From = MeName;
            target.FromId = MeId;
            answer = Json(HttpStatusCode.Created, null);
        }
        else if (request.Method == HttpMethod.Patch && id is not null)
        {
            target = Messages.FirstOrDefault(m => m.Chat == chat && m.Id == id)
                ?? throw new InvalidOperationException("PATCH of a message that isn't there (fake)");
            answer = new HttpResponseMessage(HttpStatusCode.NoContent);
        }
        else
            return Json(HttpStatusCode.MethodNotAllowed, null);

        target.Html = Store((string)payload["body"]!["content"]!);
        target.Mentions = DropMentions || payload["mentions"] is not JsonArray mentions ? [] : (JsonArray)mentions.DeepClone();
        target.Attachments = DropAttachments || payload["attachments"] is not JsonArray attachments ? []
            : new JsonArray([.. attachments.Where(a => DropAttachmentNamed is null || (string?)a!["name"] != DropAttachmentNamed).Select(a => a!.DeepClone())]);
        if (answer.StatusCode == HttpStatusCode.Created)
            answer = Json(HttpStatusCode.Created, ToJson(target));
        if (LoseNextWrite)
        {
            LoseNextWrite = false;
            throw new IOException("connection reset (fake)");
        }
        if (TimeOutNextWrite)
        {
            TimeOutNextWrite = false;
            throw new TaskCanceledException("timed out (fake)", new TimeoutException("the answer never came (fake)"));
        }
        if (AppliedButAnswered is { } status)
        {
            AppliedButAnswered = null;
            return Json(status, new JsonObject { ["error"] = "gateway (fake)" });
        }
        return answer;
    }

    public int Writes => Requests.Count(r => r.Method is "POST" or "PATCH" or "PUT");

    // ---------------------------------------------------------------- OneDrive, for post --attach

    /// <summary>The signed-in person's sign-in doesn't hold Files.ReadWrite (never consented, or refused).</summary>
    public bool RefuseFiles { get; set; }

    /// <summary>Permissions the sign-in doesn't hold: a token asked for any of them is refused with AADSTS65001, as
    /// User.ReadBasic.All was where it needs an admin (8 Dec 2026).</summary>
    public HashSet<string> Unconsented { get; } = [];

    /// <summary>Members (by user id) whose home tenant isn't the signed-in person's.</summary>
    public HashSet<string> Outsiders { get; } = [];

    /// <summary>Emails the invite gives an error for (a 207).</summary>
    public HashSet<string> ShareFails { get; } = [];

    /// <summary>Emails or user ids Graph can't resolve (an account that's gone): an invite naming any of them is refused
    /// whole with 400 noResolvedUsers, or (UnresolvableAs207) answered 207 with that error for each of them.</summary>
    public HashSet<string> Unresolvable { get; } = [];

    public bool UnresolvableAs207 { get; set; }

    /// <summary>How Graph says it can't resolve someone: false, 2 Dec 2026's code noResolvedUsers (Vroom's exception);
    /// true, 3 Dec 2026's code invalidRequest with "One or more users could not be resolved".</summary>
    public bool UnresolvedAsInvalidRequest { get; set; }

    private JsonObject UnresolvedError() => UnresolvedAsInvalidRequest
        ? new JsonObject { ["code"] = "invalidRequest", ["message"] = "One or more users could not be resolved", ["innerError"] = new JsonObject { ["code"] = "invalidRequest" } }
        : new JsonObject { ["code"] = "noResolvedUsers", ["message"] = "Exception of type 'Microsoft.Vroom.Exceptions.NoResolvedUsersVroomException' was thrown." };

    /// <summary>Every invite is refused with this status and error code.</summary>
    public (HttpStatusCode Status, string Code)? InviteRefusal { get; set; }

    /// <summary>Who each file was actually shared with: its item id and the recipient's email or user id.</summary>
    public List<(string Item, string Who)> Shared { get; } = [];

    /// <summary>Called as each invite arrives, before it's answered (to change ShareFails part-way through).</summary>
    public Action? BeforeInvite { get; set; }

    /// <summary>File names whose upload OneDrive refuses (a 403).</summary>
    public HashSet<string> UploadRefused { get; } = [];

    /// <summary>Files in the signed-in person's OneDrive, by item id: their path and content.</summary>
    public Dictionary<string, (string Path, byte[] Content)> Files { get; } = [];

    /// <summary>Each invite's item id and body.</summary>
    public List<(string Item, JsonNode Body)> Invites { get; } = [];

    public static string EmailOf(string name) => name.ToLowerInvariant().Replace(' ', '.') + "@example.com";

    public static string GuidOf(string itemId) => $"{int.Parse(itemId[5..], System.Globalization.CultureInfo.InvariantCulture):D8}-AAAA-BBBB-CCCC-0123456789AB";

    [GeneratedRegex(@"^/v1\.0/me/drive/root:/(.+):/content$")]
    private static partial Regex UploadRoute();

    [GeneratedRegex(@"^/v1\.0/me/drive/root:/(.+):/createUploadSession$")]
    private static partial Regex SessionRoute();

    // ---------------------------------------------------------------- upload sessions, for a file over 4 MB

    /// <summary>Where the fake's upload sessions live: not Graph's host, as OneDrive's aren't.</summary>
    public const string UploadHost = "upload.example-my.sharepoint.com";

    public sealed class Session
    {
        public required string Path { get; init; }
        public required string Url { get; init; }
        public JsonNode? Request { get; init; }
        public List<byte> Received { get; } = [];
        public bool Cancelled { get; set; }
        public bool Finished { get; set; }
    }

    /// <summary>Every upload session created, in order.</summary>
    public List<Session> Sessions { get; } = [];

    /// <summary>Each request to an upload session's URL: method, Content-Range, length, and whether it carried an
    /// Authorization header (it never should).</summary>
    public List<(string Method, string Url, string? Range, long? Length, bool Authorised)> UploadRequests { get; } = [];

    /// <summary>The next this many parts are answered with PartFailure, and not kept.</summary>
    public int FailParts { get; set; }

    public HttpStatusCode PartFailure { get; set; } = HttpStatusCode.ServiceUnavailable;

    /// <summary>The next part is kept, then its answer is lost (a dropped connection).</summary>
    public bool LoseNextPart { get; set; }

    private async Task<HttpResponseMessage> UploadSession(HttpRequestMessage request, CancellationToken cancel)
    {
        var url = request.RequestUri!.AbsoluteUri;
        var range = request.Content?.Headers.ContentRange;
        var content = request.Content is null ? null : await request.Content.ReadAsByteArrayAsync(cancel);
        UploadRequests.Add((request.Method.Method, url, range?.ToString(), request.Content?.Headers.ContentLength,
            request.Headers.Authorization is not null));
        var session = Sessions.FirstOrDefault(s => s.Url == url);
        if (session is null || session.Cancelled || session.Finished)
            return Json(HttpStatusCode.NotFound, new JsonObject { ["error"] = new JsonObject { ["code"] = "itemNotFound", ["message"] = "no session (fake)" } });
        JsonObject Expected() => new() { ["nextExpectedRanges"] = new JsonArray($"{session.Received.Count}-") };
        if (request.Method == HttpMethod.Get)
            return Json(HttpStatusCode.OK, Expected());
        if (request.Method == HttpMethod.Delete)
        {
            session.Cancelled = true;
            return new HttpResponseMessage(HttpStatusCode.NoContent);
        }
        if (request.Method != HttpMethod.Put || range is not { From: { } from, To: { } to, Length: { } total } || content is null)
            return Json(HttpStatusCode.BadRequest, new JsonObject { ["error"] = "a part needs a Content-Range (fake)" });
        if (request.Headers.Authorization is not null)
            return Json(HttpStatusCode.Unauthorized, new JsonObject { ["error"] = "an upload URL takes no Authorization header (fake)" });
        if (FailParts > 0)
        {
            FailParts--;
            return Json(PartFailure, new JsonObject { ["error"] = new JsonObject { ["code"] = "serviceNotAvailable", ["message"] = "part failed (fake)" } });
        }
        if (from != session.Received.Count || to - from + 1 != content.Length)
            return Json(HttpStatusCode.RequestedRangeNotSatisfiable, new JsonObject { ["error"] = "range not expected (fake)" });
        session.Received.AddRange(content);
        HttpResponseMessage answer;
        if (session.Received.Count == total)
        {
            session.Finished = true;
            var id = Files.FirstOrDefault(f => f.Value.Path == session.Path).Key ?? $"item-{Files.Count + 1}";
            Files[id] = (session.Path, session.Received.ToArray());
            answer = Json(HttpStatusCode.Created, new JsonObject { ["id"] = id, ["name"] = session.Path[(session.Path.LastIndexOf('/') + 1)..], ["size"] = total });
        }
        else
            answer = Json(HttpStatusCode.Accepted, Expected());
        if (LoseNextPart)
        {
            LoseNextPart = false;
            throw new IOException("connection reset (fake)");
        }
        return answer;
    }

    [GeneratedRegex(@"^/v1\.0/me/drive/items/([^/]+)(/invite)?$")]
    private static partial Regex ItemRoute();

    private HttpResponseMessage? Drive(HttpRequestMessage request, string path, string? body)
    {
        if (UploadRoute().Match(path) is { Success: true } upload && request.Method == HttpMethod.Put)
        {
            var at = upload.Groups[1].Value;
            if (UploadRefused.Contains(at[(at.LastIndexOf('/') + 1)..]))
                return Json(HttpStatusCode.Forbidden, new JsonObject { ["error"] = "upload refused (fake)" });
            var id =Files.FirstOrDefault(f => f.Value.Path == at).Key ?? $"item-{Files.Count + 1}";
            Files[id] = (at, request.Content!.ReadAsByteArrayAsync().GetAwaiter().GetResult());
            return Json(HttpStatusCode.Created, new JsonObject { ["id"] = id, ["name"] = at[(at.LastIndexOf('/') + 1)..] });
        }
        if (SessionRoute().Match(path) is { Success: true } create && request.Method == HttpMethod.Post)
        {
            var at = create.Groups[1].Value;
            if (UploadRefused.Contains(at[(at.LastIndexOf('/') + 1)..]))
                return Json(HttpStatusCode.Forbidden, new JsonObject { ["error"] = "upload refused (fake)" });
            var session = new Session { Path = at, Url = $"https://{UploadHost}/session/{Sessions.Count + 1}?tempauth=fake", Request = JsonNode.Parse(body!) };
            Sessions.Add(session);
            return Json(HttpStatusCode.OK, new JsonObject
            {
                ["uploadUrl"] = session.Url, ["expirationDateTime"] = "2026-11-18T10:30:00Z", ["nextExpectedRanges"] = new JsonArray("0-"),
            });
        }
        if (ItemRoute().Match(path) is not { Success: true } item)
            return null;
        var itemId = item.Groups[1].Value;
        if (!Files.TryGetValue(itemId, out var file))
            return Json(HttpStatusCode.NotFound, new JsonObject { ["error"] = "no item (fake)" });
        if (request.Method == HttpMethod.Get && !item.Groups[2].Success)
            return Json(HttpStatusCode.OK, new JsonObject
            {
                ["id"] = itemId,
                ["name"] = file.Path[(file.Path.LastIndexOf('/') + 1)..],
                ["eTag"] = $"\"{{{GuidOf(itemId)}}},1\"",
                ["webDavUrl"] = "https://example-my.sharepoint.com/personal/me_example_com/Documents/" + file.Path,
                ["size"] = file.Content.Length,
            });
        if (request.Method == HttpMethod.Post && item.Groups[2].Success)
        {
            BeforeInvite?.Invoke();
            var invite = JsonNode.Parse(body!)!;
            Invites.Add((itemId, invite));
            if (InviteRefusal is { } refusal)
                return Json(refusal.Status, new JsonObject { ["error"] = new JsonObject { ["code"] = refusal.Code, ["message"] = "refused (fake)" } });
            var keys = invite["recipients"]!.AsArray().Select(r => (string?)r!["email"] ?? (string?)r!["objectId"] ?? "").ToList();
            // Graph refuses the whole invite when it can't resolve anyone in it, as it did on 2 Dec 2026
            if (!UnresolvableAs207 && keys.Any(Unresolvable.Contains))
                return Json(HttpStatusCode.BadRequest, new JsonObject { ["error"] = UnresolvedError() });
            var value = new JsonArray();
            var partial = false;
            foreach (var key in keys)
            {
                var permission = new JsonObject { ["id"] = $"perm-{value.Count}", ["roles"] = new JsonArray("read"),
                    ["invitation"] = new JsonObject { ["email"] = key, ["signInRequired"] = true } };
                if (ShareFails.Contains(key) || Unresolvable.Contains(key))
                {
                    permission["error"] = Unresolvable.Contains(key)
                        ? UnresolvedError()
                        : new JsonObject { ["code"] = "notAllowed", ["message"] = "not allowed (fake)" };
                    partial = true;
                }
                else
                    Shared.Add((itemId, key));
                value.Add((JsonNode)permission);
            }
            return Json(partial ? HttpStatusCode.MultiStatus : HttpStatusCode.OK, new JsonObject { ["value"] = value });
        }
        return Json(HttpStatusCode.MethodNotAllowed, null);
    }
}

/// <summary>A temporary folder with settings, a message file and a fake Teams; runs the command line against them.</summary>
public sealed class Env : IDisposable
{
    public const string General = "19:general00000000000000000000000@thread.v2";
    public const string Marketing = "19:marketing000000000000000000000@thread.v2";

    public const string Settings =
        "login_hint = \"me@example.com\"\nstate_file = \"posts.json\"\nlog_file = \"teams-post.log\"\n\n"
        + "[target.marketing]\nchat = \"" + Marketing + "\"\n\n"
        + "[target.general]\nchat = \"" + General + "\"\nmention = \"everyone\"\n";

    public const string Message =
        "---\ndate: 2026-11-16\nleft-out: [press]\n---\nFrom 16/11:\n- **Offer** - PCW promo to 30/11\n  - alt-net too\n- Strapi go-live 24/11\n\n";

    public Env(string settings = Settings)
    {
        Folder = TestTemp.NewFolder("env");
        ConfigPath = Combine("config.toml");
        System.IO.File.WriteAllText(ConfigPath, settings, new UTF8Encoding(false));
        MessageFile = Combine("2026-11-16.md");
        System.IO.File.WriteAllText(MessageFile, Message, new UTF8Encoding(false));
        // The outbound guard's kit tier, as the kit (or `teams-post config`) puts it beside the settings: without it
        // every send is held.
        System.IO.File.WriteAllText(Combine("outbound-guard-kit.toml"), BackgroundTools.Outbound.OutboundGuard.KitTierText, new UTF8Encoding(false));
    }

    public string Folder { get; }
    public string ConfigPath { get; }
    public string MessageFile { get; }
    public FakeTeams Teams { get; } = new();
    public StringWriter Out { get; private set; } = new();
    public StringWriter Err { get; private set; } = new();
    public List<TimeSpan> Waits { get; } = [];
    public List<string> SignIns { get; } = [];

    public string Combine(params string[] parts) => Path.Combine([Folder, .. parts]);

    public string? Variable(string name) => name switch
    {
        "APPDATA" => Combine("appdata"),
        "LOCALAPPDATA" => Combine("local"),
        "USERPROFILE" => Folder,
        _ => null,
    };

    public int Run(params string[] args)
    {
        Out = new StringWriter();
        Err = new StringWriter();
        var client = Teams.Client();
        return Cli.Run(["--config", ConfigPath, .. args], new CliHost
        {
            Out = Out,
            Err = Err,
            Env = Variable,
            Graph = _ => client,
            UploadHttp = () => new HttpClient(Teams, disposeHandler: false),
            SignIn = _ => SignIns.Add("sign-in"),
            SignInFiles = _ => SignIns.Add("sign-in --files"),
            SignInPeople = config => SignIns.Add($"sign-in --people ({config.LookupScope})"),
            PeoplePermission = _ => null,
            Now = () => new DateTimeOffset(2026, 11, 17, 10, 30, 0, TimeSpan.Zero),
            Wait = Waits.Add,
            RunLock = (_, _) => new Nothing(),
            FilesPermission = _ => null,
            SettleWith = Quiet,
        });
    }

    /// <summary>No wake or logon known: a failure is never held, whatever the machine running the tests did a
    /// moment ago (a CI runner has often only just logged on).</summary>
    public static readonly WinBackground.SettleOptions Quiet = new()
    {
        Settling = new WinBackground.Settling(new FakeWakes(null), cacheFor: TimeSpan.Zero),
        Delay = (_, _) => throw new InvalidOperationException("a test waited for real"),
    };

    public List<PostRecord> Records => new PostStore(Combine("posts.json")).Load();

    private sealed class Nothing : IDisposable
    {
        public void Dispose()
        {
        }
    }

    public void Dispose() => TestTemp.Delete(Folder);
}
