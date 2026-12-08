using M365Graph;

namespace TeamsPost;

/// <summary>post --people: a file posted to named people, in the chat that already has exactly them and the signed-in
/// person in it, or in a new one created as part of the send.</summary>
public static partial class Commands
{
    /// <summary>The most people one post --people names (Graph lists at most 25 members of each chat when searching).</summary>
    public const int MaxPeople = 20;

    /// <summary>post --people: each person looked up in the directory (an email address, or a display name matched
    /// whole, ignoring case); anyone unknown, named ambiguously, or outside the organisation without --external is
    /// refused before anything is sent. Then the chat whose members are exactly the signed-in person and them
    /// (one-to-one for one person, a group chat for several; never a meeting chat, never a chat with anyone else in
    /// it; the most recently active when there are several) is posted into as post --chat does; when there's none, a
    /// new one is created, but only with --yes, and only after every other check has passed and every file is
    /// shared. Recorded as post --chat is (target "(chat)", the chat's id), so the same file isn't sent twice and edit
    /// works from it.</summary>
    public static int PostToPeople(Session session, IReadOnlyList<string> people, string? topic, string file, AttachRequest? attach,
        bool external, bool yes, bool again)
    {
        // The files first, so a post that can't go looks no one up (SendInChat checks them again, with the rest).
        if (!File.Exists(file))
            throw new RefusedException($"No file at {PostStore.Normalise(file)}.");
        if (attach is not null)
            ReadAttachments(attach);
        var output = session.Out;
        var chat = session.Chat();
        var (me, myName) = chat.Me();

        var found = new List<DirectoryUser>();
        foreach (var who in people)
        {
            var byEmail = who.Contains('@', StringComparison.Ordinal);
            var matches = LookUp(session, chat, () => chat.FindUsers(who));
            if (matches.Count == 0)
            {
                var like = byEmail ? [] : LookUp(session, chat, () => chat.UsersStartingWith(who.Split(' ', StringSplitOptions.RemoveEmptyEntries)[0]));
                throw new RefusedException($"No one in your organisation's directory {(byEmail ? "has the address" : "is called")} '{who}'."
                    + (like.Count > 0 ? $" Did you mean: {string.Join(", ", like.Select(u => $"{u.Name} ({u.Label})"))}?" : "")
                    + " Nothing was sent.");
            }
            if (matches.Count > 1)
                throw new RefusedException($"'{who}' matches {matches.Count} people: {string.Join(", ", matches.Select(u => $"{u.Name} ({u.Label})"))}. "
                    + "Give their email address instead. Nothing was sent.");
            var person = matches[0];
            if (person.Id == me)
                throw new RefusedException($"'{who}' is you: name only the others. Nothing was sent.");
            if (found.All(f => f.Id != person.Id))
                found.Add(person);
        }

        var guests = found.Where(p => p.Guest).ToList();
        if (guests.Count > 0 && !external)
        {
            output.WriteLine($"Not sent: {string.Join(", ", guests.Select(g => g.Name))} {(guests.Count == 1 ? "is a guest" : "are guests")} from outside your organisation. "
                             + "Add --external to post to them anyway.");
            return 1;
        }

        var names = string.Join(", ", found.Select(p => p.Name));
        var type = found.Count == 1 ? "oneOnOne" : "group";
        var wanted = found.Select(p => p.Id).Append(me).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var (chats, complete) = chat.ChatsWithMembers();
        var same = chats.Where(c => c.Chat.ChatType == type && c.MemberIds.ToHashSet(StringComparer.OrdinalIgnoreCase).SetEquals(wanted))
            .Select(c => c.Chat).ToList();
        if (same.Count > 0)
        {
            var pick = same[0];
            var heading = $"To the existing {ChatTypeName(type)} with {names} (chat {pick.Id}):";
            if (same.Count > 1)
            {
                var latest = same.Select(c => (Chat: c, At: chat.LastActivity(c.Id))).OrderByDescending(x => x.At ?? DateTimeOffset.MinValue).First();
                pick = latest.Chat;
                heading = $"To the existing {ChatTypeName(type)} with {names} (chat {pick.Id}):\n"
                          + $"({same.Count} chats have exactly these members; this is the most recently active"
                          + (latest.At is { } at ? $", last message {When(at)})." : ").");
            }
            if (topic is not null)
                heading += $"\n(--topic isn't used: the chat already exists{(pick.Topic is { Length: > 0 } named ? $", named \"{named}\"" : "")}.)";
            return SendInChat(session, pick.Id, file, null, attach, yes, again, ChatTarget, heading);
        }
        if (!complete)
            throw new RefusedException($"No chat with exactly {names} was found in the first {TeamsChat.ChatSearchPages * 50} of your chats, "
                + "and there are more, so a new one might duplicate one: post with --chat <chat id> instead. Nothing was sent.");

        var created = $"A new {ChatTypeName(type)} {(yes ? "will" : "would")} be created with: {names}"
                      + (topic is null ? "." : $", named \"{topic}\".");
        return SendInChat(session, "", file, null, attach, yes, again, ChatTarget, created, new NewChat(type, topic, new ChatMember(me, myName), found));
    }

    /// <summary>A directory lookup, with a lookup permission the sign-in doesn't hold (not consented, or needing an
    /// admin) explained (0.10.1): the permission actually asked for (lookup_scope), the fix, and that lookup_scope can
    /// name another. Anything else (no sign-in at all, a refusal, a network failure) is left as it was.</summary>
    private static T LookUp<T>(Session session, TeamsChat chat, Func<T> lookup)
    {
        try
        {
            return lookup();
        }
        catch (SignInNeededException error)
        {
            var why = chat.Graph.Explain(error, chat.LookupScopes, TeamsChat.PeopleContext);
            if (why is not { Kind: PermissionProblemKind.NotConsented or PermissionProblemKind.NeedsAdmin })
                throw;
            throw new SignInNeededException(LookupRefused(chat.LookupScopes[0], why.Message, session.Config.Path), why, error);
        }
    }

    /// <summary>What post --people says when the sign-in doesn't hold the lookup permission: which one was asked for,
    /// why and the fix, and lookup_scope.</summary>
    public static string LookupRefused(string scope, string why, string settings) =>
        $"Looking people up for post --people needs the {scope} permission, and no sign-in holds it: {why}. "
        + $"Or {LookupScopeFix(scope, settings)}. Nothing was sent.";

    /// <summary>The other way out when the lookup permission isn't granted: lookup_scope naming one that is.</summary>
    public static string LookupScopeFix(string scope, string settings) =>
        $"set lookup_scope in {settings} to a permission your organisation has granted"
        + (string.Equals(scope, "User.Read.All", StringComparison.OrdinalIgnoreCase) ? "" : ", such as User.Read.All");
}
