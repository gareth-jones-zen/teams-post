# teams-post

Posts a markdown file to a Microsoft Teams chat, reads it back to check it landed, and can edit the
message later from the same file. It also lists the chats where someone else spoke last, your own
asks in chats that have had no reply (`quiet`), and what named people have written to you since a date (`from`); replies
in any of your chats from a file, quoting the message it answers, and posts into any of your chats
by its id, or to named people (in the chat you already have with them, or a new one), with files attached (up to 10,
up to 250 MB each), shared with the chat's members by name. Every post, reply and edit goes through one write door
first: right-hand's pause, then the outbound guard on exactly what would leave.

```
teams-post post marketing 2026-11-16.md          # shows the message as it will appear; nothing is sent
teams-post post marketing 2026-11-16.md --yes
  Posted 1763371234567 at 2026-11-17T10:30:01.123Z.
  Read back OK.
teams-post edit 2026-11-16.md                    # shows what would change in that message
teams-post edit 2026-11-16.md --yes
teams-post show marketing --last 3
teams-post unanswered --hours 72                 # chats waiting on you (reads only)
teams-post quiet --json                          # your asks with no reply for 2+ working days (reads only)
teams-post from --who "Alex Morgan" --since 2026-11-20 --json   # what Alex has written to you since (reads only)
teams-post reply "19:...@unq.gbl.spaces" reply.md --to 1763371234567        # preview
teams-post reply "19:...@unq.gbl.spaces" reply.md --to 1763371234567 --yes
teams-post post --chat "19:meeting_...@thread.v2" note.md --attach transcript.md --yes
teams-post post --chat "19:meeting_...@thread.v2" note.md --attach summary.pdf --name "Review 2026-11-17.pdf" --source summary.md --attach summary.md --name "Review 2026-11-17.md"
teams-post post --people "Alex Morgan, sam.rivers@example.com" note.md --attach pack.zip --allow unread:pack.zip --yes
teams-post post --chat "19:...@thread.v2" note.md --by auto --yes    # from another tool, unattended: a soft pause holds it
teams-post capabilities                          # pause, outbound-guard
```

It's for messages someone has written and approved as a file (a team update, a reminder with
@Everyone, a reply drafted for someone to check), where the file is the record and a person decides
when it goes.

## Install

Windows (x64) only; nothing else is needed.

1. Download `teams-post-<version>-win-x64.zip` from [Releases](https://github.com/gareth-jones-zen/teams-post/releases).
2. Unzip it to `%LOCALAPPDATA%\Programs\teams-post`.
3. Run `teams-post config` to create the settings file (and the outbound guard's kit tier beside it), fill in your
   targets, then `teams-post sign-in`.

To upgrade, unzip the newer release over the same folder.

## Permissions

It signs in as you through Microsoft's "Graph Command Line Tools" app (delegated permissions), and
asks for each permission only when a command needs it:

| Command | Graph call | Permission |
|---|---|---|
| `post --yes` | `POST /chats/{chat}/messages` | **ChatMessage.Send** |
| `post --yes`, `edit`, `show` (reading) | `GET /chats/{chat}/messages[/{id}]` | **Chat.Read** (or Chat.ReadWrite) |
| `edit --yes` | `PATCH /chats/{chat}/messages/{id}` | **Chat.ReadWrite** |
| `reply --yes` | `POST /chats/{chat}/messages` | **ChatMessage.Send** |
| `unanswered`, `quiet`, `reply` (reading) | `GET /me/chats`, `GET /chats/{chat}[/members]`, `GET /chats/{chat}/messages` | **Chat.Read** |
| `unanswered`, `quiet`, `reply` (who you are) | `GET /me` | **User.Read** |
| `from` | `GET /me`, `GET /me/chats`, `GET /chats/{chat}/messages` (and `/members` for an address or a chat's name) | **Chat.Read**, **User.Read** |
| `from` (finding each person, if granted) | `GET /users?$filter=...` | **User.ReadBasic.All** (or `lookup_scope`); never asked for |
| `post --chat --yes` | `POST /chats/{chat}/messages` | **ChatMessage.Send** |
| `post --chat` (reading) | `GET /chats/{chat}[/members]`, `GET /me`, `GET /chats/{chat}/messages/{id}` | **Chat.Read**, **User.Read** |
| `post <target>`, `edit` (the members, for the outbound guard) | `GET /chats/{chat}/members` | **Chat.Read** |
| `post --chat --attach --yes` (each file) | `PUT /me/drive/root:/Microsoft Teams Chat Files/{name}:/content`, `GET /me/drive/items/{id}`, `POST /me/drive/items/{id}/invite` | **Files.ReadWrite** |
| `post --chat --attach --yes` (a file over 4 MB) | `POST /me/drive/root:/Microsoft Teams Chat Files/{name}:/createUploadSession`, then `PUT` (each part), `GET` and `DELETE` to the session's own URL, which carries its own authorisation (no token is sent to it) | **Files.ReadWrite** |
| `post --people` (reading) | `GET /users?$filter=...` (each person), `GET /me/chats?$expand=members`, `GET /chats/{chat}?$expand=lastMessagePreview` | **User.ReadBasic.All** (or `lookup_scope`), **Chat.Read** |
| `post --people --yes` (no chat yet) | `POST /chats` | **Chat.ReadWrite** |

`sign-in` asks for ChatMessage.Send, Chat.Read and User.Read. Chat.ReadWrite is asked for the first time you
edit, because it's the only delegated permission Graph accepts for changing a chat message; `post --people` uses it
too to create a chat (Graph's least for that is Chat.Create, but it accepts Chat.ReadWrite, so no further permission is
asked for). **User.ReadBasic.All** (reading people's names and addresses from the directory, the permission other
tools use for looking people up) is asked for the first time you post with `--people` (at a console), or ahead of
time with `teams-post sign-in --people`. **Where it needs an admin and User.Read.All is already granted**, set
`lookup_scope = "User.Read.All"` in the settings (0.10.1; any permission that reads users' names and addresses will
do, as calendar-report's `lookup_scope`): `post --people` and `sign-in --people` then ask for that instead. **`from`
uses the same permission only if the sign-in already holds it**, and never opens a browser to ask: without it, it
matches the people who wrote in your chats instead.
**Files.ReadWrite** is asked for the first time you attach a file (at a console), or ahead of time with
`teams-post sign-in --files`: it's the least Graph accepts for uploading to your OneDrive and sharing the file.
Many organisations need an admin to approve one or more of these: the sign-in shows an "Approval
required" screen, where you can ask. Only the person who posted a message can edit it.

**Without Files.ReadWrite, `--attach --yes` exits 3** with nothing uploaded or sent (run unattended, it never opens a
browser to ask), so whatever runs it can hold the post back and say why. The message says which kind it is: **not
consented** (run `teams-post sign-in --files` and accept the prompt), **needs an admin's approval** (admin-only, or
users here can't consent to it: ask IT, naming the permission and the app with its id; `sign-in --files` prints the
request for IT word for word), or the sign-in itself (run `teams-post sign-in`). **`sign-in`** ends with a line saying
whether Files.ReadWrite is granted, and if not, which kind and the fix.

**Without the lookup permission, `post --people` exits 2** with nothing sent, and says which permission it asked for
(`lookup_scope`'s), which kind of problem it is and the fix (`teams-post sign-in --people`, or the request for IT), and
that `lookup_scope` can name one your organisation has granted, such as User.Read.All. **`sign-in`** (without
`--people`) ends with a line saying the same for it.

## Sharing settings with other tools: `base`

Several tools built on the shared library can keep their common settings in one file, named at the top of each
tool's settings: `base = "base-config.toml"` (relative to the settings file). Then:

- **the base's `[paths]` are variables** for this tool's paths, looked up before the environment: with
  `EA_LOCAL = "%LOCALAPPDATA%/claude-ea"` there, `state_file = "%EA_LOCAL%/teams-post.json"` works here;
- **its other settings that teams-post knows and this file doesn't set are used**, typically `login_hint`, `tenant`
  and `msal_cache`;
- **a table such as `[target]` applies only if this file has that section too**, its own entries winning.

The loader is background-tools-lib's `PyCompat.BaseSettings`.

## Settings

`%APPDATA%\teams-post\config.toml` by default (`--config <file>`, before the command, or
`TEAMS_POST_CONFIG` for another).

```toml
base = "base-config.toml"   # optional: settings shared with other tools
login_hint = "you@example.com"
tenant = "organizations"            # or a tenant id
msal_cache = "..."                  # optional: share another tool's sign-in cache
state_file = "..."                  # optional; default %LOCALAPPDATA%\teams-post\posts.json
log_file = "..."                    # optional; default %LOCALAPPDATA%\teams-post\teams-post.log
draft_marker = "[DRAFT]"            # a file containing this is refused ("" for no check)
strip_frontmatter = true            # a leading --- YAML --- block is ignored
lookup_scope = "User.ReadBasic.All" # optional: the permission post --people looks people up with (User.Read.All works too)
settle_minutes = 5                  # optional, usually in the base: see below
pause_file = "%EA_LOCAL%/pause.json"   # optional, usually in the base: right-hand's pause switch (none: never paused)
org_domains = ["example.com"]       # optional, usually in the base: your organisation's email domains (none: all external)
journal_file = "%EA_LOCAL%/journal.jsonl"   # optional, usually in the base: each override by hand is a line
owner_folder = ".."                 # optional: whose team/, me/ and reviews/ hold personnel files (default: ..)

[review]                            # optional: a held unattended send (--by auto) is raised here
file = "%EA_LOCAL%/pending.json"    # usually from the base; source defaults to "teams-post"

[target.marketing]
chat = "19:...@thread.v2"
[target.general]
chat = "19:...@thread.v2"
mention = "everyone"                # optional: the post starts with @Everyone

[unanswered]                        # optional: what `unanswered` looks at
hours = 48                          # how far back (the default); or
# working_days = 2                  # that many working days back (Monday to Friday), not both
skip_chats = ["19:...@thread.v2", "^Team .* General$"]   # chat ids, or regular expressions (case ignored)
                                    # matched against the chat's name: its topic, or the other person's name
skip_senders = ["Workflows", "Some Person"]              # display names (case ignored) or user ids

[quiet]                             # optional: what `quiet` counts as an ask of yours with no reply
min_working_days = 2                # quiet for at least this many working days (the default)
max_working_days = 15               # and asked no more than this many back (the default; up to 60)
require_signal = true               # no "?", request phrase or @mention: not an ask
max_recipients = 3                  # more people asked than this is a crowd, not an ask
external = false                    # asks of people outside your organisation are left out
request_phrases = ['\bcan you\b', '\bplease\b']        # replaces the defaults (below)
skip_phrases = ['^\s*fyi\b', '\bno need to reply\b']  # an FYI: left out
personnel_patterns = ['\breview', '\bsalary\b']       # a match keeps the text out (replaces the defaults)
never_terms = ['\bsome code name\b']                    # a match keeps the text out too (none by default)
```

`working_days` keeps a Monday morning from missing Friday afternoon: counted back from now, a
Saturday or Sunday doesn't count (bank holidays do).

A chat's id is in its link in Teams (`.../l/chat/19:...@thread.v2/...`), or Graph's `/me/chats`.
Paths may use `~` and `%VARIABLES%`; a relative path is relative to the settings file.

**The file is read strictly:** an unknown setting, a target with no chat, a `mention` other than
`"everyone"`, a value of the wrong type or a key given twice is an error that names the setting,
not something silently ignored.

**`settle_minutes`** (0 to 60, default 5; 0 turns it off): for that long after the laptop wakes or you log on, a
read (`show`, `unanswered`, `quiet`, `from`, and every preview without `--yes`) that fails on the network, the sign-in, a file
another program has open or Graph throttling (a 429 that outlasted Graph's own tries; 0.8.0) is tried again after 15 seconds, then every 30 seconds, with a `settle:` line on the console
and in the log; once the window has passed, a failure is reported as usual, with "(also failing since 08:44, just
after waking)". **A post, edit or reply with `--yes` is never retried**: one that failed part-way may already have
uploaded or sent. The record of posts is replaced in one step, retried while antivirus or OneDrive has it open, and
named if it still can't be.

**Channels are planned.** A target can already be written as
`channel = { team = "<team id>", channel = "<channel id>" }`, but posting to it says it isn't
supported yet: it needs ChannelMessage.Send, which isn't in use yet.

## Commands

```
teams-post config                           create the settings file (if missing) and say where it is
teams-post sign-in [--files] [--people]     sign in to Microsoft (once; opens a browser); --files also asks
                                            for Files.ReadWrite, which post --attach needs; --people for
                                            lookup_scope (default User.ReadBasic.All), which post --people
                                            looks people up with
teams-post post <target> <file.md>          show what would be posted (sends nothing)
teams-post post <target> <file.md> --yes    post it, then read it back
teams-post post --chat <chat id> <file.md> [--attach FILE [--name NAME]]... [--yes]
                                            the same, into any chat you're in, by its id; each --attach
                                            uploads a file and shares it with the chat's members
teams-post post --people "NAME, NAME" <file.md> [--topic T] [--attach FILE [--name NAME]]... [--yes]
                                            the same, to these people: in the chat with exactly them and
                                            you (one-to-one or group), or a new one (created only on --yes)
teams-post edit <file.md>                   show what would change in the message it was posted as
teams-post edit <file.md> --yes             edit that message, then read it back
teams-post show <target> [<message id>]     a message, or the newest ones (--last N, default 5, up to 50);
                                            a chat id works in place of a target
teams-post unanswered [--hours N] [--json]  chats where someone else spoke last (reads only)
teams-post quiet [--json] [--replied]       your own asks in chats with no reply yet (reads only)
teams-post from --who NAME --since DATE [--who NAME --since DATE]... [--json]
teams-post from --in FILE [--json]          what each person has written to you in chats since that date
                                            (reads only)
teams-post reply <chat id> <file.md>        show the reply that would be sent (sends nothing)
teams-post reply <chat id> <file.md> --yes  send it into that chat, then read it back
teams-post capabilities                     what it honours, one a line: pause, outbound-guard
teams-post --version

    --again                  post, reply: send a file that has already been sent there
    --target T               edit: which target, when the file went to more than one
    --id MESSAGE_ID          edit: a message by its id (with --target), when there's no record of it
    --to MESSAGE_ID          reply: quote that message, as Teams' own Reply does
    --chat CHAT_ID           post: to this chat (one you're in) instead of a target
    --people "A, B"          post: to these people (names or email addresses, comma-separated, up to 20)
                             instead of a target or --chat
    --topic T                post --people: the name of a new group chat (not used if the chat exists)
    --attach FILE            post --chat/--people: attach this file (up to 250 MB; over 4 MB it's uploaded in
                             parts); again for each file, up to 10 a post
    --name NAME              post --attach: the name the --attach before it is uploaded and shown as
                             (default: the file's own)
    --source FILE            post --attach: the file the --attach before it was made from (a PDF's markdown),
                             which the outbound guard reads in its place
    --by hand|auto           post, edit, reply: who's sending: a person (hand, the default) or another tool
                             running unattended (auto)
    --allow-term ALIAS       post, edit, reply, with --yes, by hand: send it although the outbound guard found
                             this need-to-know term (named by its alias); recorded. Again for each
    --allow ID               the same for any other finding (secret-1, personnel-2, draft, unread:pack.zip)
    --external               post --attach: share the files with members outside your organisation too;
                             post --people: post to guests from outside it
    --hours N                unanswered: look back N hours (1 to 744), instead of [unanswered]
    --json                   unanswered, quiet, from: as JSON
    --min-working-days N     quiet: asked at least N working days ago (1 to 60; default [quiet], else 2)
    --max-working-days N     quiet: and no more than N (1 to 60; default [quiet], else 15)
    --days-off DATES         quiet: these days (YYYY-MM-DD, comma-separated) aren't working days
    --replied                quiet: also the asks in the window that have had a reply, marked
    --who NAME               from: a person (a display name or an email address); again for each, up to 100
    --since DATE             from: since this date (YYYY-MM-DD, from its start, local time) or time (ISO 8601):
                             once for every --who, or once after each
    --in FILE                from: the people as JSON, [{"who": "...", "since": "YYYY-MM-DD"}, ...] (each may
                             add "chat", the chat an ask was made in, and "ref")
```

**Exit codes:** 0 done; 1 refused or failed (a draft, a second post, a read-back that differs, an
answer that never came, a chat you aren't in, a member outside your organisation without
`--external`, a file to attach that's missing or over 250 MB, an upload or share that failed, a person `--people`
can't find or finds more than one of, a chat that couldn't be created); 2 settings, arguments or sign-in (more than 10
`--attach`, a `--name` without an `--attach` before it, a name OneDrive won't take or two files with the same name,
`--people` with `--chat` or a target, more than 20 people, `--topic` without `--people` or with one person, an
`--allow` without `--yes` or with `--by auto`), **or held at the write door** (paused, or the outbound guard found
something, or couldn't read its settings: nothing was uploaded, created or sent; a preview that would be held exits 2
too); 3 `--attach` needs Files.ReadWrite, which no sign-in holds (nothing was uploaded or sent).

## Pause and the outbound guard

**Every `post`, `reply` and `edit` passes one write door before anything is uploaded, created or sent**
(background-tools-lib's `WriteDoor`): right-hand's pause first, then the outbound guard. `show`, `unanswered`,
`quiet` and `from` only read, and open no door.

**Who's sending: `--by hand` (the default) or `--by auto`.** A person who ran it with `--yes` is `hand`; another tool
running it unattended (meeting-summaries' automatic shares, a scheduled job) passes `--by auto`.

**The pause** (`pause_file`, written by `right-hand pause`; read afresh for each send):

| | `--by auto` | `--by hand` |
|---|---|---|
| Soft pause (the default) | Held: exit 2, nothing sent; one `pause/held` review item for teams-post, its count by kind kept current ("teams-post: 2 posts and 1 reply held while paused") | Goes, saying so ("Paused (all) since ..., until ...: this goes because you ran it by hand.") |
| Hard pause | Held, as above | Held: exit 2 ("... `right-hand resume` first.") |
| A pause file that won't read | Held | Held (fail closed) |

A pause of `all` or of `teams-post` counts; another tool's doesn't. No `pause_file`: never paused.

**The outbound guard** reads exactly what would leave: the message as written (after the frontmatter is dropped), the
message file's own frontmatter and place (a `data-sensitivity:` line naming personnel, need-to-know, confidential,
NDA or restricted; a file under `owner_folder`'s `team/`, `me/` or `reviews/`), and each attached file (markdown, text,
HTML, `.docx`, `.pptx`; anything else, such as a PDF, through its `--source`). It holds need-to-know terms (by the
owner's list, with how transcripts mis-hear them), personnel phrases and markers, secrets, drafts, personal data and
internal host names. Its settings are in tiers beside the settings file: `outbound-guard-kit.toml` (the kit's,
required; `teams-post config` writes it if it's missing), an organisation's `outbound-guard-<word>.toml`, and the
owner's `outbound-guard.toml`. A tier that won't read, or a missing kit tier, holds every send.

- **The chat's members decide internal or external.** Every member's address in `org_domains` (or under one): internal.
  Anyone outside, a member with no address, members that can't be read (a target's chat answering 403 or 404), or no
  `org_domains`: external, which adds phone numbers, dates of birth and internal host names to what's held. A post to
  a chat reads its members (in the preview too); `post --people` checks the people named.
- **Everything found holds the send** (exit 2), before the first upload, before a new chat is made, before the
  message. The console shows the line with the match masked (`"The █████ launch ..."`) and the alias, never the term;
  the log names only kinds, aliases and rule ids.
- **An override is per send, per finding, by hand only:** `--allow-term "code name A"` (an alias) or `--allow ID`
  (`secret-1`, `personnel-2`, `personal-data-1`, `draft`, `unread:pack.zip`), each repeatable, only with `--yes` and
  never with `--by auto`. Each override is a journal line (`journal_file`: `what = "override"`, `by = "hand"`, the
  finding's kind and alias or id, the destination with any term redacted, the SHA-256 of what was checked) and a log
  line, after the send.
- **Unattended, a held send is raised** as an `outbound/held` review item (one per message: the destination, the
  findings' labels, the SHA-256), and a guard that won't read as one item for the tool. By hand nothing is raised:
  exit 2 tells the person.
- **The preview** (no `--yes`) shows what `--yes` would meet: the pause's line and the guard's findings, masked, with
  the flag that would override each, and exits 2 when it would be held. It raises and records nothing.
- **Nothing teams-post prints or logs for a post, reply or edit carries a need-to-know term**: the preview of the
  message, an edit's diff, a chat's name, a file's name and the log are redacted to `[code name A]`. What's sent is
  the message as written.

**What it can't catch** (the guard's own limits): paraphrase, initials and mis-hearings nobody has added; personnel
detail in plain words; commercial figures; images, zips and a link's target (an unreadable attachment is held, but a
link isn't an attachment); the right message to the wrong colleague.

**`teams-post capabilities`** prints `pause` and `outbound-guard`, one a line, so `right-hand pause status` can tell
it honours both.

## Reading a chat: `show`

`show <target or chat id>` prints the newest messages (`--last N`, up to 50), oldest first, each under a heading of
its id, time and sender; `show <target> <message id>` prints one. It only reads.

**A system event is named on its heading**, from what Graph says it was (the message's `eventDetail`):

```
1765101234567  2026-12-07 10:00  (system)  [meeting started]
1765101234999  2026-12-07 10:01  (system)  [recording started]
1765103754000  2026-12-07 10:42  (system)  [call ended, 42 min, 6 people]
1765103760000  2026-12-07 10:43  (system)  [recording available, 40 min: Weekly sync-20261207_100012-Meeting Recording.mp4]
1765103770000  2026-12-07 10:43  (system)  [transcript available]
```

| Event | Printed |
|---|---|
| A recording | `recording started`, `recording in progress`, `recording available, 40 min: <its name>`, `recording failed`; any other status as Graph gives it, `recording (<status>)` |
| A transcript | `transcript available` (Graph writes it when the transcript exists; there's no event for one starting) |
| A call | `call started`, `meeting started` or `screen share started`; `call ended, 42 min` (and `, 6 people` when Graph lists them) |
| People | `Sam added Alex, Jo`, `Sam removed Alex`, `Alex joined`, `Alex left`; where Graph gives no name (it often doesn't) they're counted: `2 people added`, `1 person joined` |
| The chat | `chat renamed to "<name>"`, `message pinned`, `message unpinned`, `meeting chat settings changed`, `app added: <name>`, `app removed: <name>`, `app updated: <name>` |
| Anything else, including a type Microsoft adds later | the type's own name, trimmed: `#microsoft.graph.tabUpdatedEventMessageDetail` prints `tabUpdated` |
| A system message with no detail, or one that can't be read | `system event` |

- A duration is rounded to minutes; under a minute it's in seconds; one that can't be read is left out.
- Whoever started the event replaces `(system)` when Graph names them.
- An event is never dropped and never an error. A deleted one says `(deleted)`, as any message does.
- **Every read of a chat or its messages is sent with `Prefer: include-unknown-enum-members`**, so Graph answers a
  system event's `messageType` as `systemEventMessage` rather than `unknownFutureValue`. If Graph ignores the header
  nothing changes: an event is named from its `eventDetail` either way. The header isn't sent on `/me`, a chat's
  members, the OneDrive calls or any write.
- An event's names go to the console only, as senders' do: nothing of them is written to the log or the record of posts.

## Chats waiting on you: `unanswered`

Lists your one-to-one and group chats where the newest message a person wrote is someone else's
and falls inside the window (48 hours, or `[unanswered]`), newest first. It reads only. It doesn't
decide what needs an answer: it lists them all, flagged, for you (or an assistant) to judge.

- **Not counted:** system events (someone added, a meeting started), messages from apps and bots,
  deleted messages, and anyone in `skip_senders`. If one of those is the newest, the message before it decides.
- **Meeting chats** are listed only when you're @mentioned in the window. Channels aren't looked at.
- **Flags:** `direct` (a one-to-one), `mentionsYou` (you're @mentioned), `question` (a "?", not
  counting one inside a link).
- **For each chat:** its name (topic, or the other person), type, id, the newest five of the
  messages since yours (oldest first, each as plain text, up to 500 characters), and the id of the
  newest, for `reply --to`.

```
Since Fri 13 Nov 10:30 (2 working days): 2 chats where someone else spoke last.

Alex Example  (one-to-one; direct, question)
  chat 19:..._...@unq.gbl.spaces
  reply --to 1763371234567
  Tue 17 Nov 08:55  Alex Example
    Have you seen the design?
  Tue 17 Nov 09:00  Alex Example
    Can you look at this <https://example.com/doc> today?

Design review  (group chat; mentionsYou)
  ...
```

`--json` gives the same as one object: `since`, `window`, `chats` (each with `chat`, `title`,
`chatType`, `flags` {`direct`, `mentionsYou`, `question`}, `replyTo`, `lastAt`, `since` (how many
messages since yours) and `messages` [{`id`, `from`, `created`, `text`}]), and `unreadable` (chats
whose messages couldn't be read).

## Your asks with no reply: `quiet`

The inverse of `unanswered`: your one-to-one, group and meeting chats where the newest message a person wrote is
**yours**, and it's an ask that no one has answered for at least `min_working_days` (2) and at most
`max_working_days` (15) working days back. It reads only and never posts. It doesn't decide what's a real ask: it
lists the likely ones, with the reasons, for an assistant to judge and propose as waiting-fors.

- **Working days** are Monday to Friday, counted back from now at the same time of day; `--days-off` names others
  that don't count (bank holidays, your leave), which teams-post can't see itself.
- **Your ask** is your run of messages since another person last spoke (its newest message is the ask's id). A
  later message from anyone else in the chat is a reply, so the chat drops out (`--replied` keeps it, marked).
  System events, apps and bots, deleted messages and `[unanswered]`'s `skip_senders` don't count, as in
  `unanswered`; `skip_chats` leaves a chat out.
- **Who was asked:** in a one-to-one, the other person; in a group chat, only the people you @mentioned or named
  (their full name, or their first name as written: "Sam, could you..."), and nothing if no one was; in a meeting
  chat, only the people you @mentioned. An @everyone, or more people than `max_recipients` (3), is a crowd and left
  out; so is anyone outside your organisation unless `external = true`.
- **An ask** needs a signal (unless `require_signal = false`): a `?` outside links and quoted messages, a request
  phrase (`request_phrases`; by default can you, could you, would you, please, let me know, any update, when can,
  by Friday, by tomorrow / end of the week, by the 20th), or an @mention. An FYI (`skip_phrases`; by default a
  message starting "FYI", "for info", "no action", "no need to reply", "nothing needed") and a thanks of under 15
  words with no question are left out.
- **Personnel and need-to-know threads keep their text out:** a match of `personnel_patterns` (by default review,
  performance, sick, absence, disciplinary, grievance, salary, pay, health, family) or `never_terms` in the text or
  the chat's name marks it `sensitive`, and its `text` is null (the text output says it isn't shown). The same holds
  for a contact's text.
- **Contact since:** any message from an asked person in another chat after the ask is attached (`contact_since`):
  they may have answered there. Chats whose newest message is someone else's aren't read in full (unless
  `--replied`), so only that newest message counts from them.

```
Asked between Tue 27 Oct 10:30 and Fri 13 Nov 10:30 (2 to 15 working days back): 2 asks of yours with no reply.

Alex Example  (one-to-one; direct, question, request: can you)
  asked Alex Example, Wed 11 Nov 09:00 (4 working days quiet)
  chat 19:..._...@unq.gbl.spaces
  message 1762851600000
    morning
    Can you send the figures?
...
Left out: crowd (@everyone) 1; external 1; no ask signal 2; no one @mentioned or named 1; not quiet long enough yet 1
```

`--json` gives one object: `channel` ("chat"), `now`, `since` and `until` (the window), `window`, `days_off`,
`candidates` (oldest ask first), `contacts`, `excluded` (a count per reason, no content) and `unreadable`. Each
candidate has:

| Field | |
|---|---|
| `channel`, `key` | "chat", and `<chat id>/<message id>`: the ask's key (a new message of yours makes a new one) |
| `chat`, `message`, `messages`, `link` | the chat; the ask's (newest) message id; all of the run's, oldest first; a Teams link to it |
| `title`, `chat_type` | the chat's topic, or the other person's name; oneOnOne, group or meeting |
| `asked`, `first_asked`, `working_days_quiet` | when the ask (and the run's first message) was sent; whole working days since |
| `who` | the people asked: [{`name`, `email`, `user_id`, `external`}] |
| `external`, `flags`, `signals` | anyone outside; {`direct`, `mentions` (names), `question`}; e.g. ["question", "request: can you", "mention"] |
| `sensitive`, `text` | the run as plain text, oldest first, the newest kept within 1,500 characters; null when sensitive |
| `replied`, `replied_by_other`, `reply` | with `--replied`: whether someone answered, whether it was someone not asked, and the first answer {`from`, `user_id`, `when`, `message`, `link`, `by_asked`} |
| `contact_since` | [{`channel`, `when`, `link`, `chat`, `chat_type`, `message`, `sensitive`, `text` (300 characters, or null when sensitive)}] |

`contacts` lists each person's newest message to you in each chat in the window (one-to-one and group chats, and
meeting chats where they @mentioned you), newest first, in the same shape with `who` {`name`, `user_id`}, so mail
asks can be joined against chats.

## Written to you since: `from`

For each person named, with a date, the chat messages they've written to you since then: what a waiting-for needs to
say "they've written to you since". It reads only and never posts.

```
teams-post from --who "Alex Morgan" --since 2026-11-20 --who sam.rivers@example.com --since 2026-12-01 --json
teams-post from --who "Alex Morgan" --who "Sam Rivers" --since 2026-11-20      # one date for both
teams-post from --in people.json --json
```

`--in` takes a JSON list: `[{"who": "Alex Morgan", "since": "2026-11-20"}, ...]`. Each may add `"chat"`, the chat an
ask was made in (any message of theirs there counts, mention or not, so a reply in a group chat is seen), and
`"ref"`, anything, passed back as it came. A date is from its start, local time; a time (`2026-11-20T09:00:00Z`) is
exact. Up to 100 people a run.

- **Finding each person:** the directory first (`lookup_scope`, User.ReadBasic.All by default, only if the sign-in
  already holds it): an email address (mail or sign-in name), or a display name matched whole, ignoring case; then,
  if no one has that name, a close match, the same surname and a first name of three letters or more that starts the
  other's (Dan and Daniel, Sam and Samantha), marked `close`. Anyone the directory doesn't know (a guest from outside,
  a name that's different there), or every name when the directory can't be read, is matched against the people who
  wrote in the chats it read (their display names, or their chats' members' addresses). Each person comes back
  `resolved`, `ambiguous` (with the `candidates`: give their address instead) or `unresolved` (with `why`; yourself
  is unresolved).
- **What counts as written to you,** as `quiet` counts an ask: any message of theirs in a one-to-one with you
  (`direct`); in a group chat, one that @mentions you (`mention`) or names you (`named`: your full name, or your
  first name as written); in a meeting chat, only one that @mentions you; and any in the request's own `chat`
  (`thread`). System events, apps and bots, and deleted messages don't count; `[unanswered]` `skip_chats` are left
  out (a request's own chat isn't).
- **It reads** every chat with a message since the earliest date, back to that date, 50 messages a page and at most
  500 a chat (a chat with more is listed in `truncated`). It reads back at most 90 days: an older date reads from 90
  days ago, marked `clamped`.
- **Personnel and need-to-know messages keep their text out,** as in `quiet`: a match of `[quiet]`
  `personnel_patterns` or `never_terms` in the message or the chat's name marks it `sensitive`, and its `text` is null
  (the text output says it isn't shown). The link is still given.

`--json` gives one object: `channel` ("chat"), `now`, `read_from` (the earliest date read), `directory` ("read", or
"unavailable: " and why), `people` (in the order asked), `unreadable` (chats that couldn't be read) and `truncated`.
Each person has:

| Field | |
|---|---|
| `who`, `ref`, `chat` | as asked (`ref` and `chat` only when given) |
| `since`, `read_from`, `clamped` | the date asked for; the date read from; whether that's later (90 days at most) |
| `status`, `match`, `close`, `why` | resolved, ambiguous or unresolved; found in the "directory" or the "chats"; by a close match of the name; why not |
| `person`, `candidates` | {`name`, `email`, `user_id`} when resolved; the same for each when ambiguous |
| `count`, `latest` | how many messages they've written to you since; the newest one's time (null when none) |
| `messages` | the newest 20, newest first: [{`channel`, `when`, `chat`, `chat_name`, `chat_type`, `message`, `link`, `why` (direct, thread, mention or named), `sensitive`, `text` (300 characters, or null when sensitive)}] |

**Exit codes:** 0 done, whoever was or wasn't found; 1 a read that failed; 2 settings, arguments, the `--in` file or
the sign-in.

## Replying in a chat: `reply`

Sends a markdown file (the same subset as `post`) into any chat you're in, by its id: a target isn't
needed. With `--to`, the reply quotes that message the way Teams' own Reply does in a chat: the body
starts with `<attachment id="<message id>"></attachment>`, with an attachment

```json
{ "id": "<message id>", "contentType": "messageReference",
  "content": "{\"messageId\":\"<message id>\",\"messagePreview\":\"<its first 200 characters>\",\"messageSender\":{\"application\":null,\"device\":null,\"user\":{\"userIdentityType\":\"aadUser\",\"tenantId\":\"...\",\"id\":\"<sender's id>\",\"displayName\":\"<sender>\"}}}" }
```

That's how Teams stores a reply typed by hand.

- **The preview** shows the chat (its topic or the people in it), the message being answered
  (sender, time, its first 200 characters) and the reply as plain text.
- **Refused before anything is sent:** a channel's id (`@thread.tacv2`, `@thread.skype`), a chat
  you can't read or aren't a member of, a `--to` message that isn't in the chat, is deleted or is a
  system event, and a draft.
- **A reply can't be edited by teams-post yet** (`edit` says so): edit it in Teams.

## Posting into any chat, with files: `post --chat`

`post --chat <chat id> <file.md>` posts the file into any chat you're in (a meeting's chat, say) without a target in
the settings and without quoting anything. It has the same preview without `--yes`, the same read-back, and the same
once-per-chat record as `reply` (target `(chat)`); `edit` changes it later from the same file, as a target's post.

**`--attach <file>`** adds a file, the way Teams' own attachments work. Give it once for each file, up to 10 in one
post (Teams' own limit on files in a message). **`--name <name>`** names the `--attach` just before it; a file without
one keeps its own name:

```
teams-post post --chat "19:..." note.md --attach out/summary.pdf --name "Review 2026-11-17.pdf" --attach out/summary.md --name "Review 2026-11-17.md" --attach slides.pptx
```

attaches `Review 2026-11-17.pdf`, `Review 2026-11-17.md` and `slides.pptx`, in that order. A `--name` with no
`--attach` before it, a second `--name` for the same file, or two files that would have the same name (OneDrive would
keep only one) is refused before anything is sent.

Each file, in order, is:

1. **Uploaded to your OneDrive's "Microsoft Teams Chat Files" folder**, where Teams keeps the files you attach in chats,
   under its `--name` or its own name (a file there of that name is replaced, so a run that stopped part-way can be
   run again). **Up to 4 MB it's one request** (Graph's simple upload). **A larger file, up to 250 MB (0.10.0), goes in
   parts** through a Graph upload session: `createUploadSession` at the same path, replacing a file of that name in
   the same way, then the file in 5 MiB parts (a multiple of the 320 KiB Graph requires), each a `PUT` with its
   `Content-Range` to the session's own URL. That URL is pre-authorised, so the sign-in's token is never sent to it.
   OneDrive's `nextExpectedRanges` says where each next part starts. A part that fails (no answer, a 5xx, a 429, a
   408 or a 416) is tried again after 5, 10 then 20 seconds (or the `Retry-After` it asked for, up to a minute),
   first asking the session what it already has, so a part that arrived without its answer isn't sent twice; after
   four tries, or at once for any other refusal, the session is cancelled (`DELETE`) and nothing is posted, as for
   any failed upload. The last part's answer is the file, used exactly as a small file's. The upload is
   background-tools-lib's `DriveUpload` (0.10.3: the same code, moved there so claude-headless uploads the same way).
2. **Shared with the chat's members by name**: a driveItem invite to each of them (their email address, or their user
   id), read-only, sign-in required and no email sent. **Never a link** that anyone, or everyone in the organisation,
   could open. Teams' own app shares a chat file with the members by itself; through Graph it has to be done
   explicitly, or they'd see the file and get "access denied". **A member whose account is gone or disabled** (a
   leaver still listed in the chat) **is left out**, since they couldn't open it anyway (0.8.0): Graph refuses the
   whole invite with 400 `noResolvedUsers`, or (0.8.2) with 400 `invalidRequest` and the message "One or more users
   could not be resolved" (or gives either for them in a 207), so the invite is sent again one person at a time (by
   email, then by user id, as an address may not resolve where the account does), and anyone still refused that way
   is skipped, named on the console and in the log ("Uploaded transcript.md and
   shared it with 14 people; not shared with: Lee Leaver (account not found)."), and left out of the later files'
   invites. teams-post can't tell beforehand from the chat's member record whether an account has gone (looking each
   person up would need a directory permission it doesn't ask for), so the preview lists everyone as before.

Then **one message is posted with a `reference` attachment for each file**, as Microsoft's "send a message with a
file attachment" example has it: the body ends with an `<attachment id="<GUID from the file's eTag>"></attachment>`
tag for each file, in order, with

```json
"attachments": [{ "id": "<the same GUID>", "contentType": "reference",
  "contentUrl": "<the file's webDavUrl>", "name": "<its name>" }, ...]
```

and it's **read back:** every file must be on the message, or it says which aren't.

- **The preview** lists each file's name and size (a file over 4 MB says "(uploaded in parts)"), and who they'd be
  shared with.
- **Every file is checked before the first is uploaded**: each must be there, readable and up to 250 MB, with a name
  OneDrive takes. One that isn't stops the run with nothing uploaded or sent ("C:\...\big.zip is 312.4 MB: --attach takes
  files up to 250 MB. Nothing was uploaded or sent."). The files are read as they're uploaded, not all held at once.
- **Someone outside your organisation** (a member whose home tenant isn't yours, or with no user id) is refused, in the
  preview too, unless `--external`, which goes for all the files.
- **Nothing is posted unless everyone who can open it has every file**: if an upload or a share fails, or a share
  fails for anyone for any reason but an account that's gone (Graph's 207, or any other refusal of the invite), it
  stops before the message is sent, and says which files are already in your OneDrive (and which of those are shared).
  So does an invite in which no one resolves ("couldn't be shared with anyone in the chat: no account was found for
  ..."). Running it again uploads and shares them all again, replacing them.
- **A post with files isn't edited** by teams-post (`edit` says so): an edit replaces the body, which would take the
  files off the message. Edit it in Teams.

## Posting to people: `post --people`

`post --people "Paul North, Jake List" <file.md>` posts the file to those people without your needing the chat's id,
in place of a target or `--chat`. Each is a display name or an email address, separated by commas, up to 20.

- **Each person is looked up in your organisation's directory** (User.ReadBasic.All, or the permission
  `lookup_scope` names, such as User.Read.All where only that is granted): an email address by mail or
  sign-in name, a name matched whole and ignoring case. **Anyone unknown, or a name more than one person has, is
  refused before anything is sent**: an unknown name suggests up to five whose name starts the same way ("Did you
  mean: ..."); a shared one lists them all, with their addresses, to name by address instead. Naming yourself is
  refused too. **A guest from outside the organisation** (a sign-in name with `#EXT#`) is refused unless `--external`.
- **The chat is the one whose members are exactly you and them**: a one-to-one for one person, a group chat for
  several (all your chats are read, with their members). A meeting chat never counts, and nor does a chat with anyone
  else in it. If several group chats have exactly those members, the most recently active is used, and the preview
  says so.
- **The preview says which:** "To the existing group chat with Paul North, Jake List (chat 19:...):" or "A new group
  chat would be created with: Paul North, Jake List.", then the message, the files and who they'd be shared with,
  as `post --chat`. **The preview never creates anything.**
- **With `--yes`, a chat that doesn't exist yet is created as part of the send**, after every check has passed and
  every file is uploaded and shared, just before the message is posted, so a refusal anywhere leaves no chat behind.
  It's a `POST /chats` of type `oneOnOne` or `group` with each of you as an `aadUserConversationMember`, an owner (a
  guest as a guest, as Graph requires), and **no name unless `--topic`** (a group chat only; ignored, with a note, if
  the chat exists). A refusal stops it with nothing posted, saying which files are already uploaded; a create whose
  answer never came isn't sent again (a second run finds the chat if it was made).
- **Recorded as `post --chat`** (target `(chat)` and the chat's id), so the same file to the same people again is
  refused with a pointer to `edit` (or `--again`), and `edit` changes the message later from the same file.
- **`--attach`** works exactly as with `--chat`: the files are shared with the chat's members (here, the people named).

## The markdown it understands

A deliberate small subset, so what you see in the file is what the chat shows:

| In the file | In Teams |
|---|---|
| Each line of text (blank lines between them or not) | A paragraph |
| `# Heading` (any level) | A bold paragraph |
| `- item` or `* item` | A bulleted list |
| `1. item` (or `1)`) | A numbered list |
| Two more spaces of indent (a tab counts as two) | One level of nesting, inside the item above |
| An indented line under a bullet that isn't a bullet | Carries on that bullet |
| `**bold**`, `*italic*` or `_italic_`, `` `code` `` | Bold, italic, code |
| `[text](https://...)` | A link (`http`, `https` and `mailto` only; anything else shows as typed) |
| A bare URL, or `<https://...>` | A link, the URL as its text (punctuation ending the sentence left out). Teams links a URL only when someone types it, not in a message posted through Graph |

- **Everything else is HTML-escaped**, so `<`, `>` and `&` show as typed.
- A blank line between bullets doesn't end the list; a line of plain text does. Switching between
  bullets and numbers at the same level starts a new list.
- An indent deeper than one level below the bullet above nests one level, not more.
- `snake_case_names` and `2 * 3 * 4` aren't italics: emphasis needs a non-word character either side.
- **Frontmatter** (a leading `---` ... `---` block) is dropped when `strip_frontmatter` is on, so
  notes for yourself can sit there. Trailing blank lines are dropped.
- **The draft marker anywhere in the file, frontmatter included, refuses it**, before anything is
  sent: take the marker off once the message is approved.

**@Everyone** (a target with `mention = "everyone"`): the message starts with
`<at id="0">Everyone</at>` followed by a space, in the first paragraph (or in a paragraph of its own
if the message starts with a list), with the mention of the whole chat:

```json
"mentions": [{ "id": 0, "mentionText": "Everyone",
  "mentioned": { "conversation": { "id": "<chat id>", "displayName": "Everyone", "conversationIdentityType": "chat" } } }]
```

That's exactly how Teams stores an @Everyone typed by hand, so everyone in the chat is notified.

## Safety

- **Preview by default.** Without `--yes`, `post` and `reply` show where it's going and the message
  as plain text (what the chat will show), and `edit` a line diff of the message in Teams against
  the file, then what the write door would do. Nothing is sent. `unanswered`, `quiet`, `from` and `show` only read.
- **The write door holds before anything leaves**: a pause, a need-to-know term, a personnel marker, a secret, a
  draft or a file it can't read is exit 2 with nothing uploaded, created or sent (see Pause and the outbound guard).
- **A file is posted once per target.** Every post is recorded in the state file (the file's full
  path, target, chat, message id, created time and a SHA-256 of the HTML sent). Posting the same file
  to the same target again is refused, with a pointer to `edit`; `--again` posts it anyway. Two runs
  at once wait for each other, so they can't both decide a file hasn't been posted.
- **A file is sent as a reply once per chat.** A reply is recorded the same way (target `(reply)`,
  the chat, and the quoted message as `reply_to`); a file already sent to that chat, by `reply` or
  `post`, is refused unless `--again`. So is a `post --chat` or `post --people` (target `(chat)`, with the attached files' OneDrive
  items and names, in order, as the lists `attachments` and `attachment_names`; a record with a single
  `attachment` and `attachment_name` is read as a list of one).
- **A change is never sent twice.** A post or an edit is sent again only after a 429 (refused before
  it was looked at) or a connection that never opened. After a timeout, a dropped connection or a
  5xx it may have been applied, so it isn't resent: the run stops, says so, and exits 1. A post or reply whose
  answer was lost is recorded as `unknown`, so the next `post` or `reply` of that file there is
  refused until you've looked (`show <target or chat id>`). An edit whose answer was lost is recorded as unconfirmed (`edit_unknown`, the
  SHA-256 of what was sent) and `show <target> <id>` tells you whether it landed; the next `edit`
  of that file reads the message first, and if it already reads as the file, records the edit as
  done and sends nothing. A 4xx is a refusal: nothing changed and nothing is recorded. Reads are
  retried after a 429, a 5xx or a dropped connection (three tries in all), honouring Graph's `Retry-After` up to a
  minute a try. From 0.8.1 the tools share a cap of three Outlook requests in flight at once (background-tools-lib's);
  teams-post calls only chats and OneDrive, which aren't Outlook's, so it's never held by it.
- **Every post, reply and edit is read back.** The message must have the same number of list items
  and paragraphs as was sent, the @Everyone mention when one was sent, a reply's quote when it
  quoted a message, and every attached file; otherwise it says what differs
  and exits 1. A message just posted can answer "not found" for a moment, so the read waits a few
  seconds for it.
- **The log** (`log_file`) records each post, reply and edit by target or chat and message id (and the
  attached files' names), not the text, with any need-to-know term redacted to its alias; and each hold and override
  by kind, alias and rule id.

## Building

It's .NET 11, published as Native AOT. It needs [background-tools-lib](https://github.com/gareth-jones-zen/background-tools-lib)
checked out beside this repository (or set the `BackgroundToolsLib` property to a checkout elsewhere), then:

```
dotnet test -c Release
dotnet publish src/TeamsPost.Console -c Release -r win-x64 -o out
```

The tests run the real Graph client against a fake Teams (and OneDrive) behind a fake HTTP handler, which can lose
an answer, fail a write, refuse Files.ReadWrite or the lookup permission, refuse an upload, take a large file in parts through an upload session
(and fail a part, lose a part's answer or refuse it), fail a share for someone, not resolve someone whose
account is gone, look people up in a directory, create a chat (or refuse to, or lose the answer), throttle a read, hold system events (as Microsoft's documentation gives them), ignore the `Prefer`
header, or store a message differently from how it was sent. The write door's tests pause (soft, hard, another
tool's, a broken file) and give the guard a fictional need-to-know term, then check nothing was written, the exit
code, the review items and the journal, and that the term is nowhere in the console, the log, the queue or the journal. Nothing is ever posted, uploaded or shared for real. A tag `v*` builds and
publishes a release.
