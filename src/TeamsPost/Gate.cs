using System.Text;
using ActivityJournal;
using BackgroundTools.Outbound;
using BackgroundTools.WriteDoor;
using WinBackground;

namespace TeamsPost;

/// <summary>
/// The write door for a post, reply or edit (0.12.0): right-hand's pause first, then the outbound guard on exactly what
/// would leave (the message, the attached files, the message file's frontmatter and place), with the chat's members
/// deciding internal or external. Who's sending is <c>--by</c>: <c>hand</c> (a person who ran it with --yes; the default)
/// or <c>auto</c> (another tool running unattended). A soft pause holds only <c>auto</c>; a hard one, or a pause file that
/// won't read, holds both. Anything the guard finds holds the send; by hand, <c>--allow-term ALIAS</c> and
/// <c>--allow ID</c> override one finding on this send, and each override is a journal line. Every hold is exit 2,
/// before anything is uploaded, created or sent.
/// </summary>
public sealed class SendGate
{
    /// <summary>What a send is called in the guard's records.</summary>
    public const string Channel = "teams-chat";

    private readonly Func<DateTimeOffset> now;

    public SendGate(WriteDoor door, Actor by, Allowances allow, Func<DateTimeOffset> now)
    {
        Door = door;
        By = by;
        Allow = allow;
        this.now = now;
    }

    public WriteDoor Door { get; }

    public Actor By { get; }

    public Allowances Allow { get; }

    /// <summary>The door for these settings: the pause file, the guard's tiers in the settings' folder, org_domains,
    /// the owner's folder, the journal and the review queue.</summary>
    public static WriteDoor Open(Config config, Action<string> log, Func<DateTimeOffset> now) => WriteDoor.Open(new DoorOptions
    {
        Tool = Cli.Prog,
        PauseFile = config.PauseFile,
        GuardFolder = config.Folder,
        Guard = new GuardOptions { OrgDomains = config.OrgDomains, OwnerFolder = config.OwnerFolder },
        Journal = config.JournalFile is { } journal ? new Journal(journal) : null,
        Queue = config.Review?.Open(),
        Log = log,
        Clock = now,
    });

    /// <summary>A chat member's address for the guard; someone without one counts as outside the organisation.</summary>
    public const string NoAddress = "(no address)";

    /// <summary>The message as the guard sees it. members null: not known (external). file: the markdown file the
    /// message is (its frontmatter and its place are checked).</summary>
    public OutboundMessage Message(string? destination, IReadOnlyList<ChatMember>? members, string markdown, string file,
        IReadOnlyList<OutboundFile>? attachments = null) => new()
    {
        Tool = Cli.Prog,
        Channel = Channel,
        Destination = destination,
        Recipients = members?.Select(m => m.Email is { Length: > 0 } email ? email : NoAddress).ToList(),
        Body = markdown,
        BodyFormat = TextFormat.Markdown,
        Sources = [PostStore.Normalise(file)],
        Attachments = attachments ?? [],
        By = By,
    };

    /// <summary>The preview's part: what --yes would meet (the pause, the guard's findings, masked), printed; true
    /// when it would be held. Raises and records nothing: nothing is being sent.</summary>
    public bool WouldHold(OutboundMessage message, TextWriter output)
    {
        var at = now();
        var gate = Door.ReadPause().For(Door.Tool, at);
        var held = gate.Holds(By);
        if (gate.Note(By, at) is { } note)
            output.WriteLine(held ? note : note.Replace("this goes because you ran it by hand", "with --yes by hand, this goes", StringComparison.Ordinal));
        if (Door.GuardProblem is { } problem)
        {
            output.WriteLine($"Held, nothing sent: {problem}.");
            return true;
        }
        if (Door.Guard is not { } guard)
            return held;
        Verdict verdict;
        try
        {
            verdict = guard.Check(message);
        }
        catch (Exception error) when (error is not OutOfMemoryException)
        {
            output.WriteLine($"Held, nothing sent: the outbound guard failed ({error.GetType().Name}).");
            return true;
        }
        foreach (var line in verdict.PreviewLines(Allow))
            output.WriteLine(line);
        return held || !verdict.Clear(Allow);
    }

    /// <summary>The send's check at the door, right before the first write (an upload, a new chat, the post).</summary>
    public DoorPass Check(OutboundMessage message, string what) => Door.Check(message, Allow, what);

    /// <summary>Text with every need-to-know term as [its alias]; as it is when there are none.</summary>
    public string Redact(string text) => Door.Guard?.Redact(text) ?? text;
}

/// <summary>A console that never shows a need-to-know term: each whole line written through it is redacted to the
/// terms' aliases first. A partial line waits for its end (or Flush).</summary>
public sealed class RedactingWriter(TextWriter inner, Func<string, string> redact) : TextWriter
{
    private readonly StringBuilder line = new();

    public override Encoding Encoding => inner.Encoding;

    public override void Write(char value)
    {
        if (value == '\n')
        {
            var text = line.ToString();
            line.Clear();
            var cr = text.EndsWith('\r');
            inner.Write(redact(cr ? text[..^1] : text) + (cr ? "\r\n" : "\n"));
            return;
        }
        line.Append(value);
    }

    public override void Write(string? value)
    {
        foreach (var c in value ?? "")
            Write(c);
    }

    public override void WriteLine(string? value)
    {
        Write(value);
        Write(CoreNewLine);
    }

    public override void Flush()
    {
        if (line.Length > 0)
        {
            inner.Write(redact(line.ToString()));
            line.Clear();
        }
        inner.Flush();
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
            Flush();
        base.Dispose(disposing);
    }
}
