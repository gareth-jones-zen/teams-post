using System.Globalization;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;

namespace TeamsPost;

/// <summary>What a chat's system event was, in words, from the message's eventDetail (keyed on its @odata.type, such as
/// #microsoft.graph.callRecordingEventMessageDetail). Chat events get words; any other type, including one Microsoft
/// adds later, prints its own name trimmed ("tabUpdated"). Nothing here throws: a detail that can't be read is
/// "system event".</summary>
public static partial class Events
{
    /// <summary>A system message whose detail is missing or can't be read.</summary>
    public const string Unknown = "system event";

    private const string TypePrefix = "#microsoft.graph.";
    private const string TypeSuffix = "EventMessageDetail";

    /// <summary>The words for show's heading; one line, never empty.</summary>
    public static string Describe(JsonObject? detail)
    {
        if (detail is null)
            return Unknown;
        try
        {
            return OneLine(Words(detail)) is { Length: > 0 } words ? words : Unknown;
        }
        catch (Exception)
        {
            // a field of the wrong kind (a number where a name should be, an object where a list should be)
            return Unknown;
        }
    }

    /// <summary>Who started the event, when Graph names them (it often doesn't); else null.</summary>
    public static string? Initiator(JsonObject? detail)
    {
        try
        {
            return detail?["initiator"] is JsonObject initiator ? NameOf(initiator) : null;
        }
        catch (Exception)
        {
            return null;
        }
    }

    /// <summary>The event's type without Graph's wrapping: "callRecording" for
    /// "#microsoft.graph.callRecordingEventMessageDetail"; null when there's none.</summary>
    public static string? TypeOf(JsonObject? detail)
    {
        try
        {
            if ((string?)detail?["@odata.type"] is not { } type)
                return null;
            type = type.Trim();
            if (type.StartsWith(TypePrefix, StringComparison.OrdinalIgnoreCase))
                type = type[TypePrefix.Length..];
            else
                type = type.TrimStart('#');
            if (type.Length > TypeSuffix.Length && type.EndsWith(TypeSuffix, StringComparison.OrdinalIgnoreCase))
                type = type[..^TypeSuffix.Length];
            return type.Length == 0 ? null : type;
        }
        catch (Exception)
        {
            return null;
        }
    }

    private static string Words(JsonObject detail)
    {
        if (TypeOf(detail) is not { } type)
            return Unknown;
        switch (type)
        {
            case "callRecording":
                return Recording(detail);
            case "callTranscript":
                return "transcript available";
            case "callStarted":
                return (string?)detail["callEventType"] switch
                {
                    null or "call" => "call started",
                    "meeting" => "meeting started",
                    "screenShare" => "screen share started",
                    var other => $"call started ({other})",
                };
            case "callEnded":
            {
                var words = "call ended";
                if (Duration((string?)detail["callDuration"]) is { } lasted)
                    words += ", " + lasted;
                if (detail["callParticipants"] is JsonArray { Count: > 0 } participants)
                    words += ", " + People(participants.Count);
                return words;
            }
            case "membersAdded":
                return ByInitiator(detail, "added");
            case "membersDeleted":
                return ByInitiator(detail, "removed");
            case "membersJoined":
                return $"{Members(detail)} joined";
            case "membersLeft":
                return $"{Members(detail)} left";
            case "chatRenamed":
                return (string?)detail["chatDisplayName"] is { Length: > 0 } name ? $"chat renamed to \"{name}\"" : "chat renamed";
            case "messagePinned":
                return "message pinned";
            case "messageUnpinned":
                return "message unpinned";
            case "meetingPolicyUpdated":
                return "meeting chat settings changed";
            case "teamsAppInstalled":
                return App(detail, "added");
            case "teamsAppRemoved":
                return App(detail, "removed");
            case "teamsAppUpgraded":
                return App(detail, "updated");
            default:
                return type;
        }
    }

    private static string Recording(JsonObject detail)
    {
        switch ((string?)detail["callRecordingStatus"])
        {
            case "success":
            {
                var words = "recording available";
                if (Duration((string?)detail["callRecordingDuration"]) is { } lasted)
                    words += ", " + lasted;
                if ((string?)detail["callRecordingDisplayName"] is { Length: > 0 } name)
                    words += ": " + name;
                return words;
            }
            case "failure":
                return "recording failed";
            case "initial":
                return "recording started";
            case "chunkFinished":
                return "recording in progress";
            case { Length: > 0 } other:
                return $"recording ({other})";
            default:
                return "recording";
        }
    }

    /// <summary>"Sam added Alex, Jo"; with no initiator named, "Alex, Jo added" or "2 people added".</summary>
    private static string ByInitiator(JsonObject detail, string verb) =>
        (detail["initiator"] is JsonObject initiator ? NameOf(initiator) : null) is { } who
            ? $"{who} {verb} {Members(detail)}"
            : $"{Members(detail)} {verb}";

    /// <summary>The members' names, or how many there are when Graph left any name out.</summary>
    private static string Members(JsonObject detail)
    {
        var members = detail["members"] switch
        {
            JsonArray list => list,
            null => [],
            _ => throw new InvalidOperationException("members isn't a list"),
        };
        var names = members.Select(m => (string?)m?["displayName"]).ToList();
        return names.Count > 0 && names.All(n => !string.IsNullOrWhiteSpace(n)) ? string.Join(", ", names) : People(names.Count);
    }

    private static string People(int count) => count == 1 ? "1 person" : $"{count.ToString(CultureInfo.InvariantCulture)} people";

    private static string App(JsonObject detail, string verb) =>
        (string?)detail["teamsAppDisplayName"] is { Length: > 0 } name ? $"app {verb}: {name}" : $"app {verb}";

    /// <summary>A person or app in an identity set, by display name; null when Graph gave none.</summary>
    private static string? NameOf(JsonObject identity)
    {
        var name = (string?)identity["user"]?["displayName"] ?? (string?)identity["application"]?["displayName"];
        return string.IsNullOrWhiteSpace(name) ? null : OneLine(name);
    }

    [GeneratedRegex(@"^P(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)M)?(?:(\d+(?:\.\d+)?)S)?)?\z", RegexOptions.CultureInvariant)]
    private static partial Regex Iso8601();

    /// <summary>An ISO 8601 duration ("PT40M19.26S") rounded to minutes ("40 min"); under a minute, seconds ("59 s");
    /// null when it can't be read.</summary>
    internal static string? Duration(string? iso)
    {
        if (string.IsNullOrWhiteSpace(iso) || Iso8601().Match(iso.Trim()) is not { Success: true } match)
            return null;
        if (!match.Groups.Cast<Group>().Skip(1).Any(g => g.Success))
            return null;   // "P" or "PT": nothing in it
        double Part(int group) => match.Groups[group].Success
            && double.TryParse(match.Groups[group].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var value) ? value : 0;
        var seconds = Part(1) * 86400 + Part(2) * 3600 + Part(3) * 60 + Part(4);
        if (double.IsNaN(seconds) || double.IsInfinity(seconds) || seconds > int.MaxValue)
            return null;
        return seconds < 59.5
            ? $"{((int)Math.Round(seconds, MidpointRounding.AwayFromZero)).ToString(CultureInfo.InvariantCulture)} s"
            : $"{((long)Math.Round(seconds / 60, MidpointRounding.AwayFromZero)).ToString(CultureInfo.InvariantCulture)} min";
    }

    [GeneratedRegex(@"[\s\p{C}]+", RegexOptions.CultureInvariant)]
    private static partial Regex Gaps();

    /// <summary>The heading is one line, whatever a file or chat name holds.</summary>
    private static string OneLine(string text) => Gaps().Replace(text, " ").Trim();
}
