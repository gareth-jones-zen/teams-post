namespace TeamsPost.Tests;

/// <summary>Settings that name a shared base file (base = "base-config.toml").</summary>
public sealed class BaseSettingsTests : IDisposable
{
    private readonly string dir = TestTemp.NewFolder("base");

    private const string Base = """
        login_hint = "me@example.com"
        tenant = "contoso"
        msal_cache = "%EA_LOCAL%/msal-cache.json"
        time_zone = "GMT Standard Time"
        pause_file = "%EA_LOCAL%/pause.json"
        journal_file = "%EA_LOCAL%/journal.jsonl"
        org_domains = ["example.com", "Example.org"]

        [paths]
        EA_LOCAL = "C:/Users/me/AppData/Local/claude-ea"

        [target.base]
        chat = "19:base@thread.v2"

        [git]
        push = true

        [review]
        file = "%EA_LOCAL%/pending.json"
        lock = "claude-ea-pending"
        """;

    public BaseSettingsTests() => File.WriteAllText(Path.Combine(dir, "base-config.toml"), Base);

    public void Dispose() => TestTemp.Delete(dir);

    private static string? Env(string name) => name == "LOCALAPPDATA" ? @"C:\Users\me\AppData\Local" : null;

    private Config Load(string text)
    {
        var path = Path.Combine(dir, "teams-post.toml");
        File.WriteAllText(path, text);
        return Config.Load(path, Env);
    }

    [Fact]
    public void Shared_sign_in_and_paths_come_from_the_base()
    {
        var config = Load("base = \"base-config.toml\"\nstate_file = \"%EA_LOCAL%/teams-post.json\"\n");
        Assert.Equal("me@example.com", config.LoginHint);
        Assert.Equal("contoso", config.Tenant);
        Assert.Equal(@"C:\Users\me\AppData\Local\claude-ea\msal-cache.json", config.MsalCache);
        Assert.Equal(@"C:\Users\me\AppData\Local\claude-ea\teams-post.json", config.StateFile);
        Assert.Equal(@"C:\Users\me\AppData\Local\teams-post\teams-post.log", config.LogFile);   // time_zone, [git]: not ours, left out
    }

    [Fact]
    public void The_tools_own_settings_win()
    {
        var config = Load("base = \"base-config.toml\"\nlogin_hint = \"own@example.com\"\ntenant = \"own\"\n");
        Assert.Equal("own@example.com", config.LoginHint);
        Assert.Equal("own", config.Tenant);
    }

    [Fact]
    public void Targets_apply_only_where_the_tool_has_the_section()
    {
        Assert.Empty(Load("base = \"base-config.toml\"\n").Targets);
        var config = Load("base = \"base-config.toml\"\n[target.mine]\nchat = \"19:mine@thread.v2\"\n");
        Assert.Equal("19:mine@thread.v2", config.TargetNamed("mine").ChatId);
        Assert.Equal("19:base@thread.v2", config.TargetNamed("base").ChatId);
    }

    [Fact]
    public void The_write_doors_settings_come_from_the_base_and_review_only_with_the_section()
    {
        var config = Load("base = \"base-config.toml\"\n");
        Assert.Equal(@"C:\Users\me\AppData\Local\claude-ea\pause.json", config.PauseFile);
        Assert.Equal(@"C:\Users\me\AppData\Local\claude-ea\journal.jsonl", config.JournalFile);
        Assert.Equal(["example.com", "example.org"], config.OrgDomains);
        Assert.Equal(Path.GetDirectoryName(dir), config.OwnerFolder);   // the settings folder's parent
        Assert.Null(config.Review);

        // [review] with no source of its own: the base's file and lock, and source teams-post
        var review = Load("base = \"base-config.toml\"\n[review]\n").Review!;
        Assert.Equal(@"C:\Users\me\AppData\Local\claude-ea\pending.json", review.File);
        Assert.Equal(("teams-post", "claude-ea-pending"), (review.Source, review.Lock));
    }

    [Fact]
    public void A_missing_base_is_a_settings_error()
    {
        var error = Assert.Throws<UsageException>(() => Load("base = \"nope.toml\"\n"));
        Assert.Contains("doesn't exist", error.Message);
        Assert.Contains("nope.toml", error.Message);
    }
}
