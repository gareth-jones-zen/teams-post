using System.Net.Http;
using M365Graph;
using WinBackground;

namespace TeamsPost.Tests;

/// <summary>0.7.0: a read's network, sign-in or file-lock failure just after a wake is retried quietly; a write
/// never is; settle_minutes is a known setting.</summary>
public class SettleTests
{
    private static readonly DateTime Wake = new(2026, 12, 2, 8, 44, 0, DateTimeKind.Utc);

    /// <summary>Runs teams-post with the machine having woken at <see cref="Wake"/> and "now" starting
    /// <paramref name="after"/> later; the clock moves on by each wait.</summary>
    private static (int Exit, string Err, List<TimeSpan> Waits) Run(Env env, TimeSpan after, Func<GraphClient> graph,
        params string[] args)
    {
        var now = Wake + after;
        var waits = new List<TimeSpan>();
        var err = new StringWriter();
        var exit = Cli.Run(["--config", env.ConfigPath, .. args], new CliHost
        {
            Out = new StringWriter(),
            Err = err,
            Env = env.Variable,
            Graph = _ => graph(),
            Now = () => new DateTimeOffset(2026, 12, 2, 9, 0, 0, TimeSpan.Zero),
            Wait = _ => { },
            RunLock = (_, _) => new MemoryStream(),
            SettleWith = new SettleOptions
            {
                Settling = new Settling(new FakeWakes(Wake), () => now, TimeSpan.Zero),
                Window = TimeSpan.FromMinutes(5),
                Delay = (wait, _) =>
                {
                    waits.Add(wait);
                    now += wait;
                    return Task.CompletedTask;
                },
            },
        });
        return (exit, err.ToString(), waits);
    }

    /// <summary>Throws <paramref name="error"/> the first <paramref name="times"/> calls, then gives the fake.</summary>
    private static Func<GraphClient> FailingFirst(Env env, int times, Func<Exception> error)
    {
        var calls = 0;
        var client = env.Teams.Client();
        return () => calls++ < times ? throw error() : client;
    }

    [Fact]
    public void A_read_that_fails_just_after_a_wake_is_retried_and_works()
    {
        using var env = new Env();
        env.Teams.AddChat(Env.Marketing);
        var (exit, err, waits) = Run(env, TimeSpan.FromSeconds(30),
            FailingFirst(env, 2, () => new SignInNeededException("No cached sign-in (fake)")), "show", "marketing");
        Assert.Equal(0, exit);
        Assert.Equal([TimeSpan.FromSeconds(15), TimeSpan.FromSeconds(30)], waits);
        Assert.Contains("settle: held, not notified: show failed", err);
        Assert.Contains("settle: show worked on try 3", err);
    }

    [Fact]
    public void A_read_still_failing_after_the_window_says_since_when()
    {
        using var env = new Env();
        var (exit, err, waits) = Run(env, TimeSpan.FromSeconds(30),
            FailingFirst(env, 100, () => new HttpRequestException(HttpRequestError.ConnectionError, "no network (fake)")),
            "show", "marketing");
        Assert.Equal(1, exit);
        Assert.NotEmpty(waits);
        Assert.Contains("HttpRequestException: no network (fake) (also failing since", err);
        Assert.Contains("just after waking)", err);
    }

    [Fact]
    public void Outside_the_window_a_read_fails_at_once()
    {
        using var env = new Env();
        var (exit, err, waits) = Run(env, TimeSpan.FromMinutes(20),
            FailingFirst(env, 1, () => new SignInNeededException("At a console, run: teams-post sign-in")), "show", "marketing");
        Assert.Equal(2, exit);
        Assert.Empty(waits);
        Assert.DoesNotContain("settle:", err);
    }

    [Fact]
    public void A_post_for_real_is_never_retried()
    {
        using var env = new Env();
        env.Teams.AddChat(Env.Marketing);
        var (exit, _, waits) = Run(env, TimeSpan.FromSeconds(30),
            FailingFirst(env, 1, () => new HttpRequestException(HttpRequestError.ConnectionError, "no network (fake)")),
            "post", "marketing", env.MessageFile, "--yes");
        Assert.Equal(1, exit);
        Assert.Empty(waits);
        Assert.Empty(env.Teams.Messages);
    }

    [Fact]
    public void A_read_throttled_past_Graphs_tries_just_after_a_wake_is_held_and_works()
    {
        // background-tools-lib e359e59: a 429 that outlasts Graph's tries is a passing failure, held just after a wake
        using var env = new Env();
        env.Teams.AddChat(Env.Marketing);
        env.Teams.ThrottleReads = 3;   // all three of Graph's tries on the first go
        var (exit, err, waits) = Run(env, TimeSpan.FromSeconds(30), FailingFirst(env, 0, () => new InvalidOperationException()), "show", "marketing");
        Assert.Equal(0, exit);
        Assert.Equal([TimeSpan.FromSeconds(15)], waits);
        Assert.Contains("settle: held, not notified: show failed", err);
        Assert.Contains("(throttled:", err);
        Assert.Contains("settle: show worked on try 2", err);
    }

    [Fact]
    public void A_read_throttled_past_the_window_fails_with_Graphs_answer()
    {
        using var env = new Env();
        env.Teams.AddChat(Env.Marketing);
        env.Teams.ThrottleReads = 3;
        var (exit, err, waits) = Run(env, TimeSpan.FromMinutes(20), FailingFirst(env, 0, () => new InvalidOperationException()), "show", "marketing");
        Assert.Equal(1, exit);
        Assert.Empty(waits);
        Assert.Contains("GraphRequestException: Graph 429 TooManyRequests", err);
    }

    [Fact]
    public void Settle_minutes_is_a_known_setting()
    {
        using var env = new Env("settle_minutes = 0\n" + Env.Settings);
        Assert.Equal(0, Config.Load(env.ConfigPath, env.Variable).SettleMinutes);
        using var unset = new Env();
        Assert.Equal(Settling.DefaultMinutes, Config.Load(unset.ConfigPath, unset.Variable).SettleMinutes);
    }

    [Fact]
    public void A_settle_minutes_out_of_range_is_refused()
    {
        using var env = new Env("settle_minutes = 90\n" + Env.Settings);
        var error = Assert.Throws<UsageException>(() => Config.Load(env.ConfigPath, env.Variable));
        Assert.Contains("settle_minutes", error.Message);
    }

    [Fact]
    public void The_record_of_posts_is_replaced_whole()
    {
        using var env = new Env();
        var store = new PostStore(env.Combine("posts.json"));
        store.Add(new PostRecord("a.md", "marketing", Env.Marketing, "1", "2026-12-02T09:00:00Z", "sha", "posted", "2026-12-02T09:00:00Z"));
        store.Add(new PostRecord("b.md", "marketing", Env.Marketing, "2", "2026-12-02T09:01:00Z", "sha", "posted", "2026-12-02T09:01:00Z"));
        Assert.Equal(["a.md", "b.md"], store.Load().Select(r => r.File));
        Assert.Empty(Directory.GetFiles(env.Folder, "posts.json*.tmp"));
    }
}
