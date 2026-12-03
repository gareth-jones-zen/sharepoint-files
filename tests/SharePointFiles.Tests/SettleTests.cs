using System.Net;
using System.Net.Http;
using System.Net.Sockets;
using System.Runtime.CompilerServices;
using M365Graph;
using WinBackground;

namespace SharePointFiles.Tests;

/// <summary>No test depends on when the machine running it woke: the task's runs see no wake unless a test gives one.</summary>
internal static class NoWakeForTests
{
    [ModuleInitializer]
    internal static void Init() => Cli.SettleSource = new Settling(new FakeWakes(null), cacheFor: TimeSpan.Zero);
}

/// <summary>Wakes and the logon as a test says.</summary>
public sealed class FakeWakes(DateTime? wakeUtc) : IWakeSource
{
    public DateTime? LastWakeUtc() => wakeUtc;

    public DateTime? LogonUtc() => null;
}

/// <summary>0.2.0: the task's run just after a wake retries quietly, and counts and notifies only a failure that lasts.</summary>
public sealed class SettleTests
{
    private static readonly DateTime Wake = new(2026, 12, 1, 7, 45, 0, DateTimeKind.Utc);

    private static (Sandbox Box, List<TimeSpan> Waits) Box(DateTime wake, Exception failure, int failingTries)
    {
        var box = new Sandbox();
        var utc = Wake.AddSeconds(40);
        var waits = new List<TimeSpan>();
        box.Files.ListFails = failure;
        box.Settle = new SettleOptions
        {
            Window = TimeSpan.FromMinutes(5),
            Settling = new Settling(new FakeWakes(wake), () => utc, TimeSpan.Zero),
            Delay = (wait, _) =>
            {
                utc += wait;
                waits.Add(wait);
                if (waits.Count >= failingTries)
                    box.Files.ListFails = null;   // ready now
                return Task.CompletedTask;
            },
        };
        return (box, waits);
    }

    private static Exception Offline() =>
        new HttpRequestException(HttpRequestError.NameResolutionError, "No such host is known.", new SocketException(11001));

    [Fact]
    public void A_network_failure_just_after_waking_is_held_and_the_retry_works()
    {
        var (box, waits) = Box(Wake, Offline(), failingTries: 2);
        using (box)
        {
            Assert.Equal(0, box.Run("run"));
            Assert.Equal([TimeSpan.FromSeconds(15), TimeSpan.FromSeconds(30)], waits);
            Assert.Empty(box.Notified);
            Assert.Contains("settle: run worked on try 3", File.ReadAllText(Path.Combine(box.Root, "log.txt")), StringComparison.Ordinal);
        }
    }

    [Fact]
    public void A_sign_in_failure_that_lasts_past_the_window_is_notified_once_with_the_note()
    {
        var (box, waits) = Box(Wake, new SignInNeededException("No cached sign-in. At a console, run: sharepoint-files sign-in"), int.MaxValue);
        using (box)
        {
            Assert.NotEqual(0, box.Run("run"));
            Assert.True(waits.Count > 2);
            var note = Assert.Single(box.Notified);
            Assert.Contains(" (also failing since " + Wake.AddSeconds(40).ToLocalTime().ToString("HH:mm") + ", just after waking)", note, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void Outside_the_window_a_failure_is_handled_at_once()
    {
        var (box, waits) = Box(Wake.AddMinutes(-20), Offline(), int.MaxValue);
        using (box)
        {
            Assert.Equal(1, box.Run("run"));
            Assert.Empty(waits);
        }
    }

    private static GraphRequestException Throttled() =>
        new(HttpStatusCode.TooManyRequests, "GET", "https://graph.microsoft.com/v1.0/shares/u!x/driveItem",
            "{\"error\":{\"code\":\"TooManyRequests\",\"message\":\"Too many requests\"}}");

    [Fact]
    public void Graph_throttling_a_folder_just_after_waking_is_held_and_the_retry_works()
    {
        // 0.3.2 (background-tools-lib e359e59): a 429 is Transient's Throttled, so Settle holds it like the network,
        // and it's not taken for a folder the person can't read.
        var (box, waits) = Box(Wake, Throttled(), failingTries: 2);
        using (box)
        {
            Assert.Equal(0, box.Run("run"));
            Assert.Equal([TimeSpan.FromSeconds(15), TimeSpan.FromSeconds(30)], waits);
            Assert.Empty(box.Notified);
            Assert.Empty(box.Items());
            var log = File.ReadAllText(Path.Combine(box.Root, "log.txt"));
            Assert.Contains("(throttled: ", log, StringComparison.Ordinal);
            Assert.Contains("settle: run worked on try 3", log, StringComparison.Ordinal);
            Assert.DoesNotContain("access refused", log, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void Graph_throttling_a_download_just_after_waking_is_held_not_recorded_as_the_files_problem()
    {
        var (box, waits) = Box(Wake, Throttled(), failingTries: 1);
        using (box)
        {
            box.Files.ListFails = null;
            box.Files.ContentFails = Throttled();
            box.Files.Add(Sandbox.Page, "Monthly-Update---Nov.pptx", PptxBuilder.Monthly("Update Nov 2026"), new DateTimeOffset(2026, 11, 20, 9, 0, 0, TimeSpan.Zero));
            var settle = box.Settle!;
            box.Settle = new SettleOptions
            {
                Window = settle.Window,
                Settling = settle.Settling,
                Delay = async (wait, cancel) =>
                {
                    await settle.Delay!(wait, cancel);
                    box.Files.ContentFails = null;   // Graph lets it through now
                },
            };
            Assert.Equal(0, box.Run("run"));
            Assert.Equal([TimeSpan.FromSeconds(15)], waits);
            Assert.Empty(box.Notified);
            Assert.Contains("Monthly-Update---Nov.pptx", box.Files.Downloads);
            Assert.Contains("title:", box.Markdown("2026-11"), StringComparison.Ordinal);
            var log = File.ReadAllText(Path.Combine(box.Root, "log.txt"));
            Assert.Contains("settle: held, not notified: ", log, StringComparison.Ordinal);
            Assert.DoesNotContain("Monthly-Update---Nov.pptx failed", log, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void A_throttled_download_keeps_graphs_retry_after_so_a_503_counts_as_throttling()
    {
        var handler = new Busy();
        var client = new GraphClient(new GraphClientOptions { Log = _ => { } }, handler,
            token: (_, _) => Task.FromResult("t"), delay: (_, _) => Task.CompletedTask);
        var files = new GraphFiles(client, "Files.ReadWrite.All");
        var file = new RemoteFile("drive1", "item1", "deck.pptx", 1, null, null, null, "");
        var error = Assert.Throws<GraphRequestException>(() => files.Content(file));
        Assert.Equal(HttpStatusCode.ServiceUnavailable, error.Status);
        Assert.Equal(TimeSpan.FromSeconds(30), error.RetryAfter);
        Assert.True(error.Throttled);
        Assert.Equal(TransientKind.Throttled, Transient.Kind(error));
    }

    /// <summary>Graph answering every request 503 with a Retry-After: throttling, not an outage.</summary>
    private sealed class Busy : HttpMessageHandler
    {
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancel)
        {
            var reply = new HttpResponseMessage(HttpStatusCode.ServiceUnavailable) { Content = new StringContent("{\"error\":{\"code\":\"serviceNotAvailable\"}}") };
            reply.Headers.RetryAfter = new System.Net.Http.Headers.RetryConditionHeaderValue(TimeSpan.FromSeconds(30));
            return Task.FromResult(reply);
        }
    }

    [Fact]
    public void Settle_minutes_is_a_known_setting() => Assert.Contains("settle_minutes", Config.KnownKeys);
}
