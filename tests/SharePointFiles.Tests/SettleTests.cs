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

    [Fact]
    public void Settle_minutes_is_a_known_setting() => Assert.Contains("settle_minutes", Config.KnownKeys);
}
