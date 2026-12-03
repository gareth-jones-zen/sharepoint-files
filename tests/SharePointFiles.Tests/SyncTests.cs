using System.Diagnostics;
using System.Net;
using System.Text.Json.Nodes;
using M365Graph;

namespace SharePointFiles.Tests;

/// <summary>A temporary folder with settings, a fake Graph and a fake claude-headless.</summary>
public sealed class Sandbox : IDisposable
{
    public const string Page = "https://example.sharepoint.com/sites/Team/SiteAssets/SitePages/Monthly-Update";
    public const string Archive = "https://example.sharepoint.com/sites/Team/Shared Documents/Archive";
    public const string TeamArchive = "https://example.sharepoint.com/sites/Other/Shared Documents/Archive";

    public string Root { get; } = Path.Combine(Path.GetTempPath(), "spf-tests-" + Guid.NewGuid().ToString("N"));
    public string ConfigPath => Path.Combine(Root, "config", "sharepoint-files.toml");
    public string Originals => Path.Combine(Root, "originals");
    public string Reports => Path.Combine(Root, "reports", "monthly");
    public string Queue => Path.Combine(Root, "pending.json");
    public string State => Path.Combine(Root, "state.json");
    public StringWriter Out { get; } = new();
    public StringWriter Err { get; } = new();
    public FakeFiles Files { get; } = new();
    public List<string> Shelled { get; } = [];
    public List<string> Notified { get; } = [];
    public DateTime Now { get; set; } = new(2026, 12, 1, 7, 45, 0);
    public WinBackground.SettleOptions? Settle { get; set; }

    public Sandbox(string extra = "", string source = "")
    {
        Directory.CreateDirectory(Path.Combine(Root, "config"));
        File.WriteAllText(ConfigPath, $$"""
            log_file = "../log.txt"
            state_file = "../state.json"
            journal_file = "../journal.jsonl"

            [[source]]
            name = "monthly"
            page = "https://example.sharepoint.com/sites/Team/SitePages/Monthly-Update.aspx"
            folders = [
              { url = "{{Page}}", label = "the page's folder" },
              "{{Archive}}",
              { url = "{{TeamArchive}}", label = "the team archive", note = "from the team archive, not published" },
            ]
            match = '(?i)monthly'
            exclude = '(?i)\btest\b'
            drop = ['(?i)^classified']
            originals = "../originals"
            folder = "../reports/monthly"
            since = "2026-01"
            job = "monthly"
            {{source}}

            [claude_headless]
            exe = "../claude-headless.exe"
            config = "claude-headless.toml"
            inputs = "../inputs"

            [review]
            file = "../pending.json"
            source = "sharepoint-files"

            [schedule]
            daily_at = "07:45"
            {{extra}}
            """.Replace("\r\n", "\n"));
        Files.Folders[Page] = [];
        Files.Folders[Archive] = [];
        Files.Folders[TeamArchive] = [];
    }

    public CliHost Host() => new()
    {
        Out = Out,
        Err = Err,
        Env = name => name is "LOCALAPPDATA" or "APPDATA" or "USERPROFILE" ? Root : null,
        Now = () => Now,
        Notify = (title, lines) => Notified.Add(title + ": " + string.Join(" | ", lines)),
        Files = (_, _, _) => Files,
        Shell = (exe, args, _) =>
        {
            Shelled.Add(string.Join(" ", args));
            return (0, "", "");
        },
        Lock = false,
        Interactive = false,
        Settle = Settle,
    };

    public int Run(params string[] args) => Cli.Run(["--config", ConfigPath, .. args], Host());

    public List<JsonObject> Items() =>
        File.Exists(Queue) ? new ReviewQueue.QueueFile(Queue).Items("sharepoint-files").ToList() : [];

    public string Markdown(string period) => File.ReadAllText(Path.Combine(Reports, $"{period}-deck.md"));

    public void Dispose()
    {
        try
        {
            foreach (var f in Directory.EnumerateFiles(Root, "*", SearchOption.AllDirectories))
                File.SetAttributes(f, FileAttributes.Normal);
            Directory.Delete(Root, true);
        }
        catch (Exception error) when (error is IOException or UnauthorizedAccessException)
        {
        }
    }
}

public class SyncTests
{
    private static readonly DateTimeOffset Nov = new(2026, 11, 20, 9, 0, 0, TimeSpan.Zero);

    [Fact]
    public void Plan_reads_each_month_and_judges_the_folders_in_order_writing_nothing()
    {
        using var s = new Sandbox();
        s.Files.Add(Sandbox.Page, "Monthly-Update---Nov.pptx", PptxBuilder.Monthly("Update Nov 2026"), Nov);
        s.Files.Add(Sandbox.Archive, "Monthly Update - Nov.pptx", PptxBuilder.Monthly("Update Nov 2026"), Nov.AddDays(1));
        s.Files.Add(Sandbox.TeamArchive, "Monthly Update - Oct.pptx", PptxBuilder.Monthly("Update Oct 2026"), Nov.AddDays(-30));
        s.Files.Add(Sandbox.TeamArchive, "Monthly Update - Oct v0.pptx", PptxBuilder.Monthly("Update Oct 2026", "draft"), Nov.AddDays(-40));
        s.Files.Add(Sandbox.TeamArchive, "Monthly Update - Oct AI test.pptx", PptxBuilder.Monthly("Update Oct 2026"), Nov);
        s.Files.Add(Sandbox.TeamArchive, "Monthly Update - Jan25.pptx", PptxBuilder.Monthly("Update Jan 2025"), new DateTimeOffset(2025, 1, 20, 0, 0, 0, TimeSpan.Zero));
        s.Files.Add(Sandbox.TeamArchive, "Project pack.pptx", PptxBuilder.Monthly("Update Oct 2026"), Nov);

        Assert.Equal(0, s.Run("plan"));
        var o = s.Out.ToString();
        Assert.Contains("2026-11  new        Monthly-Update---Nov.pptx", o);
        Assert.Contains("2026-11  duplicate  Monthly Update - Nov.pptx", o);
        Assert.Contains("2026-10  new        Monthly Update - Oct.pptx", o);
        Assert.Contains("from the team archive, not published", o);
        Assert.Contains("2026-10  version    Monthly Update - Oct v0.pptx", o);
        Assert.Contains("excluded by name", o);
        Assert.Contains("last changed 2025-01-20, before 2026-01: not read", o);
        Assert.Contains("Project pack.pptx", o);
        Assert.DoesNotContain("Monthly Update - Jan25.pptx", s.Files.Downloads);
        Assert.False(Directory.Exists(s.Originals));
        Assert.False(Directory.Exists(s.Reports));
        Assert.False(File.Exists(s.State));
        Assert.Empty(s.Shelled);
    }

    [Fact]
    public void A_backfill_keeps_the_originals_and_pdfs_and_writes_the_markdown_with_its_record_but_queues_no_summary()
    {
        using var s = new Sandbox();
        s.Files.Add(Sandbox.Page, "Monthly-Update---Nov.pptx", PptxBuilder.Monthly("Update Nov 2026"), Nov);
        s.Files.Add(Sandbox.TeamArchive, "Monthly Update - Jan.pptx", PptxBuilder.Monthly("Update Jan/Feb 2026"), Nov.AddMonths(-9));
        s.Files.Add(Sandbox.TeamArchive, "Monthly Update - Oct v0.pptx", PptxBuilder.Monthly("Update Oct 2026", "draft"), Nov.AddDays(-40));
        s.Files.Add(Sandbox.TeamArchive, "Monthly Update - Oct.pptx", PptxBuilder.Monthly("Update Oct 2026"), Nov.AddDays(-30));

        Assert.Equal(0, s.Run("backfill", "--months", "12"));
        Assert.True(File.Exists(Path.Combine(s.Originals, "2026-11.pptx")));
        Assert.True(File.Exists(Path.Combine(s.Originals, "2026-11.pdf")));
        Assert.True(File.Exists(Path.Combine(s.Originals, "2026-10-v1.pptx")));
        Assert.False(File.Exists(Path.Combine(s.Reports, "2026-01-deck.md")));
        Assert.Empty(Directory.GetFiles(s.Originals, "*.partial"));

        var md = s.Markdown("2026-02");
        Assert.Contains("title: \"Example Ltd Monthly Update\"\nperiod: 2026-02\ncovers: [2026-01, 2026-02]\nfile: \"Monthly Update - Jan.pptx\"\n", md);
        Assert.Contains("from: \"the team archive\"\nnote: \"from the team archive, not published\"\n", md);
        Assert.Contains("source: \"https://example.sharepoint.com/sites/Team/Monthly%20Update%20-%20Jan.pptx\"\n", md);
        Assert.DoesNotContain("?web=1", md);
        Assert.Contains("slides: 2\n", md);
        Assert.Contains("## Slide 2: Summary\n\nAll on track\n", md);
        Assert.Contains("Months between them with no file: 2026-03, 2026-04, 2026-05, 2026-06, 2026-07, 2026-08, 2026-09" + Environment.NewLine, s.Out.ToString());
        Assert.Empty(s.Shelled);

        var state = (JsonObject)JsonNode.Parse(File.ReadAllText(s.State))!;
        Assert.NotNull(state["checked"]);
        Assert.Equal(3, ((JsonObject)state["sources"]!["monthly"]!["periods"]!).Count);
        var journal = File.ReadAllLines(Path.Combine(s.Root, "journal.jsonl"));
        Assert.Equal(3, journal.Length);
        Assert.Contains("\"what\":\"file\"", journal[0]);
    }

    [Fact]
    public void A_run_after_that_queues_the_summary_for_a_new_month_only_and_reads_nothing_twice()
    {
        using var s = new Sandbox();
        s.Files.Add(Sandbox.Page, "Monthly-Update---Oct.pptx", PptxBuilder.Monthly("Update Oct 2026"), Nov.AddDays(-30));
        Assert.Equal(0, s.Run("backfill", "--since", "2026-01"));
        s.Files.Downloads.Clear();

        Assert.Equal(0, s.Run("run"));
        Assert.Empty(s.Files.Downloads);
        Assert.Empty(s.Shelled);

        s.Files.Add(Sandbox.Page, "Monthly-Update---Nov.pptx", PptxBuilder.Monthly("Update Nov 2026"), Nov);
        Assert.Equal(0, s.Run("run"));
        Assert.Equal(["Monthly-Update---Nov.pptx"], s.Files.Downloads);
        var queued = Assert.Single(s.Shelled);
        var inputPath = Path.Combine(s.Root, "inputs", "monthly-2026-11.json");
        Assert.Equal($"--config {Path.Combine(s.Root, "config", "claude-headless.toml").Replace('\\', '/')} queue monthly --input {inputPath}".Replace('\\', '/'),
            queued.Replace('\\', '/'));
        var input = (JsonObject)JsonNode.Parse(File.ReadAllText(inputPath))!;
        Assert.Equal("2026-11", (string?)input["period"]);
        Assert.Equal("2026-11-01T00:00:00+00:00", (string?)input["received"]);
        Assert.Equal("2026-10", (string?)input["previous_period"]);
        Assert.EndsWith("reports/monthly/2026-10-deck.md", (string?)input["previous"]);
        Assert.EndsWith("originals/2026-11.pdf", (string?)input["pdf"]);
    }

    [Fact]
    public void A_deck_replaced_in_place_is_refiled_the_old_kept_and_an_item_says_it_changed_after_its_summary()
    {
        using var s = new Sandbox();
        s.Files.Add(Sandbox.Page, "Monthly-Update---Oct.pptx", PptxBuilder.Monthly("Update Oct 2026"), Nov.AddDays(-30));
        Assert.Equal(0, s.Run("backfill", "--since", "2026-01"));
        s.Files.Add(Sandbox.Page, "Monthly-Update---Nov.pptx", PptxBuilder.Monthly("Update Nov 2026"), Nov, id: "nov", ctag: "c1");
        Assert.Equal(0, s.Run("run"));
        Assert.Single(s.Shelled);

        s.Files.Add(Sandbox.Page, "Monthly-Update---Nov.pptx", PptxBuilder.Monthly("Update Nov 2026", "One item moved to amber"), Nov.AddDays(2), id: "nov", ctag: "c2");
        Assert.Equal(0, s.Run("run"));
        Assert.Single(s.Shelled);
        Assert.True(File.Exists(Path.Combine(s.Originals, "2026-11-v1.pptx")));
        Assert.True(File.Exists(Path.Combine(s.Originals, "2026-11-v1.pdf")));
        var md = s.Markdown("2026-11");
        Assert.Contains("One item moved to amber", md);
        Assert.Contains("replaces: \"Monthly-Update---Nov.pptx (changed 2026-11-20T09:00:00Z), kept as 2026-11-v1.pptx\"", md);
        Assert.Contains(s.Items(), i => (string?)i["type"] == "changed" && (string?)i["period"] == "2026-11");
    }

    [Fact]
    public void The_same_content_under_a_new_tag_is_not_refiled()
    {
        using var s = new Sandbox();
        var bytes = PptxBuilder.Monthly("Update Nov 2026");
        s.Files.Add(Sandbox.Page, "Monthly-Update---Nov.pptx", bytes, Nov, id: "nov", ctag: "c1");
        Assert.Equal(0, s.Run("backfill", "--since", "2026-01"));
        s.Files.Add(Sandbox.Page, "Monthly-Update---Nov.pptx", bytes, Nov, id: "nov", ctag: "c2");
        Assert.Equal(0, s.Run("run"));
        Assert.False(File.Exists(Path.Combine(s.Originals, "2026-11-v1.pptx")));
        Assert.Contains("its tag changed, its content didn't", s.Out.ToString());
    }

    [Fact]
    public void A_month_that_cant_be_read_is_asked_then_filed_once_the_settings_say()
    {
        using var s = new Sandbox();
        s.Files.Add(Sandbox.Page, "Monthly-Update---Special.pptx", PptxBuilder.Monthly("A special edition"), Nov);
        Assert.Equal(0, s.Run("run"));
        Assert.True(File.Exists(Path.Combine(s.Originals, "unknown-Monthly-Update---Special.pptx")));
        var item = Assert.Single(s.Items());
        Assert.Equal("unknown-period", (string?)item["type"]);
        Assert.False(Directory.Exists(s.Reports));

        File.AppendAllText(s.ConfigPath, "");
        var text = File.ReadAllText(s.ConfigPath).Replace("job = \"monthly\"", "job = \"monthly\"\nperiods = { \"Monthly-Update---Special.pptx\" = \"2026-11\" }");
        File.WriteAllText(s.ConfigPath, text);
        Assert.Equal(0, s.Run("run"));
        Assert.Contains("period: 2026-11", s.Markdown("2026-11"));
    }

    [Fact]
    public void Markdown_it_didnt_write_is_left_alone_and_raised()
    {
        using var s = new Sandbox();
        Directory.CreateDirectory(s.Reports);
        File.WriteAllText(Path.Combine(s.Reports, "2026-11-deck.md"), "by hand\n");
        s.Files.Add(Sandbox.Page, "Monthly-Update---Nov.pptx", PptxBuilder.Monthly("Update Nov 2026"), Nov);
        Assert.Equal(1, s.Run("run"));
        Assert.Equal("by hand\n", s.Markdown("2026-11"));
        Assert.Contains(s.Items(), i => (string?)i["type"] == "not-ours");
        Assert.True(File.Exists(Path.Combine(s.Originals, "2026-11.pptx")));
    }

    [Fact]
    public void A_file_over_max_mb_is_not_downloaded_and_raised_once()
    {
        using var s = new Sandbox(source: "max_mb = 0.001");
        s.Files.Add(Sandbox.Page, "Monthly-Update---Nov.pptx", PptxBuilder.Monthly("Update Nov 2026"), Nov);
        Assert.Equal(0, s.Run("run"));
        Assert.Equal(0, s.Run("run"));
        Assert.Empty(s.Files.Downloads);
        Assert.Single(s.Items(), i => (string?)i["type"] == "too-big");
    }

    [Fact]
    public void Without_graphs_pdf_the_markdown_still_stands_and_says_so()
    {
        using var s = new Sandbox();
        s.Files.PdfFails = true;
        s.Files.Add(Sandbox.Page, "Monthly-Update---Nov.pptx", PptxBuilder.Monthly("Update Nov 2026"), Nov);
        Assert.Equal(0, s.Run("run"));
        Assert.Contains("pdf: \"none (Graph 406", s.Markdown("2026-11"));
    }

    [Fact]
    public void A_refused_folder_touches_nothing_and_is_notified_with_the_permission_helpers_words()
    {
        using var s = new Sandbox();
        s.Files.ListFails = new GraphRequestException(HttpStatusCode.Forbidden, "GET", "https://graph.microsoft.com/v1.0/shares/x", "{\"error\":{\"code\":\"accessDenied\",\"message\":\"Access denied\"}}");
        Assert.Equal(2, s.Run("run"));
        Assert.False(Directory.Exists(s.Originals));
        var note = Assert.Single(s.Notified);
        Assert.Contains("Graph refused the folder with 403 accessDenied", note);
        Assert.Equal(2, s.Run("run"));
        Assert.Single(s.Notified);
    }

    [Fact]
    public void A_folder_that_isnt_there_fails_the_source_and_is_notified_on_the_third_run()
    {
        using var s = new Sandbox();
        s.Files.Folders.Remove(Sandbox.Archive);
        s.Files.Add(Sandbox.Page, "Monthly-Update---Nov.pptx", PptxBuilder.Monthly("Update Nov 2026"), Nov);
        Assert.Equal(1, s.Run("run"));
        Assert.Equal(1, s.Run("run"));
        Assert.Empty(s.Notified);
        Assert.Equal(1, s.Run("run"));
        Assert.Single(s.Notified);
        Assert.False(Directory.Exists(s.Reports));
    }

    [Fact]
    public void Summary_queues_the_job_for_a_month_already_filed()
    {
        using var s = new Sandbox();
        s.Files.Add(Sandbox.Page, "Monthly-Update---Nov.pptx", PptxBuilder.Monthly("Update Nov 2026"), Nov);
        Assert.Equal(0, s.Run("backfill", "--months", "3"));
        Assert.Equal(0, s.Run("summary", "monthly", "2026-11", "--dry-run"));
        Assert.Empty(s.Shelled);
        Assert.Contains("\"period\": \"2026-11\"", s.Out.ToString());
        Assert.Equal(0, s.Run("summary", "monthly", "2026-11"));
        Assert.Single(s.Shelled);
        Assert.Equal(2, s.Run("summary", "monthly", "2026-09"));
    }

    [Fact]
    public void Only_the_markdown_written_is_committed()
    {
        if (!GitAvailable())
            return;
        using var s = new Sandbox(extra: "\n[git]\nrepo = \"..\"\n");
        Git(s.Root, "init", "-q", "-b", "main");
        Git(s.Root, "config", "user.email", "test@example.com");
        Git(s.Root, "config", "user.name", "Test");
        File.WriteAllText(Path.Combine(s.Root, "other.md"), "someone's work\n");
        s.Files.Add(Sandbox.Page, "Monthly-Update---Nov.pptx", PptxBuilder.Monthly("Update Nov 2026"), Nov);
        Assert.Equal(0, s.Run("run"));
        var committed = Git(s.Root, "show", "--name-only", "--format=%s", "HEAD").Trim().Split('\n');
        Assert.Equal("File monthly 2026-11 (sharepoint-files)", committed[0]);
        Assert.Equal(["reports/monthly/2026-11-deck.md"], committed.Skip(1).Where(l => l.Length > 0).ToArray());
    }

    private static bool GitAvailable()
    {
        try
        {
            Git(Path.GetTempPath(), "--version");
            return true;
        }
        catch (Exception)
        {
            return false;
        }
    }

    private static string Git(string folder, params string[] args)
    {
        var info = new ProcessStartInfo("git") { WorkingDirectory = folder, RedirectStandardOutput = true, RedirectStandardError = true, UseShellExecute = false };
        foreach (var a in args)
            info.ArgumentList.Add(a);
        using var p = Process.Start(info)!;
        var output = p.StandardOutput.ReadToEnd();
        p.WaitForExit();
        return output;
    }
}

public class ConfigTests
{
    [Theory]
    [InlineData("colour = 1\n", "unknown setting 'colour'")]
    [InlineData("[[source]]\nname = \"x\"\nfolders = [\"https://example.sharepoint.com/a\"]\noriginals = \"o\"\nfolder = \"f\"\nfilename = \"deck.md\"\n", "filename should name the month")]
    [InlineData("[[source]]\nname = \"x\"\nfolders = [\"https://example.sharepoint.com/a\"]\noriginals = \"o\"\nfolder = \"f\"\njob = \"j\"\n", "[claude_headless] needs config")]
    [InlineData("[[source]]\nname = \"x\"\nfolders = [\"https://example.sharepoint.com/a/AllItems.aspx?id=1\"]\noriginals = \"o\"\nfolder = \"f\"\n", "without a query string")]
    [InlineData("[[source]]\nname = \"x\"\nfolders = [\"https://example.sharepoint.com/a\"]\noriginals = \"o\"\nfolder = \"f\"\ntitle = '(?P<month>\\w+)'\n", "named groups month and year")]
    public void Settings_that_cant_be_used_say_why(string toml, string expected)
    {
        var folder = Path.Combine(Path.GetTempPath(), "spf-config-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try
        {
            var path = Path.Combine(folder, "s.toml");
            File.WriteAllText(path, toml);
            var error = Assert.Throws<UsageException>(() => Config.Load(path, _ => null));
            Assert.Contains(expected, error.Message);
        }
        finally
        {
            Directory.Delete(folder, true);
        }
    }

    [Fact]
    public void The_template_loads_and_a_run_with_no_source_yet_is_quiet()
    {
        var folder = Path.Combine(Path.GetTempPath(), "spf-config-" + Guid.NewGuid().ToString("N"));
        try
        {
            var path = Config.CreateDefault(Path.Combine(folder, "config.toml"));
            var config = Config.Load(path, name => name == "LOCALAPPDATA" ? folder : null);
            Assert.Empty(config.Sources);
            Assert.Equal("07:45", config.Schedule.DailyAt);
            var notified = new List<string>();
            var output = new StringWriter();
            var host = new CliHost
            {
                Out = output, Err = output, Env = name => name == "LOCALAPPDATA" ? folder : null, Lock = false, Interactive = false,
                Now = () => new DateTime(2026, 12, 1, 7, 45, 0), Notify = (t, _) => notified.Add(t),
                Files = (_, _, _) => throw new InvalidOperationException("no Graph without a source"),
            };
            Assert.Equal(0, Cli.Run(["--config", path, "run"], host));
            Assert.Contains("nothing to do", output.ToString());
            Assert.Empty(notified);
        }
        finally
        {
            Directory.Delete(folder, true);
        }
    }

    [Fact]
    public void Share_ids_are_unpadded_base64url_of_the_encoded_address()
    {
        Assert.Equal("https://example.sharepoint.com/sites/Team/Shared%20Documents/A",
            GraphFiles.Encoded("https://example.sharepoint.com/sites/Team/Shared Documents/A"));
        Assert.Equal("u!aHR0cHM6Ly9vbmVkcml2ZS5saXZlLmNvbS9yZWRpcj9yZXNpZD0xMjMhNA",
            GraphFiles.ShareId("https://onedrive.live.com/redir?resid=123!4"));
    }
}
