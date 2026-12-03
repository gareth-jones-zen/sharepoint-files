using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using ActivityJournal;
using Decks;
using M365Graph;
using WinBackground;

namespace SharePointFiles;

public enum Mode { Plan, Run, Backfill }

/// <summary>What was found for one file, and what was (or would be) done with it.</summary>
public sealed record Finding(string Folder, string Name, long Size, DateTimeOffset? Modified, string? Period, string Status, string? Detail = null)
{
    /// <summary>Every month it covers, when that's more than its period (a combined "Jan/Feb" deck).</summary>
    public IReadOnlyList<string> Covers { get; init; } = [];
}

/// <summary>A source's run: what was found in each folder, the periods filed, the markdown written, and whether
/// anything went wrong.</summary>
public sealed class SourceResult(string name)
{
    public string Name { get; } = name;
    public List<(string Label, string Url, int Files)> Folders { get; } = [];
    public List<Finding> Findings { get; } = [];
    public List<string> Written { get; } = [];
    public List<string> Filed { get; } = [];
    public List<string> Problems { get; } = [];
    public string? Queued { get; set; }
    public string? Note { get; set; }

    /// <summary>Folders the person can't read (0.3.0): skipped, each with why.</summary>
    public List<(string Label, string Reason)> Refused { get; } = [];
}

/// <summary>Fetching, converting and filing one source's files: the folders listed in order of preference, each
/// matching file read once (a new cTag means new content to look at), its period read from its first slide (or a
/// settings rule), the original and Graph's PDF kept outside the repo, the markdown written into it.
/// <paramref name="held"/> says whether a failure would be held by the task's Settle now (passing, just after a wake):
/// such a failure is thrown to it rather than recorded as a file's problem or a missing PDF (0.3.2).</summary>
public sealed class Sync(Config config, IFiles files, CliHost host, Action<string> log, Func<Exception, bool>? held = null)
{
    internal static readonly string[] OfficeTypes = ["pptx", "ppt", "docx", "doc", "xlsx", "xls"];

    private static readonly CultureInfo En = CultureInfo.InvariantCulture;

    /// <summary>A file known from an earlier run, with its preference (its folder's place in the list).</summary>
    private sealed record Candidate(int Index, FolderSetting Folder, RemoteFile File);

    public SourceResult Process(Source source, JsonObject state, Mode mode, string? since)
    {
        var result = new SourceResult(source.Name);
        var sources = state["sources"] as JsonObject ?? (JsonObject)(state["sources"] = new JsonObject());
        var st = sources[source.Name] as JsonObject ?? (JsonObject)(sources[source.Name] = new JsonObject());
        var known = st["files"] as JsonObject ?? (JsonObject)(st["files"] = new JsonObject());
        var periods = st["periods"] as JsonObject ?? (JsonObject)(st["periods"] = new JsonObject());
        var hadFiled = periods.Count > 0;
        var latestBefore = periods.Select(p => p.Key).DefaultIfEmpty("").Max(StringComparer.Ordinal)!;

        // Every folder is listed before anything is judged: a folder that can't be read would let a less preferred
        // folder's copy win, so then nothing is done for this source. The exception (0.3.0) is a folder the person
        // can't read (Graph's 403 with the permission held, or a 404): skipped, and the source reads what it can, so
        // someone who can open only the archive still gets its decks; when the folder can be read again, its copy
        // replaces a less preferred one as usual. If no folder can be read, nothing is done.
        var candidates = new List<Candidate>();
        for (var i = 0; i < source.Folders.Count; i++)
        {
            var folder = source.Folders[i];
            IReadOnlyList<RemoteFile> listed;
            try
            {
                listed = files.List(files.Resolve(folder.Url));
            }
            catch (Exception error) when (error is GraphRequestException && AccessRefusal.Reason(error, files.Explain(error)) is { } why)
            {
                result.Refused.Add((folder.Label, why));
                continue;
            }
            result.Folders.Add((folder.Label, folder.Url, listed.Count));
            foreach (var file in listed.OrderBy(f => f.Name, StringComparer.OrdinalIgnoreCase))
            {
                var why = !source.Types.Contains(file.Extension) ? $"not a {string.Join(" or ", source.Types)} file"
                    : source.Match is { } m && !m.IsMatch(file.Name) ? "name doesn't match"
                    : source.Exclude is { } x && x.IsMatch(file.Name) ? "excluded by name"
                    : null;
                if (why is not null)
                    result.Findings.Add(new Finding(folder.Label, file.Name, file.Size, file.Modified, null, "not taken", why));
                else
                    candidates.Add(new Candidate(i, folder, file));
            }
        }

        var newPeriods = new List<string>();
        foreach (var c in candidates.OrderBy(c => c.Index).ThenByDescending(c => c.File.Modified))
        {
            try
            {
                Judge(source, c, known, periods, st, mode, since, result, newPeriods);
            }
            catch (Exception error) when (error is not (SignInNeededException or OperationCanceledException)
                                          && !(error is GraphRequestException g && g.Status is System.Net.HttpStatusCode.Unauthorized or System.Net.HttpStatusCode.Forbidden)
                                          && held?.Invoke(error) != true)
            {
                var what = error is DeckException or IOException or InvalidDataException or GraphRequestException ? error.Message : $"{error.GetType().Name}: {error.Message}";
                result.Findings.Add(new Finding(c.Folder.Label, c.File.Name, c.File.Size, c.File.Modified, null, "failed", what));
                result.Problems.Add($"{c.File.Name}: {what}");
                log($"{source.Name}: {c.File.Name} failed: {what}");
            }
        }

        if (mode == Mode.Plan)
        {
            if (source.Job is not null && newPeriods.Count > 0)
            {
                var newest = newPeriods.Max(StringComparer.Ordinal)!;
                result.Note = !hadFiled || string.CompareOrdinal(newest, latestBefore) > 0
                    ? $"a run would queue job {source.Job} for {newest}{(hadFiled ? "" : " only (a first fill)")}; a backfill queues none"
                    : $"no summary would be queued; `summary {source.Name} {newest}` queues one";
            }
            return result;
        }

        if (result.Written.Count > 0)
            Commit(source, result, mode);

        if (mode == Mode.Run && newPeriods.Count > 0)
        {
            var newest = newPeriods.Max(StringComparer.Ordinal)!;
            if (source.Job is not null)
            {
                // A run's first fill (0.3.0) files every month from since and queues the newest only, so the first
                // summary has the month before to compare with and there's no summary for each backfilled month.
                if (!hadFiled || string.CompareOrdinal(newest, latestBefore) > 0)
                {
                    if (!hadFiled)
                        log($"{source.Name}: {string.Join(", ", newPeriods)} filed with nothing filed before (a first fill): the summary queued for {newest} only");
                    try
                    {
                        QueueJob(source, newest, st);
                        result.Queued = newest;
                    }
                    catch (Exception error) when (error is IOException or InvalidOperationException or TimeoutException or System.ComponentModel.Win32Exception or UnauthorizedAccessException)
                    {
                        result.Problems.Add($"couldn't queue job {source.Job} for {newest}: {error.Message}");
                        log($"{source.Name}: couldn't queue job {source.Job} for {newest}: {error.Message}");
                        Item("queue-failed", new JsonObject
                        {
                            ["title"] = $"{source.Name} {newest}: the summary job couldn't be queued",
                            ["from"] = source.Name, ["period"] = newest, ["error"] = error.Message,
                            ["rerun"] = $"sharepoint-files --config {config.Path} summary {source.Name} {newest}",
                        });
                    }
                }
                else
                    log($"{source.Name}: {string.Join(", ", newPeriods)} filed, none newer than {latestBefore}: no summary queued; `summary {source.Name} {newest}` queues one");
            }
            if (source.Review)
                foreach (var p in newPeriods)
                    Item("new", new JsonObject
                    {
                        ["title"] = $"{source.Name} {p}: filed",
                        ["from"] = source.Name, ["period"] = p,
                        ["markdown"] = (string?)known[(string)periods[p]!]?["markdown"] ?? "",
                    });
        }
        return result;
    }

    private void Judge(Source source, Candidate c, JsonObject known, JsonObject periods, JsonObject st, Mode mode, string? since,
        SourceResult result, List<string> newPeriods)
    {
        var file = c.File;
        var label = c.Folder.Label;
        var record = known[file.Key] as JsonObject;
        var status = (string?)record?["status"];
        var recordedPeriod = (string?)record?["period"];
        Finding Found(string s, string? period, string? detail = null)
        {
            var f = new Finding(label, file.Name, file.Size, file.Modified, period, s, detail);
            result.Findings.Add(f);
            return f;
        }

        // Read once: the same cTag is the same content, unless a setting since then changes how it's judged.
        if (record is not null && (string?)record["ctag"] == file.CTag && status != "failed"
            && !(status == "unknown" && source.Periods.ContainsKey(file.Name))
            && !(status == "old" && since is not null && recordedPeriod is not null && string.CompareOrdinal(recordedPeriod, since) >= 0)
            && !(status == "too-big" && file.Size <= source.MaxMb * 1024 * 1024))
        {
            Found(status ?? "seen", recordedPeriod, status switch
            {
                "filed" => (string?)record["markdown"] is { Length: > 0 } md ? md : "kept",
                "version" => $"an earlier version, kept as {Path.GetFileName((string?)record["original"] ?? "")}",
                "duplicate" => $"a copy of {recordedPeriod}, which a preferred folder has",
                "old" => $"before {since ?? "since"}",
                _ => null,
            });
            return;
        }

        if (since is not null && record is null && file.Modified is { } modified
            && modified < new DateTimeOffset(DateOnly.ParseExact(Period.Before(since, 1) + "-01", "yyyy-MM-dd", En).ToDateTime(TimeOnly.MinValue), TimeSpan.Zero))
        {
            Found("old", null, $"last changed {modified:yyyy-MM-dd}, before {since}: not read");
            return;
        }

        if (file.Size > source.MaxMb * 1024 * 1024)
        {
            Found("too-big", null, $"{Mb(file.Size)}, over max_mb ({source.MaxMb.ToString(En)})");
            if (mode != Mode.Plan)
            {
                known[file.Key] = Record(file, c, "too-big", null);
                Item("too-big", new JsonObject
                {
                    ["title"] = $"{source.Name}: {file.Name} is {Mb(file.Size)}, over max_mb", ["from"] = source.Name,
                    ["file"] = file.Name, ["size_mb"] = Mb(file.Size), ["url"] = Address(file.WebUrl),
                });
            }
            return;
        }

        var bytes = files.Content(file);
        var sha = Convert.ToHexStringLower(SHA256.HashData(bytes));
        if (record is not null && (string?)record["sha256"] == sha && status is "filed" or "version" or "duplicate" or "old")
        {
            record["ctag"] = file.CTag;
            record["etag"] = file.ETag;
            Found(status!, recordedPeriod, "its tag changed, its content didn't");
            return;
        }

        var deck = file.Extension == "pptx" ? Deck.Read(bytes) : null;
        var period = PeriodOf(source, file, deck);
        if (period is null)
        {
            Found("unknown", null, deck is null ? "no month in its name" : "no month on its first slide");
            if (mode != Mode.Plan)
            {
                Directory.CreateDirectory(source.Originals);
                var kept = Path.Combine(source.Originals, "unknown-" + Safe(file.Name));
                Save(kept, bytes);
                known[file.Key] = Record(file, c, "unknown", null, sha, kept);
                Item("unknown-period", new JsonObject
                {
                    ["title"] = $"{source.Name}: which month is {file.Name}?", ["from"] = source.Name, ["file"] = file.Name,
                    ["kept"] = kept, ["url"] = Address(file.WebUrl),
                    ["fix"] = $"add \"{file.Name}\" = \"YYYY-MM\" to the source's periods in {Path.GetFileName(config.Path)}; the next run files it",
                });
            }
            return;
        }

        if (since is not null && string.CompareOrdinal(period.Key, since) < 0)
        {
            Found("old", period.Key, $"before {since}");
            if (mode != Mode.Plan)
                known[file.Key] = Record(file, c, "old", period, sha);
            return;
        }

        var holderKey = (string?)periods[period.Key];
        var holder = holderKey is null ? null : known[holderKey] as JsonObject;
        string decision;
        if (holder is null)
            decision = "new";
        else if (holderKey == file.Key)
            decision = "changed";
        else
        {
            var holderIndex = IndexOf(source, (string?)holder["folder_url"]);
            var holderModified = DateTimeOffset.TryParse((string?)holder["modified"], En, DateTimeStyles.AssumeUniversal, out var hm) ? hm : DateTimeOffset.MinValue;
            if (c.Index < holderIndex || (c.Index == holderIndex && (file.Modified ?? DateTimeOffset.MinValue) > holderModified))
                decision = "replaces";
            else if (c.Index == holderIndex)
                decision = "version";
            else
                decision = "duplicate";
        }

        var holderName = (string?)holder?["name"];
        switch (decision)
        {
            case "duplicate":
                Found("duplicate", period.Key, $"a copy of {period.Key}, which {(string?)holder!["folder"]} has ({holderName})");
                if (mode != Mode.Plan)
                    known[file.Key] = Record(file, c, "duplicate", period, sha);
                return;
            case "version":
                Found("version", period.Key, $"an earlier version of {period.Key} than {holderName}; kept as -vN, not converted");
                if (mode != Mode.Plan)
                {
                    Directory.CreateDirectory(source.Originals);
                    var path = Path.Combine(source.Originals, $"{period.Key}-v{NextVersion(source.Originals, period.Key)}.{file.Extension}");
                    Save(path, bytes);
                    known[file.Key] = Record(file, c, "version", period, sha, path);
                }
                return;
        }

        var verb = decision switch { "new" => mode == Mode.Plan ? "would file" : "filed", "changed" => "changed", _ => "replaces" };
        var detail = decision switch
        {
            "new" => $"{(deck is null ? "" : $"{deck.Slides.Count} slides, ")}{(c.Folder.Note is { } note ? note : $"from {label}")}",
            "changed" => "replaced in place since it was filed: re-fetched, the old original kept as -vN",
            _ => $"preferred to {holderName} ({(string?)holder!["folder"]}), which is kept as -vN",
        };
        var covers = period.Covers.Count > 1 ? $" (covers {period.CoversText})" : "";
        result.Findings.Add(new Finding(label, file.Name, file.Size, file.Modified, period.Key,
            decision == "new" ? (mode == Mode.Plan ? "new" : "filed") : decision, $"{verb}{covers}: {detail}")
        {
            Covers = period.Covers.Select(p => Period.KeyOf(p.Year, p.Month)).ToList(),
        });
        if (mode == Mode.Plan)
        {
            // Later files in this plan are judged against it, as a run would.
            known[file.Key] = Record(file, c, "filed", period, sha);
            periods[period.Key] = file.Key;
            if (decision == "new")
                AddPeriod(newPeriods, period.Key);
            return;
        }

        Keep(source, c, period, bytes, sha, deck, decision, holder, known, periods, st, result);
        if (decision == "new")
            AddPeriod(newPeriods, period.Key);
    }

    private static void AddPeriod(List<string> list, string period)
    {
        if (!list.Contains(period))
            list.Add(period);
    }

    /// <summary>The original and its PDF into originals (an older one moved aside as -vN), the markdown written,
    /// the state updated, the journal told.</summary>
    private void Keep(Source source, Candidate c, Period period, byte[] bytes, string sha, Deck? deck, string decision,
        JsonObject? holder, JsonObject known, JsonObject periods, JsonObject st, SourceResult result)
    {
        var file = c.File;
        Directory.CreateDirectory(source.Originals);
        var main = Path.Combine(source.Originals, $"{period.Key}.{file.Extension}");
        var pdf = Path.Combine(source.Originals, $"{period.Key}.pdf");
        string? replaced = null;
        if (decision is "changed" or "replaces")
        {
            var v = NextVersion(source.Originals, period.Key);
            var oldExt = holder is not null && Path.GetExtension((string?)holder["original"] ?? "") is { Length: > 1 } e ? e : "." + file.Extension;
            var oldMain = Path.Combine(source.Originals, period.Key + oldExt);
            var keptAs = Path.Combine(source.Originals, $"{period.Key}-v{v}{oldExt}");
            if (System.IO.File.Exists(oldMain))
                System.IO.File.Move(oldMain, keptAs);
            if (System.IO.File.Exists(pdf) && file.Extension != "pdf")
                System.IO.File.Move(pdf, Path.Combine(source.Originals, $"{period.Key}-v{v}.pdf"));
            replaced = $"{(string?)holder?["name"]} (changed {(string?)holder?["modified"]}), kept as {Path.GetFileName(keptAs)}";
            if (decision == "replaces" && holder is not null)
            {
                holder["status"] = "version";
                holder["original"] = keptAs;
            }
        }
        Save(main, bytes);

        string? pdfPath = null;
        string? pdfWhy = null;
        if (file.Extension == "pdf")
            pdfPath = main;
        else if (OfficeTypes.Contains(file.Extension))
        {
            try
            {
                Save(pdf, files.Pdf(file));
                pdfPath = pdf;
            }
            catch (Exception error) when ((error is GraphRequestException or IOException or HttpRequestException or TaskCanceledException or TimeoutException)
                                          && held?.Invoke(error) != true)
            {
                pdfWhy = error.Message.Length > 200 ? error.Message[..200] : error.Message;
                log($"{source.Name}: no PDF of {file.Name} ({period.Key}) from Graph: {pdfWhy}");
            }
        }

        string? markdown = null;
        if (deck is not null)
        {
            var path = source.MarkdownPath(period);
            var ours = st["markdown"] as JsonObject ?? (JsonObject)(st["markdown"] = new JsonObject());
            if (System.IO.File.Exists(path) && (string?)ours[period.Key] != Convert.ToHexStringLower(SHA256.HashData(System.IO.File.ReadAllBytes(path))))
            {
                result.Problems.Add($"{Path.GetFileName(path)} is there already and wasn't written by this tool: left alone");
                log($"{source.Name}: {path} is there already and wasn't written by this tool: left alone");
                Item("not-ours", new JsonObject
                {
                    ["title"] = $"{source.Name} {period.Key}: {Path.GetFileName(path)} is there already, not written by sharepoint-files",
                    ["from"] = source.Name, ["period"] = period.Key, ["markdown"] = path, ["original"] = main,
                    ["fix"] = "compare it with the original; delete or rename it and the next run writes it",
                });
            }
            else
            {
                var text = Markdown(source, c, period, deck, sha, main, pdfPath, pdfWhy, replaced);
                Directory.CreateDirectory(Path.GetDirectoryName(path)!);
                var data = new UTF8Encoding(false).GetBytes(text);
                Save(path, data);
                ours[period.Key] = Convert.ToHexStringLower(SHA256.HashData(data));
                markdown = path;
                result.Written.Add(path);
            }
        }

        var record = Record(file, c, "filed", period, sha, main);
        record["pdf"] = pdfPath;
        record["markdown"] = markdown;
        record["title"] = deck?.Slides.FirstOrDefault()?.Title;
        if (replaced is not null)
            record["replaces"] = replaced;
        known[file.Key] = record;
        periods[period.Key] = file.Key;
        result.Filed.Add(period.Key);
        log($"{source.Name}: {decision} {period.Key} from {c.Folder.Label}: {file.Name}{(markdown is null ? "" : $" -> {Path.GetFileName(markdown)}")}{(pdfPath is null ? ", no PDF" : "")}");

        if (decision is "changed" or "replaces" && st["queued"] is JsonObject queued && queued[period.Key] is not null)
            Item("changed", new JsonObject
            {
                ["title"] = $"{source.Name} {period.Key}: the file changed after its summary was queued",
                ["from"] = source.Name, ["period"] = period.Key, ["markdown"] = markdown, ["replaces"] = replaced,
                ["fix"] = "say what changed (git diff of the markdown); the summary isn't rewritten unless asked",
            });

        if (config.JournalFile is not null)
            new Journal(config.JournalFile).TryWrite(new JournalEntry
            {
                Tool = "sharepoint-files",
                What = decision == "new" ? "file" : "refile",
                By = By.Auto,
                Subject = file.Name,
                Rule = source.Name,
                Why = $"{period.Key}, from {c.Folder.Label}" + (replaced is null ? "" : $"; replaces {replaced}"),
                Item = markdown ?? main,
                Sensitivity = Sensitivity.Private,
            }, problem: log);
    }

    private string Markdown(Source source, Candidate c, Period period, Deck deck, string sha, string original, string? pdf, string? pdfWhy, string? replaced)
    {
        var file = c.File;
        var title = deck.Slides.FirstOrDefault()?.Title ?? Path.GetFileNameWithoutExtension(file.Name);
        var b = new StringBuilder();
        b.Append("---\n");
        b.Append("title: ").Append(Quote(title)).Append('\n');
        b.Append("period: ").Append(period.Key).Append('\n');
        if (period.Covers.Count > 1)
            b.Append("covers: [").Append(string.Join(", ", period.Covers.Select(p => Period.KeyOf(p.Year, p.Month)))).Append("]\n");
        b.Append("file: ").Append(Quote(file.Name)).Append('\n');
        b.Append("source: ").Append(Quote(Address(file.WebUrl))).Append('\n');
        b.Append("from: ").Append(Quote(c.Folder.Label)).Append('\n');
        if (c.Folder.Note is { } note)
            b.Append("note: ").Append(Quote(note)).Append('\n');
        if (source.Page is { } page)
            b.Append("page: ").Append(Quote(page)).Append('\n');
        if (file.Modified is { } m)
            b.Append("modified: ").Append(m.UtcDateTime.ToString("yyyy-MM-ddTHH:mm:ssZ", En)).Append('\n');
        b.Append("fetched: ").Append(host.Now().ToString("yyyy-MM-ddTHH:mm:ss", En)).Append('\n');
        b.Append("original: ").Append(Quote(original.Replace('\\', '/'))).Append('\n');
        b.Append("pdf: ").Append(pdf is null ? Quote($"none ({pdfWhy ?? "not converted"})") : Quote(pdf.Replace('\\', '/'))).Append('\n');
        b.Append("sha256: ").Append(sha).Append('\n');
        b.Append("slides: ").Append(deck.Slides.Count.ToString(En)).Append('\n');
        if (replaced is not null)
            b.Append("replaces: ").Append(Quote(replaced)).Append('\n');
        b.Append("written: automatically by sharepoint-files (source ").Append(source.Name).Append(")\n");
        b.Append("---\n\n");
        b.Append("# ").Append(title).Append("\n\n");
        b.Append(DeckMarkdown.Write(deck, source.Drop.Select(d => (Func<string, bool>)(line => d.IsMatch(line))).ToList()));
        return b.ToString();
    }

    /// <summary>A YAML double-quoted string.</summary>
    internal static string Quote(string text) =>
        "\"" + string.Concat(text.Select(ch => ch switch { '\\' => "\\\\", '"' => "\\\"", < ' ' => " ", _ => ch.ToString() })) + "\"";

    private void Commit(Source source, SourceResult result, Mode mode)
    {
        if (config.Git is not { Commit: true } git)
            return;
        var names = result.Filed.Distinct().Order(StringComparer.Ordinal).ToList();
        var subject = $"File {source.Name} {string.Join(", ", names)} ({(mode == Mode.Backfill ? "backfill" : "sharepoint-files")})";
        var body = $"Fetched and converted automatically by sharepoint-files ({Path.GetFileName(config.Path)}).";
        var done = git.Open(log).Commit(RepoCommit.Committer.Message(subject, body, git.Trailers), result.Written, push: git.Push);
        if (done.Error is not null)
        {
            result.Problems.Add($"written, not committed: {done.Error}");
            Item("not-committed", new JsonObject
            {
                ["title"] = $"{source.Name}: filed, not committed", ["from"] = source.Name, ["error"] = done.Error,
                ["files"] = string.Join("; ", result.Written),
            });
        }
    }

    /// <summary>The job's input (the period, its markdown and the last one's, the PDF, the original), written for
    /// claude-headless, and the job put on its queue.</summary>
    public string QueueJob(Source source, string period, JsonObject st, bool dryRun = false)
    {
        var claude = config.ClaudeHeadless ?? throw new UsageException("No [claude_headless] section, so no job can be queued.");
        if (source.Job is null || claude.Config is null)
            throw new UsageException($"[[source]] {source.Name} names no job.");
        var known = st["files"] as JsonObject ?? [];
        var periods = st["periods"] as JsonObject ?? [];
        var key = (string?)periods[period] ?? throw new UsageException($"{source.Name} has nothing filed for {period}.");
        var record = known[key] as JsonObject ?? throw new UsageException($"{source.Name}'s state has no record for {period}.");
        var previous = periods.Select(p => p.Key).Where(p => string.CompareOrdinal(p, period) < 0).DefaultIfEmpty("").Max(StringComparer.Ordinal)!;
        var previousMd = previous.Length > 0 ? (string?)(known[(string)periods[previous]!] as JsonObject)?["markdown"] : null;
        var input = new JsonObject
        {
            ["source"] = source.Name,
            ["period"] = period,
            ["received"] = period + "-01T00:00:00+00:00",
            ["title"] = (string?)record["title"] ?? (string?)record["name"],
            ["file"] = (string?)record["name"],
            ["markdown"] = RepoPath((string?)record["markdown"]),
            ["previous_period"] = previous,
            ["previous"] = RepoPath(previousMd),
            ["pdf"] = ((string?)record["pdf"] ?? "").Replace('\\', '/'),
            ["original"] = ((string?)record["original"] ?? "").Replace('\\', '/'),
            ["url"] = (string?)record["url"],
            ["from"] = (string?)record["folder"],
            ["page"] = source.Page,
        };
        var inputPath = Path.Combine(claude.Inputs, $"{source.Name}-{period}.json");
        if (dryRun)
        {
            host.Out.WriteLine($"Would queue: {claude.Exe} --config {claude.Config} queue {source.Job} --input {inputPath}");
            host.Out.WriteLine(input.ToJsonString(new JsonSerializerOptions { WriteIndented = true }));
            return inputPath;
        }
        Directory.CreateDirectory(claude.Inputs);
        System.IO.File.WriteAllText(inputPath, input.ToJsonString(), new UTF8Encoding(false));
        var done = host.Shell(claude.Exe, ["--config", claude.Config, "queue", source.Job, "--input", inputPath], TimeSpan.FromMinutes(2));
        if (done.Code != 0)
            throw new InvalidOperationException($"claude-headless queue exited {done.Code}: {(done.Err + done.Out).Trim()}");
        var queued = st["queued"] as JsonObject ?? (JsonObject)(st["queued"] = new JsonObject());
        queued[period] = host.Now().ToString("yyyy-MM-ddTHH:mm:ss", En);
        log($"{source.Name}: queued job {source.Job} for {period} ({inputPath})");
        return inputPath;
    }

    private string RepoPath(string? path)
    {
        if (string.IsNullOrEmpty(path))
            return "";
        if (config.Git is { } git)
        {
            var relative = Path.GetRelativePath(git.Repo, path);
            if (!relative.StartsWith("..", StringComparison.Ordinal) && !Path.IsPathRooted(relative))
                return relative.Replace('\\', '/');
        }
        return path.Replace('\\', '/');
    }

    private void Item(string type, JsonObject fields)
    {
        if (config.Review is null)
        {
            log($"no [review] queue, so not raised: {type}: {(string?)fields["title"]}");
            return;
        }
        try
        {
            config.Review.Open(host.Now).Add(config.Review.Source, type, fields);
        }
        catch (Exception error) when (error is IOException or TimeoutException or InvalidDataException or UnauthorizedAccessException)
        {
            log($"couldn't raise {type} ({(string?)fields["title"]}): {error.Message}");
        }
    }

    internal static Period? PeriodOf(Source source, RemoteFile file, Deck? deck)
    {
        if (source.Periods.TryGetValue(file.Name, out var given))
            return Period.Parse(given);
        if (deck is not null)
            return deck.Slides.Count == 0 ? null : Periods.Read(deck.Slides[0].PlainText, source.Title, source.Combined);
        return source.NamePattern is { } pattern ? Periods.Read(Path.GetFileNameWithoutExtension(file.Name), pattern, source.Combined) : null;
    }

    private static int IndexOf(Source source, string? url)
    {
        for (var i = 0; i < source.Folders.Count; i++)
            if (string.Equals(source.Folders[i].Url, url, StringComparison.OrdinalIgnoreCase))
                return i;
        return int.MaxValue;
    }

    private JsonObject Record(RemoteFile file, Candidate c, string status, Period? period, string? sha = null, string? original = null)
    {
        var o = new JsonObject
        {
            ["name"] = file.Name,
            ["status"] = status,
            ["period"] = period?.Key,
            ["folder"] = c.Folder.Label,
            ["folder_url"] = c.Folder.Url,
            ["url"] = Address(file.WebUrl),
            ["size"] = file.Size,
            ["ctag"] = file.CTag,
            ["etag"] = file.ETag,
            ["modified"] = file.Modified?.UtcDateTime.ToString("yyyy-MM-ddTHH:mm:ssZ", En),
            ["seen"] = host.Now().ToString("yyyy-MM-ddTHH:mm:ss", En),
        };
        if (sha is not null)
            o["sha256"] = sha;
        if (original is not null)
            o["original"] = original;
        if (period is not null && period.Covers.Count > 1)
            o["covers"] = period.CoversText;
        return o;
    }

    /// <summary>A file's address without any query string.</summary>
    internal static string Address(string url) => url.Split('?', 2)[0];

    internal static string Mb(long bytes) => (bytes / 1048576.0).ToString("0.0", En) + " MB";

    private static string Safe(string name) => string.Concat(name.Select(ch => Path.GetInvalidFileNameChars().Contains(ch) ? '_' : ch));

    internal static int NextVersion(string folder, string period)
    {
        var n = 1;
        while (Directory.EnumerateFiles(folder, $"{period}-v{n}.*").Any())
            n++;
        return n;
    }

    /// <summary>Written to .partial first, then moved into place: a half-written file never replaces a whole one.</summary>
    internal static void Save(string path, byte[] bytes)
    {
        var partial = path + ".partial";
        System.IO.File.WriteAllBytes(partial, bytes);
        System.IO.File.Move(partial, path, overwrite: true);
    }
}
