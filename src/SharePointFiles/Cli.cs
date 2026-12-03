using System.Globalization;
using System.Reflection;
using System.Text.Json;
using System.Text.Json.Nodes;
using Decks;
using M365Graph;
using ReviewQueue;
using WinBackground;

namespace SharePointFiles;

/// <summary>Everything the command line touches outside itself, so tests can give it fakes.</summary>
public sealed class CliHost
{
    public TextWriter Out { get; init; } = Console.Out;
    public TextWriter Err { get; init; } = Console.Error;
    public Func<string, string?> Env { get; init; } = Config.Environment;
    public Func<DateTime> Now { get; init; } = () => DateTime.Now;
    public Action<string, IEnumerable<string>> Notify { get; init; } = Toast.Notify;
    /// <summary>The Graph side: (settings, interactive, log) to the files API.</summary>
    public Func<Config, bool, Action<string>, IFiles> Files { get; init; } = (config, interactive, log) => GraphFiles.For(config, interactive, log);
    /// <summary>Runs a program (claude-headless, to queue a job): its exit code and output.</summary>
    public Func<string, IReadOnlyList<string>, TimeSpan, (int Code, string Out, string Err)> Shell { get; init; } = (exe, args, timeout) =>
    {
        var done = WinBackground.Shell.Run(exe, args, timeout, utf8: true);
        return (done.ExitCode, done.StandardOutput, done.StandardError);
    };
    public Func<ITask> Task { get; init; } = () => new ScheduledTask(Cli.TaskName,
        "Fetches new files from the SharePoint folders in its settings, keeps them, and files a markdown copy (sharepoint-files run).");
    public string ProgramDir { get; init; } = AppContext.BaseDirectory;
    public bool Lock { get; init; } = true;
    /// <summary>False for the windowless exe: never a browser, and failures are notified.</summary>
    public bool Interactive { get; init; } = true;
    /// <summary>The windowless run's settling (0.2.0): its Settling, Window and Delay are used; the wakes come from
    /// <see cref="Cli.SettleSource"/>, else the machine's, when it gives none.</summary>
    public SettleOptions? Settle { get; init; }
}

/// <summary>sharepoint-files: watches SharePoint folders named in its settings, keeps each new or changed file of the
/// types named (outside the repo), gets Graph's PDF of it, converts a PowerPoint deck to markdown slide by slide, files
/// the markdown by the month the file is for, commits it, and queues a claude-headless job or a review item. Exit codes:
/// 0 done; 1 failed; 2 settings, arguments, or a sign-in or permission problem.</summary>
public static class Cli
{
    public const string Prog = "sharepoint-files";
    public const string TaskName = "sharepoint-files run";
    public const string BackgroundExe = "sharepoint-files-background.exe";

    private const string Usage = "usage: sharepoint-files [-h] [--version] [--config CONFIG] {plan,run,backfill,summary,convert,sign-in,autostart,config} ...";

    // Explicit "\n" throughout (a raw literal would take the .cs file's line endings).
    public const string Help =
        Usage + "\n\n" +
        "sharepoint-files: keeps the files a team publishes in SharePoint folders (a monthly deck, say): each new or changed\n" +
        "file is kept outside the repo with Graph's PDF of it, a PowerPoint deck becomes markdown slide by slide, filed by\n" +
        "the month its first slide names, committed, and a summary job or review item is queued as the settings say.\n\n" +
        "    sharepoint-files plan                      what's in the folders, what would be filed, each file's month (reads only)\n" +
        "    sharepoint-files run [--dry-run]           fetch and file what's new or changed (the scheduled task runs this)\n" +
        "    sharepoint-files backfill --months N       fetch and file the last N months (or --since YYYY-MM); no summary\n" +
        "                              [--dry-run]      queued; --dry-run says what it would do\n" +
        "    sharepoint-files summary SOURCE YYYY-MM    queue the source's summary job for a month already filed [--dry-run]\n" +
        "    sharepoint-files convert FILE.pptx         any deck to markdown, on the console or --out FILE (no sign-in)\n" +
        "    sharepoint-files sign-in                   sign in to Microsoft 365 (once; opens a browser)\n" +
        "    sharepoint-files autostart on              run daily and at logon, from [schedule] (off, restart, status)\n" +
        "    sharepoint-files config                    create the settings file (if missing) and say where it is\n\n" +
        "options:\n" +
        "  -h, --help       show this help message and exit\n" +
        "  --version        show program's version number and exit\n" +
        "  --config CONFIG  settings file (default %APPDATA%\\sharepoint-files\\config.toml)\n" +
        "  --source NAME    plan, run and backfill: only this [[source]]\n";

    private static readonly string[] Commands = ["plan", "run", "backfill", "summary", "convert", "sign-in", "autostart", "config"];
    private static readonly CultureInfo En = CultureInfo.InvariantCulture;

    public static string Version =>
        typeof(Cli).Assembly.GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion ?? "0.0.0";

    internal sealed class Options
    {
        public string? Config;
        public string Command = "";
        public List<string> Args = [];
        public bool DryRun;
        public string? Source;
        public int? Months;
        public string? Since;
        public string? Out;
        public List<string> Drop = [];
    }

    private sealed class ArgumentsException(string message) : Exception(message);

    public static int Run(IReadOnlyList<string> argv, CliHost? host = null)
    {
        host ??= new CliHost();
        Options options;
        try
        {
            var parsed = Parse(argv, host);
            if (parsed is null)
                return 0;
            options = parsed;
        }
        catch (ArgumentsException error)
        {
            host.Err.WriteLine(Usage);
            host.Err.WriteLine($"{Prog}: error: {error.Message}");
            return 2;
        }

        if (options.Command == "convert")
            return Convert(options, host);

        Config? config = null;
        try
        {
            if (options.Command == "config")
            {
                host.Out.WriteLine(SharePointFiles.Config.CreateDefault(options.Config ?? host.Env(SharePointFiles.Config.EnvConfig), host.Env));
                return 0;
            }
            config = SharePointFiles.Config.Load(options.Config, host.Env);
            switch (options.Command)
            {
                case "autostart":
                    return Autostart(config, options.Args[0], host);
                case "sign-in":
                    host.Files(config, true, _ => { }).SignIn();
                    host.Out.WriteLine($"Signed in, with {config.Scope}.");
                    return 0;
                case "summary":
                    return Summary(config, options, host);
            }
            var mode = options.Command switch
            {
                "plan" => Mode.Plan,
                "backfill" => options.DryRun ? Mode.Plan : Mode.Backfill,
                _ => options.DryRun ? Mode.Plan : Mode.Run,
            };
            using var held = host.Lock && mode != Mode.Plan ? Locks.Exclusive("sharepoint-files-" + Locks.Key(config.Path), 900, "sharepoint-files run") : null;
            if (host.Interactive || options.Command != "run" || mode != Mode.Run)
                return Fetch(config, options, mode, host, null);
            // The task's run just after a wake or logon (0.2.0): a transient failure (the sign-in, the network, a file
            // lock) is retried quietly, after 15 s then every 30 s, and counted and notified only if it outlasts
            // settle_minutes. Each try reads the state afresh; files already kept are found unchanged.
            var settle = new SettleOptions
            {
                What = "run", Settling = host.Settle?.Settling ?? SettleSource, Window = host.Settle?.Window, Delay = host.Settle?.Delay,
            };
            return WinBackground.Settle.Run(() => Fetch(config, options, mode, host, settle), Logger.Create(config.LogFile, null, clock: host.Now), settle);
        }
        catch (UsageException error)
        {
            host.Err.WriteLine(error.Message);
            if (options.Command == "run" && config is not null)
                Failed(config, host, error.Message, now: true);
            return 2;
        }
        catch (SignInNeededException error)
        {
            var why = config is null ? null : PermissionProblems.Classify(error, [config.Scope], GraphFiles.Context);
            var message = (why?.Message ?? $"sign-in needed: {error.Message}") + WinBackground.Settle.Note(error);
            host.Err.WriteLine(message);
            if (config is not null && options.Command is "run" or "backfill")
                Failed(config, host, message, now: true);
            return 2;
        }
        catch (Exception error)
        {
            var message = (error is InvalidDataException or GraphRequestException or IOException ? error.Message : FailureText.Line(error))
                          + WinBackground.Settle.Note(error);
            host.Err.WriteLine(message);
            if (options.Command is "run" or "backfill" && config is not null)
                Failed(config, host, message, now: false);
            return 1;
        }
    }

    /// <summary>Where the task's run learns of the last wake or logon: the machine's when null. Tests set their own, so
    /// nothing depends on when the test machine woke.</summary>
    public static Settling? SettleSource { get; set; }

    /// <summary>True when <paramref name="error"/> would be held by <paramref name="settle"/> now: transient, and inside
    /// the window. A source's failure like that is thrown to Settle rather than recorded as the source's problem.</summary>
    private static bool Held(Exception error, SettleOptions? settle)
    {
        if (settle is null || !Transient.Is(error))
            return false;
        var settling = settle.Settling ?? Settling.Default;
        return settling.Ends(settle.Window ?? Settling.Window) is { } end && settling.UtcNow < end;
    }

    private static int Fetch(Config config, Options options, Mode mode, CliHost host, SettleOptions? settle)
    {
        var log = mode == Mode.Plan ? (_ => { }) : Logger.Create(config.LogFile, null, clock: host.Now);
        if (!config.Enabled)
        {
            host.Out.WriteLine("Switched off (enabled = false in the settings): nothing done.");
            return 0;
        }
        if (config.Sources.Count == 0 && options.Source is null)
        {
            // A new install's settings: nothing to watch yet is no failure (the task stays quiet until a source is added).
            host.Out.WriteLine($"No [[source]] in {config.Path} yet: nothing to do. The README has an example.");
            return 0;
        }
        if (options.Source is null && config.Sources.All(s => !s.Enabled))
        {
            // Sources written but switched off (0.3.0): as quiet as none at all. The right-hand kit's layer writes a
            // source this way when the person can't read its folders yet.
            host.Out.WriteLine($"Every [[source]] in {config.Path} is switched off (enabled = false): nothing to do.");
            return 0;
        }
        if (options.Command == "run" && mode == Mode.Run && !config.Schedule.IsActive(host.Now(), out var outside))
        {
            host.Out.WriteLine($"Outside the [schedule] ({outside}): nothing done.");
            return 0;
        }
        foreach (var off in config.Sources.Where(s => !s.Enabled && options.Source is null))
            host.Out.WriteLine($"{off.Name}: switched off (enabled = false), skipped.");
        var sources = config.Sources.Where(s => options.Source is null ? s.Enabled : s.Name == options.Source).ToList();
        if (sources.Count == 0)
            throw new UsageException(options.Source is null
                ? $"{config.Path} has no [[source]] yet: add one (the README has an example)."
                : $"{config.Path} has no [[source]] named '{options.Source}' (it has: {string.Join(", ", config.Sources.Select(s => s.Name))}).");

        var state = LoadState(config.StateFile);
        var working = mode == Mode.Plan ? (JsonObject)state.DeepClone() : state;
        var files = host.Files(config, false, log);
        var sync = new Sync(config, files, host, log, error => Held(error, settle));
        var problems = new List<string>();
        PermissionProblem? permission = null;
        var listedAll = true;
        // A folder the person can't read (0.3.0): a logged skip and one access/refused review item per source, raised
        // once and cleared when it reads again; never a failure or a notification, and the checked stamp is still
        // written (background-tools-lib's AccessRefusals). A plan only reports it.
        var refusals = mode == Mode.Plan ? null
            : new AccessRefusals("sharepoint-files", AccessRefusals.Beside(config.StateFile, "sharepoint-files"), OpenReview(config, host, log), log, host.Now);
        if (options.Source is null)
            refusals?.Retain(config.Sources.Where(s => s.Enabled).Select(s => s.Name));
        foreach (var source in sources)
        {
            string? since = options.Command == "backfill"
                ? options.Since ?? Period.Before(Period.KeyOf(host.Now().Year, host.Now().Month), options.Months ?? 12)
                : source.Since;
            SourceResult result;
            try
            {
                result = sync.Process(source, working, mode, since);
            }
            catch (Exception error) when (error is not UsageException && !Held(error, settle))
            {
                listedAll = false;
                if (files.Explain(error) is { } why)
                {
                    permission ??= why;
                    problems.Add($"{source.Name}: {why.Message}");
                    log($"{source.Name}: permission missing: {why.Message}");
                    host.Err.WriteLine($"{source.Name}: {why.Message}");
                    continue;
                }
                if (error is SignInNeededException)
                    throw;
                var message = error is GraphRequestException g
                    ? $"Graph {(int)g.Status} {g.Code}: {g.GraphMessage ?? g.Message}"
                    : error is InvalidDataException or IOException or HttpRequestException or TaskCanceledException ? error.Message : $"{error.GetType().Name}: {error.Message}";
                problems.Add($"{source.Name}: {message}");
                log($"{source.Name}: nothing done: {message}");
                host.Err.WriteLine($"{source.Name}: nothing done: {message}");
                continue;
            }
            Report(result, mode, since, host);
            problems.AddRange(result.Problems.Select(p => $"{source.Name}: {p}"));
            if (result.Refused.Count > 0)
            {
                var labels = string.Join(" and ", result.Refused.Select(r => r.Label));
                refusals?.Refused(source.Name, string.Join("; ", result.Refused.Select(r => $"{r.Label}: {r.Reason}")),
                    what: result.Refused.Count == source.Folders.Count ? $"{source.Name}'s folders" : $"{labels} of {source.Name}");
            }
            else
                refusals?.Readable(source.Name);
        }

        if (mode != Mode.Plan)
        {
            if (listedAll)
                working["checked"] = host.Now().ToString("yyyy-MM-ddTHH:mm:ss", En);
            SaveState(config.StateFile, working);
        }
        if (permission is not null)
        {
            if (mode != Mode.Plan)
                Failed(config, host, permission.Message, now: true, title: "SharePoint files needs a permission or a sign-in");
            return 2;
        }
        if (problems.Count > 0)
        {
            if (mode != Mode.Plan)
                Failed(config, host, string.Join("; ", problems), now: false);
            return 1;
        }
        if (mode != Mode.Plan)
            ForgetFailure(config);
        return 0;
    }

    /// <summary>The [review] queue, or null with none (refusals are then only logged).</summary>
    private static QueueFile? OpenReview(Config config, CliHost host, Action<string> log)
    {
        if (config.Review is null)
            return null;
        try
        {
            return config.Review.Open(host.Now);
        }
        catch (ArgumentException error)
        {
            log($"[review] can't be opened, so access items aren't raised: {error.Message}");
            return null;
        }
    }

    private static void Report(SourceResult result, Mode mode, string? since, CliHost host)
    {
        var o = host.Out;
        o.WriteLine($"{result.Name}{(since is null ? "" : $" (from {since})")}:");
        foreach (var (label, reason) in result.Refused)
            o.WriteLine($"  {label}: can't be read, skipped ({reason})");
        foreach (var (label, url, count) in result.Folders)
        {
            o.WriteLine($"  {label}: {count} file(s), {result.Findings.Count(f => f.Folder == label && f.Status != "not taken")} taken by name  <{url}>");
            foreach (var f in result.Findings.Where(f => f.Folder == label).OrderByDescending(f => f.Status != "not taken").ThenByDescending(f => f.Period ?? "").ThenBy(f => f.Name, StringComparer.OrdinalIgnoreCase))
                o.WriteLine($"    {f.Period ?? "-",-7}  {f.Status,-9}  {f.Name}  ({Sync.Mb(f.Size)}, {f.Modified?.ToString("yyyy-MM-dd", En) ?? "?"}){(f.Detail is null ? "" : "  " + f.Detail)}");
        }
        var filing = result.Findings.Where(f => f.Status is "new" or "filed" or "changed" or "replaces" && f.Period is not null)
            .GroupBy(f => f.Period!).OrderBy(g => g.Key, StringComparer.Ordinal).ToList();
        if (filing.Count > 0)
        {
            var have = filing.SelectMany(g => g.SelectMany(f => f.Covers).Append(g.Key)).ToHashSet();
            var first = Period.Parse(have.Min(StringComparer.Ordinal))!;
            var last = Period.Parse(have.Max(StringComparer.Ordinal))!;
            var missing = new List<string>();
            for (var d = new DateOnly(first.Year, first.Month, 1); d <= new DateOnly(last.Year, last.Month, 1); d = d.AddMonths(1))
                if (!have.Contains(Period.KeyOf(d.Year, d.Month)))
                    missing.Add(Period.KeyOf(d.Year, d.Month));
            var verb = mode == Mode.Plan ? "filed or to file" : "filed";
            o.WriteLine($"  Months {verb}: {string.Join(", ", filing.Select(g => $"{g.Key} ({g.First().Folder})"))}");
            o.WriteLine($"  Months between them with no file: {(missing.Count == 0 ? "none" : string.Join(", ", missing))}");
        }
        if (result.Note is not null)
            o.WriteLine($"  {result.Note}");
        if (result.Queued is not null)
            o.WriteLine($"  Queued the summary job for {result.Queued}.");
        if (mode != Mode.Plan && result.Written.Count > 0)
            o.WriteLine($"  Wrote {result.Written.Count} markdown file(s).");
        foreach (var p in result.Problems)
            o.WriteLine($"  Problem: {p}");
    }

    private static int Summary(Config config, Options options, CliHost host)
    {
        var source = config.Sources.FirstOrDefault(s => s.Name == options.Args[0])
                     ?? throw new UsageException($"{config.Path} has no [[source]] named '{options.Args[0]}'.");
        if (Period.Parse(options.Args[1]) is null)
            throw new UsageException($"'{options.Args[1]}' isn't a month (YYYY-MM).");
        var state = LoadState(config.StateFile);
        var st = (state["sources"] as JsonObject)?[source.Name] as JsonObject ?? throw new UsageException($"{source.Name} has nothing filed yet.");
        var log = options.DryRun ? (_ => { }) : Logger.Create(config.LogFile, null, clock: host.Now);
        var sync = new Sync(config, new NoFiles(), host, log);
        var input = sync.QueueJob(source, options.Args[1], st, options.DryRun);
        if (!options.DryRun)
        {
            SaveState(config.StateFile, state);
            host.Out.WriteLine($"Queued job {source.Job} for {options.Args[1]} ({input}).");
        }
        return 0;
    }

    private sealed class NoFiles : IFiles
    {
        public RemoteFolder Resolve(string url) => throw new InvalidOperationException();
        public IReadOnlyList<RemoteFile> List(RemoteFolder folder) => throw new InvalidOperationException();
        public byte[] Content(RemoteFile file) => throw new InvalidOperationException();
        public byte[] Pdf(RemoteFile file) => throw new InvalidOperationException();
        public void SignIn() => throw new InvalidOperationException();
        public PermissionProblem? Explain(Exception error) => null;
    }

    private static int Convert(Options options, CliHost host)
    {
        var path = options.Args[0];
        if (!File.Exists(path))
        {
            host.Err.WriteLine($"No file at {path}.");
            return 2;
        }
        try
        {
            var deck = Deck.Read(path);
            var drop = options.Drop.Select(d => (Func<string, bool>)(line => PyCompat.PyRegex.Get(d).IsMatch(line))).ToList();
            var text = $"# {deck.Slides.FirstOrDefault()?.Title ?? Path.GetFileNameWithoutExtension(path)}\n\n" + DeckMarkdown.Write(deck, drop);
            if (options.Out is { } output)
            {
                File.WriteAllText(output, text, new System.Text.UTF8Encoding(false));
                host.Out.WriteLine($"{deck.Slides.Count} slides written to {output}.");
            }
            else
                host.Out.Write(text);
            return 0;
        }
        catch (Exception error) when (error is DeckException or IOException or PyCompat.PyRegexUnsupportedException)
        {
            host.Err.WriteLine(error.Message);
            return 1;
        }
    }

    private static void Failed(Config config, CliHost host, string message, bool now, string title = "SharePoint files couldn't run")
    {
        try
        {
            Logger.Create(config.LogFile, null, clock: host.Now)($"run failed: {message}");
            // Notified on the third failure in a row (a network blip clears by itself); at once for what won't (the
            // settings, a permission, the sign-in). Once only, until a run succeeds.
            var state = LoadState(config.StateFile);
            var failures = (state["failures"]?.GetValue<int>() ?? 0) + 1;
            state["failures"] = failures;
            if (state["notified"] is null && (failures >= 3 || now))
            {
                if (config.Notify && !host.Interactive)
                    host.Notify(title, [message, $"Log: {config.LogFile}"]);
                else if (config.Notify)
                    host.Notify(title, [message]);
                state["notified"] = host.Now().ToString("yyyy-MM-ddTHH:mm:ss", En);
            }
            SaveState(config.StateFile, state);
        }
        catch (Exception)
        {
            // nothing more can be done: the exit code says it failed
        }
    }

    private static void ForgetFailure(Config config)
    {
        var state = LoadState(config.StateFile);
        if (state.Remove("failures") | state.Remove("notified"))
            SaveState(config.StateFile, state);
    }

    internal static JsonObject LoadState(string path)
    {
        try
        {
            return File.Exists(path) ? JsonNode.Parse(File.ReadAllText(path)) as JsonObject ?? [] : [];
        }
        catch (JsonException)
        {
            // A state file that isn't JSON is kept aside, not lost; the next run reads every file again.
            File.Move(path, path + ".broken-" + DateTime.Now.ToString("yyyyMMdd-HHmmss", En), overwrite: true);
            return [];
        }
    }

    internal static void SaveState(string path, JsonObject state)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        File.WriteAllText(path + ".tmp", state.ToJsonString(new JsonSerializerOptions { WriteIndented = true }));
        AtomicFile.Replace(path + ".tmp", path, "sharepoint-files' state");   // retried while another program has it open, then named
    }

    private static int Autostart(Config config, string action, CliHost host)
    {
        try
        {
            return AutostartChange(config, action, host);
        }
        catch (TaskChangeException error)
        {
            // Task Scheduler refused the change (or another copy owns the task): one line, exit 1 (0.3.1).
            return TaskChangeException.Report(error, host.Err, $"autostart {action}");
        }
    }

    private static int AutostartChange(Config config, string action, CliHost host)
    {
        var task = host.Task();
        switch (action)
        {
            case "on":
                var background = Path.Combine(host.ProgramDir, BackgroundExe);
                var exe = File.Exists(background) ? background : Path.Combine(host.ProgramDir, "sharepoint-files.exe");
                var schedule = config.Schedule.ToTaskSchedule(TaskKind.Job, TimeSpan.FromMinutes(30));
                var line = task.Enable(exe, ["--config", config.Path, "run"], Path.GetDirectoryName(config.Path), schedule);
                host.Out.WriteLine($"Autostart is on: '{TaskName}' runs {Describe(config.Schedule)}, and has run now.\n  {line}");
                return 0;
            case "off":
                host.Out.WriteLine(task.Disable() ? "Autostart is off." : "Autostart was already off.");
                return 0;
            case "restart":
                try
                {
                    host.Out.WriteLine(task.Restart() ? $"Started '{TaskName}' now." : "Autostart is off, so there's nothing to restart.");
                }
                catch (InvalidOperationException error) when (error is not TaskChangeException)
                {
                    host.Err.WriteLine(error.Message);
                    return 1;
                }
                return 0;
            default:
                var info = task.Status();
                if (info is null)
                    host.Out.WriteLine("Autostart is off. `sharepoint-files autostart on` turns it on.");
                else
                {
                    host.Out.WriteLine($"Autostart is on ('{TaskName}').");
                    foreach (var name in new[] { "state", "last_run", "last_result", "next_run", "command" })
                        host.Out.WriteLine($"  {name.Replace('_', ' '),-12} {info.GetValueOrDefault(name, "")}");
                    if (ScheduleDrift.Advice(ScheduleDrift.Check(info, config.Schedule.Fingerprint(TaskKind.Job)), Prog) is { } advice)
                        host.Out.WriteLine($"  {advice}");
                }
                return 0;
        }
    }

    /// <summary>The task's triggers in words: "daily at 07:45, at logon".</summary>
    internal static string Describe(ScheduleSettings s)
    {
        var parts = new List<string>();
        if (s.EveryMinutes is > 0 and var m)
            parts.Add($"every {m} minutes");
        else if (s.DailyAt is { } at)
            parts.Add($"daily at {at}");
        if (s.AtLogon)
            parts.Add("at logon");
        if (s.AfterUnlockMinutes > 0)
            parts.Add($"{s.AfterUnlockMinutes} minute(s) after each unlock");
        return string.Join(", ", parts);
    }

    private static Options? Parse(IReadOnlyList<string> argv, CliHost host)
    {
        var options = new Options();
        var i = 0;
        string Value(string name)
        {
            if (++i >= argv.Count)
                throw new ArgumentsException($"argument {name}: expected one argument");
            return argv[i];
        }
        for (; i < argv.Count && argv[i].StartsWith('-'); i++)
        {
            var arg = argv[i];
            if (arg is "-h" or "--help")
            {
                host.Out.Write(Help);
                return null;
            }
            if (arg == "--version")
            {
                host.Out.WriteLine(Version);
                return null;
            }
            if (arg == "--config")
                options.Config = Value("--config");
            else if (arg.StartsWith("--config=", StringComparison.Ordinal))
                options.Config = arg["--config=".Length..];
            else
                throw new ArgumentsException($"unrecognized arguments: {arg}");
        }
        if (i >= argv.Count)
            throw new ArgumentsException("the following arguments are required: command");
        options.Command = argv[i++];
        if (!Commands.Contains(options.Command))
            throw new ArgumentsException($"argument command: invalid choice: '{options.Command}' (choose from {string.Join(", ", Commands.Select(c => $"'{c}'"))})");
        for (; i < argv.Count; i++)
        {
            var arg = argv[i];
            switch (options.Command, arg)
            {
                case (_, "-h" or "--help"):
                    host.Out.Write(Help);
                    return null;
                case ("run" or "backfill" or "summary", "--dry-run"):
                    options.DryRun = true;
                    break;
                case ("plan" or "run" or "backfill", "--source"):
                    options.Source = Value("--source");
                    break;
                case ("backfill", "--months"):
                    var months = Value("--months");
                    options.Months = int.TryParse(months, NumberStyles.None, En, out var n) && n is >= 1 and <= 120
                        ? n : throw new ArgumentsException($"argument --months: '{months}' should be a whole number from 1 to 120");
                    break;
                case ("backfill", "--since"):
                    options.Since = Value("--since");
                    if (Period.Parse(options.Since) is null)
                        throw new ArgumentsException($"argument --since: '{options.Since}' should be a month, YYYY-MM");
                    break;
                case ("convert", "--out"):
                    options.Out = Value("--out");
                    break;
                case ("convert", "--drop"):
                    options.Drop.Add(Value("--drop"));
                    break;
                default:
                    if (arg.StartsWith('-') && arg != "-")
                        throw new ArgumentsException($"unrecognized arguments: {arg}");
                    options.Args.Add(arg);
                    break;
            }
        }
        var (min, max, what) = options.Command switch
        {
            "autostart" => (1, 1, "action"),
            "summary" => (2, 2, "source and month"),
            "convert" => (1, 1, "file"),
            _ => (0, 0, ""),
        };
        if (options.Args.Count < min)
            throw new ArgumentsException($"the following arguments are required: {what}");
        if (options.Args.Count > max)
            throw new ArgumentsException($"unrecognized arguments: {string.Join(" ", options.Args.Skip(max))}");
        if (options.Command == "autostart" && options.Args[0] is not ("on" or "off" or "restart" or "status"))
            throw new ArgumentsException($"argument action: invalid choice: '{options.Args[0]}' (choose from 'on', 'off', 'restart', 'status')");
        if (options.Command == "backfill" && options.Months is not null && options.Since is not null)
            throw new ArgumentsException("argument --since: not allowed with --months");
        return options;
    }
}
