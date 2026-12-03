using System.Text.RegularExpressions;
using PyCompat;
using RepoCommit;
using ReviewQueue;
using Tomlyn;
using Tomlyn.Model;
using WinBackground;

namespace SharePointFiles;

/// <summary>Settings that can't be used, or a request that can't be met: the command line reports the message and
/// exits 2.</summary>
public class UsageException(string message) : Exception(message);

/// <summary>A SharePoint folder a source watches: its URL, a label for the record ("the page's folder"), and an
/// optional note written into each file's frontmatter ("from the team's archive, not published").</summary>
public sealed record FolderSetting(string Url, string Label, string? Note);

/// <summary>One [[source]]: a set of SharePoint folders holding one series of files (a monthly deck, say), in order
/// of preference, and where its originals and markdown go.</summary>
public sealed class Source
{
    public required string Name { get; init; }
    public string? Page { get; init; }
    public required IReadOnlyList<FolderSetting> Folders { get; init; }
    public PyRegex? Match { get; init; }
    public PyRegex? Exclude { get; init; }
    public IReadOnlyList<string> Types { get; init; } = ["pptx"];
    public required string Title { get; init; }
    public string? NamePattern { get; init; }
    public string Combined { get; init; } = "last";
    public IReadOnlyDictionary<string, string> Periods { get; init; } = new Dictionary<string, string>();
    public IReadOnlyList<PyRegex> Drop { get; init; } = [];
    public required string Originals { get; init; }
    public required string Folder { get; init; }
    public string Filename { get; init; } = "{yyyy}-{mm}-deck.md";
    public double MaxMb { get; init; } = 50;
    public string? Since { get; init; }
    public string? Job { get; init; }
    public bool Review { get; init; }

    /// <summary>false: written in the settings but switched off (0.3.0), as the right-hand kit's layer writes a source
    /// the person can't read yet. Skipped by run, plan and backfill unless named with --source.</summary>
    public bool Enabled { get; init; } = true;

    public string MarkdownPath(Period period) => Path.Combine(Folder, FileName(period));

    public string FileName(Period period) => Filename
        .Replace("{yyyy}", period.Year.ToString("0000", System.Globalization.CultureInfo.InvariantCulture), StringComparison.Ordinal)
        .Replace("{mm}", period.Month.ToString("00", System.Globalization.CultureInfo.InvariantCulture), StringComparison.Ordinal)
        .Replace("{period}", period.Key, StringComparison.Ordinal)
        .Replace("{source}", Name, StringComparison.Ordinal);
}

/// <summary>[claude_headless]: how a source's summary job is put on claude-headless's queue.</summary>
public sealed record ClaudeHeadlessSettings(string Exe, string? Config, string Inputs);

/// <summary>The settings file. See the README and <see cref="Template"/>. Read strictly: an unknown key, or a value of
/// the wrong type, is an error that names it.</summary>
public sealed class Config
{
    public const string EnvConfig = "SHAREPOINT_FILES_CONFIG";
    public const string DefaultScope = "Files.ReadWrite.All";

    /// <summary>The first month and year on the slide (or in the name): "Nov 2026", "12th Dec 2024", "Jan/Feb 2026".</summary>
    public const string DefaultTitle =
        @"(?i)\b(?:\d{1,2}(?:st|nd|rd|th)?\s+)?(?P<month>" + Months + @")(?:\s*[/&-]\s*(?P<month2>" + Months + @"))?\s+(?P<year>\d{4})\b";

    private const string Months = "Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|June?|July?|Aug(?:ust)?|Sept?(?:ember)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?";

    // Explicit "\n" (a raw literal would take the .cs file's line endings), written with CRLF.
    public const string Template =
        "# sharepoint-files settings. See the README.\n" +
        "# base = \"base-config.toml\"        # settings shared with other tools (sign-in, %EA_LOCAL%, [git], [review])\n" +
        "\n" +
        "# login_hint = \"you@example.com\"\n" +
        "# scope = \"Files.ReadWrite.All\"     # or Files.Read.All: the permission it asks for\n" +
        "\n" +
        "# One [[source]] per series of files (a monthly deck, say). Folders are SharePoint folder URLs, most preferred\n" +
        "# first: a month found in an earlier folder is never taken from a later one.\n" +
        "# [[source]]\n" +
        "# name = \"monthly-deck\"\n" +
        "# page = \"https://example.sharepoint.com/sites/Team/SitePages/Monthly-Update.aspx\"   # for the record\n" +
        "# folders = [\n" +
        "#   { url = \"https://example.sharepoint.com/sites/Team/SiteAssets/SitePages/Monthly-Update\", label = \"the page's folder\" },\n" +
        "#   { url = \"https://example.sharepoint.com/sites/Team/Shared Documents/Archive\", label = \"the archive\" },\n" +
        "# ]\n" +
        "# match = '(?i)monthly.update'      # file names to take; the rest are listed by plan, never fetched\n" +
        "# types = [\"pptx\"]\n" +
        "# originals = \"~/OneDrive/Reports/monthly-deck\"   # the PPTX and its PDF, outside the repo\n" +
        "# folder = \"../reports/monthly-deck\"              # the markdown\n" +
        "# filename = \"{yyyy}-{mm}-deck.md\"\n" +
        "# since = \"2026-01\"                 # nothing before this month is fetched\n" +
        "# job = \"monthly-deck\"              # a claude-headless job queued for each new month\n" +
        "# enabled = false                    # kept in the settings but not read (default true)\n" +
        "\n" +
        "# [claude_headless]\n" +
        "# config = \"claude-headless.toml\"\n" +
        "\n" +
        "# [git]\n" +
        "# repo = \"..\"\n" +
        "\n" +
        "# [review]\n" +
        "# file = \"%LOCALAPPDATA%/my-tools/review.json\"\n" +
        "# source = \"sharepoint-files\"\n" +
        "\n" +
        "[schedule]                          # when the task runs (background-tools-lib's shared keys)\n" +
        "daily_at = \"07:45\"\n" +
        "at_logon = true\n";

    public static readonly string[] KnownKeys =
    [
        "log_file", "state_file", "journal_file", "login_hint", "tenant", "msal_cache", "scope", "enabled", "notify",
        "source", "claude_headless", "git", "review", "schedule", Settling.SettingName,
    ];

    private static readonly string[] SourceKeys =
    [
        "name", "page", "folders", "match", "exclude", "types", "title", "name_pattern", "combined", "periods", "drop",
        "originals", "folder", "filename", "max_mb", "since", "job", "review", "enabled",
    ];

    /// <summary>Daily at 07:45 and at logon, unless the settings say otherwise.</summary>
    public static readonly ScheduleSettings ScheduleDefaults = new() { DailyAt = "07:45", AtLogon = true, AfterUnlockMinutes = 0 };

    public required string Path { get; init; }
    public required string LogFile { get; init; }
    public required string StateFile { get; init; }
    public string? JournalFile { get; init; }
    public string? LoginHint { get; init; }
    public string? Tenant { get; init; }
    public string? MsalCache { get; init; }
    public string Scope { get; init; } = DefaultScope;
    public bool Enabled { get; init; } = true;
    public bool Notify { get; init; } = true;
    public IReadOnlyList<Source> Sources { get; init; } = [];
    public ClaudeHeadlessSettings? ClaudeHeadless { get; init; }
    public GitSettings? Git { get; init; }
    public ReviewSettings? Review { get; init; }
    public ScheduleSettings Schedule { get; init; } = ScheduleDefaults;

    public static string? Environment(string name) =>
        string.IsNullOrEmpty(name) || name.Contains('\0') ? null : System.Environment.GetEnvironmentVariable(name);

    public static string Local(Func<string, string?>? env = null)
    {
        env ??= Environment;
        var local = env("LOCALAPPDATA");
        return PyPath.Pure(System.IO.Path.Combine(string.IsNullOrEmpty(local) ? PyPath.Home(env) : local, "sharepoint-files"));
    }

    public static string DefaultPath(Func<string, string?>? env = null)
    {
        env ??= Environment;
        var appData = env("APPDATA");
        return PyPath.Pure(System.IO.Path.Combine(string.IsNullOrEmpty(appData) ? PyPath.Home(env) : appData, "sharepoint-files", "config.toml"));
    }

    public static Config Load(string? path = null, Func<string, string?>? env = null)
    {
        env ??= Environment;
        var given = !string.IsNullOrEmpty(path) ? path : env(EnvConfig) is { Length: > 0 } fromEnv ? fromEnv : DefaultPath(env);
        var full = PyPath.Resolve(given);
        if (!File.Exists(full))
            throw new UsageException($"No settings file at {full}. Run `sharepoint-files config` to create one.");
        TomlTable raw;
        try
        {
            var text = PyStr.ReadText(full);
            if (text.StartsWith('﻿'))
                text = text[1..];
            var read = BaseSettings.Read(text, full, env, KnownKeys);
            Settling.Configure(read.Raw, full);   // settle_minutes (0.2.0): the window after a wake or logon
            raw = read.Raw;
            env = read.Env;
        }
        catch (TomlException error)
        {
            throw new UsageException($"{full}: {error.Message.TrimEnd()}");
        }
        catch (FormatException error)
        {
            throw new UsageException(error.Message.TrimEnd());
        }
        catch (Exception error) when (error is not (IOException or UnauthorizedAccessException or UsageException))
        {
            throw new UsageException($"{full}: {error.Message.TrimEnd()}");
        }
        foreach (var key in raw.Keys)
            if (!KnownKeys.Contains(key))
                throw new UsageException($"{full}: unknown setting '{key}' (known: {string.Join(", ", KnownKeys)}).");

        var folder = System.IO.Path.GetDirectoryName(full)!;
        var expandWith = env;
        string PathSetting(string value)
        {
            var expanded = PyPath.ExpandVars(PyPath.ExpandUser(value, expandWith), expandWith);
            return PyPath.IsAbsolute(expanded) ? PyPath.Pure(expanded) : PyPath.ResolveAgainst(folder, expanded);
        }
        UsageException Bad(string message) => new($"{full}: {message}");
        string? Text(TomlTable table, string key, string where) =>
            table.TryGetValue(key, out var v) ? v as string is { Length: > 0 } s ? s : throw Bad($"{where} should be text, and not empty.") : null;
        bool Flag(TomlTable table, string key, string where, bool fallback) =>
            table.TryGetValue(key, out var v) ? v as bool? ?? throw Bad($"{where} should be true or false.") : fallback;
        IReadOnlyList<string>? Texts(TomlTable table, string key, string where) =>
            table.TryGetValue(key, out var v)
                ? v is TomlArray a && a.All(x => x is string { Length: > 0 }) ? a.Select(x => (string)x!).ToList() : throw Bad($"{where} should be a list of text.")
                : null;
        PyRegex Pattern(string pattern, string where)
        {
            if (PyRegex.Problem(pattern) is { } problem)
                throw Bad($"{where} isn't a pattern this tool can run: {problem}");
            try
            {
                return PyRegex.Get(pattern);
            }
            catch (Exception error) when (error is ArgumentException or PyRegexUnsupportedException)
            {
                throw Bad($"{where} isn't a valid pattern: {error.Message}");
            }
        }

        ScheduleSettings schedule;
        try
        {
            schedule = ScheduleSettings.Parse(raw.TryGetValue("schedule", out var st)
                    ? st as TomlTable ?? throw Bad("schedule should be a [schedule] section.") : null,
                ScheduleDefaults, TaskKind.Job, $"{full}: [schedule]");
        }
        catch (FormatException error)
        {
            throw new UsageException(error.Message);
        }

        var sources = new List<Source>();
        if (raw.TryGetValue("source", out var sv))
        {
            if (sv is not TomlTableArray tables)
                throw Bad("source should be [[source]] sections.");
            foreach (var t in tables)
            {
                foreach (var key in t.Keys)
                    if (!SourceKeys.Contains(key))
                        throw Bad($"[[source]] has an unknown setting '{key}' (known: {string.Join(", ", SourceKeys)}).");
                var name = Text(t, "name", "a [[source]]'s name") ?? throw Bad("each [[source]] needs a name.");
                if (!Regex.IsMatch(name, "^[a-z0-9][a-z0-9-]*$"))
                    throw Bad($"[[source]] name '{name}' should be lower-case letters, digits and hyphens (it names files and review items).");
                if (sources.Any(s => s.Name == name))
                    throw Bad($"two [[source]]s are named '{name}'.");
                var where = $"[[source]] {name}";
                var folders = new List<FolderSetting>();
                if (!t.TryGetValue("folders", out var fv) || fv is not TomlArray fa || fa.Count == 0)
                    throw Bad($"{where} needs folders: a list of SharePoint folder URLs (or {{ url, label, note }} tables).");
                foreach (var f in fa)
                {
                    FolderSetting setting = f switch
                    {
                        string url => new FolderSetting(url, $"folder {folders.Count + 1}", null),
                        TomlTable ft => ReadFolder(ft, folders.Count + 1),
                        _ => throw Bad($"{where}: each folder should be a URL or a {{ url, label, note }} table."),
                    };
                    if (!Uri.TryCreate(setting.Url, UriKind.Absolute, out var uri) || uri.Scheme != Uri.UriSchemeHttps)
                        throw Bad($"{where}: '{setting.Url}' isn't an https:// address of a SharePoint folder.");
                    if (uri.Query.Length > 0)
                        throw Bad($"{where}: give the folder's own address, without a query string ('{setting.Url}'). A view's address (AllItems.aspx?id=...) isn't one.");
                    folders.Add(setting);
                }
                FolderSetting ReadFolder(TomlTable ft, int n)
                {
                    foreach (var key in ft.Keys)
                        if (key is not ("url" or "label" or "note"))
                            throw Bad($"{where}: a folder has an unknown setting '{key}' (known: url, label, note).");
                    return new FolderSetting(Text(ft, "url", $"{where}: a folder's url") ?? throw Bad($"{where}: a folder needs a url."),
                        Text(ft, "label", $"{where}: a folder's label") ?? $"folder {n}", Text(ft, "note", $"{where}: a folder's note"));
                }

                var types = (Texts(t, "types", $"{where}: types") ?? ["pptx"]).Select(x => x.TrimStart('.').ToLowerInvariant()).ToList();
                var combined = Text(t, "combined", $"{where}: combined") ?? "last";
                if (combined is not ("last" or "first"))
                    throw Bad($"{where}: combined should be \"last\" or \"first\".");
                var periods = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                if (t.TryGetValue("periods", out var pv))
                {
                    if (pv is not TomlTable pt)
                        throw Bad($"{where}: periods should be a table of file names and months (\"Deck.pptx\" = \"2026-01\").");
                    foreach (var (file, month) in pt)
                        periods[file] = month is string m && Period.Parse(m) is not null ? m : throw Bad($"{where}: periods.\"{file}\" should be a month, YYYY-MM.");
                }
                var since = Text(t, "since", $"{where}: since");
                if (since is not null && Period.Parse(since) is null)
                    throw Bad($"{where}: since should be a month, YYYY-MM.");
                var maxMb = t.TryGetValue("max_mb", out var mv)
                    ? mv switch { long l when l > 0 => l, double d when d > 0 => d, _ => throw Bad($"{where}: max_mb should be a positive number.") }
                    : 50.0;
                var title = Text(t, "title", $"{where}: title") ?? DefaultTitle;
                var titleRegex = Pattern(title, $"{where}: title");
                if (!titleRegex.GroupIndex.ContainsKey("month") || !titleRegex.GroupIndex.ContainsKey("year"))
                    throw Bad($"{where}: title needs named groups month and year, such as (?P<month>[A-Za-z]+)\\s+(?P<year>\\d{{4}}).");
                var namePattern = Text(t, "name_pattern", $"{where}: name_pattern");
                if (namePattern is not null)
                    Pattern(namePattern, $"{where}: name_pattern");
                var filename = Text(t, "filename", $"{where}: filename") ?? "{yyyy}-{mm}-deck.md";
                if (!filename.Contains("{period}", StringComparison.Ordinal) && !(filename.Contains("{yyyy}", StringComparison.Ordinal) && filename.Contains("{mm}", StringComparison.Ordinal)))
                    throw Bad($"{where}: filename should name the month, with {{yyyy}} and {{mm}} (or {{period}}).");
                if (filename.IndexOfAny(['/', '\\']) >= 0 || !filename.EndsWith(".md", StringComparison.OrdinalIgnoreCase))
                    throw Bad($"{where}: filename should be a file name ending .md, with no folder in it (folder says where).");

                sources.Add(new Source
                {
                    Name = name,
                    Page = Text(t, "page", $"{where}: page"),
                    Folders = folders,
                    Match = Text(t, "match", $"{where}: match") is { } match ? Pattern(match, $"{where}: match") : null,
                    Exclude = Text(t, "exclude", $"{where}: exclude") is { } exclude ? Pattern(exclude, $"{where}: exclude") : null,
                    Types = types,
                    Title = title,
                    NamePattern = namePattern,
                    Combined = combined,
                    Periods = periods,
                    Drop = (Texts(t, "drop", $"{where}: drop") ?? []).Select(d => Pattern(d, $"{where}: drop")).ToList(),
                    Originals = PathSetting(Text(t, "originals", $"{where}: originals") ?? throw Bad($"{where} needs originals: the folder for the files themselves (outside the repo).")),
                    Folder = PathSetting(Text(t, "folder", $"{where}: folder") ?? throw Bad($"{where} needs folder: where the markdown goes.")),
                    Filename = filename,
                    MaxMb = maxMb,
                    Since = since,
                    Job = Text(t, "job", $"{where}: job"),
                    Review = Flag(t, "review", $"{where}: review", false),
                    Enabled = Flag(t, "enabled", $"{where}: enabled", true),
                });
            }
        }

        ClaudeHeadlessSettings? claude = null;
        if (raw.TryGetValue("claude_headless", out var cv))
        {
            var ct = cv as TomlTable ?? throw Bad("claude_headless should be a [claude_headless] section.");
            foreach (var key in ct.Keys)
                if (key is not ("exe" or "config" or "inputs"))
                    throw Bad($"[claude_headless] has an unknown setting '{key}' (known: exe, config, inputs).");
            claude = new ClaudeHeadlessSettings(
                PathSetting(Text(ct, "exe", "claude_headless.exe") ?? "%LOCALAPPDATA%/Programs/claude-headless/claude-headless.exe"),
                Text(ct, "config", "claude_headless.config") is { } cfg ? PathSetting(cfg) : null,
                PathSetting(Text(ct, "inputs", "claude_headless.inputs") ?? System.IO.Path.Combine(Local(env), "jobs")));
        }
        if (sources.Any(s => s.Job is not null) && claude?.Config is null)
            throw Bad("a [[source]] names a job, so [claude_headless] needs config: the claude-headless settings file that defines it.");

        GitSettings? git = null;
        ReviewSettings? review = null;
        try
        {
            if (raw.TryGetValue("git", out var gv))
                git = GitSettings.Read(gv, full, PathSetting);
            if (raw.TryGetValue("review", out var rv))
                review = ReviewSettings.Read(rv, full, PathSetting);
        }
        catch (FormatException error)
        {
            throw new UsageException(error.Message);
        }

        var scope = Text(raw, "scope", "scope") ?? DefaultScope;
        if (scope is not ("Files.Read.All" or "Files.ReadWrite.All"))
            throw Bad("scope should be Files.Read.All or Files.ReadWrite.All.");

        return new Config
        {
            Path = full,
            LogFile = Text(raw, "log_file", "log_file") is { } log ? PathSetting(log) : PyPath.Pure(System.IO.Path.Combine(Local(env), "sharepoint-files.log")),
            StateFile = Text(raw, "state_file", "state_file") is { } state ? PathSetting(state) : PyPath.Pure(System.IO.Path.Combine(Local(env), "state.json")),
            JournalFile = Text(raw, "journal_file", "journal_file") is { } journal ? PathSetting(journal) : null,
            LoginHint = Text(raw, "login_hint", "login_hint"),
            Tenant = Text(raw, "tenant", "tenant"),
            MsalCache = Text(raw, "msal_cache", "msal_cache") is { } cache ? PathSetting(cache) : null,
            Scope = scope,
            Enabled = Flag(raw, "enabled", "enabled", true),
            Notify = Flag(raw, "notify", "notify", true),
            Sources = sources,
            ClaudeHeadless = claude,
            Git = git,
            Review = review,
            Schedule = schedule,
        };
    }

    public static string CreateDefault(string? path, Func<string, string?>? env = null)
    {
        var full = PyPath.Resolve(!string.IsNullOrEmpty(path) ? path : DefaultPath(env));
        if (!File.Exists(full))
        {
            Directory.CreateDirectory(System.IO.Path.GetDirectoryName(full)!);
            File.WriteAllText(full, Template.Replace("\n", "\r\n", StringComparison.Ordinal), new System.Text.UTF8Encoding(false));
        }
        return full;
    }
}
