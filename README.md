# sharepoint-files

Keeps the files a team publishes in SharePoint folders: a monthly deck on a news page, a report pack in an archive
library. Each new or changed file is downloaded and kept outside your notes, with Microsoft Graph's own PDF of it; a
PowerPoint deck is converted to markdown slide by slide, filed by the month its title slide names, and committed; and
a summary job or a review item is queued, as the settings say.

- **Folders, not pages.** It lists the folders named in its settings (a page's own folder in Site Assets, a document
  library, any folder you can read), most preferred first. A month found in an earlier folder is never taken from a
  later one, so an archive fills only the gaps.
- **Each file is read once.** Its cTag (which changes with its content) is recorded; an unchanged file is never
  downloaded again. A file replaced in place is fetched again, the old copy kept as `YYYY-MM-v1.pptx`, and its markdown
  rewritten, so git shows what changed.
- **The month comes from the file, not its name.** File names drift ("UpdateNov", "Update Sept25 .pptx", "May25V2"); the
  title slide says "Monthly Update Nov 2026". A combined "Jan/Feb 2026" deck is filed under one month and covers both.
  A file whose month can't be read is kept aside and raised, never guessed.
- **It never deletes a local copy, and never overwrites a markdown file it didn't write.**

## Install

Windows (x64) only; nothing else is needed.

1. Download `sharepoint-files-<version>-win-x64.zip` from [Releases](https://github.com/gareth-jones-zen/sharepoint-files/releases).
2. Unzip it to a folder that will stay put, such as `%LOCALAPPDATA%\Programs\sharepoint-files`. The scheduled task runs the program from there.
3. Run the commands below from that folder, or add it to your `PATH`.

It holds two programs: `sharepoint-files.exe`, for a console, and `sharepoint-files-background.exe`, the same program
with no window, which the scheduled task runs.

## Getting started

```
sharepoint-files config        # create the settings file and say where it is
sharepoint-files sign-in       # once: a browser opens to sign in to Microsoft 365
sharepoint-files plan          # what's in the folders, each file's month, what a run would do (reads only)
sharepoint-files backfill --months 12   # file the last 12 months (no summary queued)
sharepoint-files autostart on  # then daily, and at logon
```

All commands take `--config <file>` before the command. `plan`, `run` and `backfill` take `--source NAME` to work on
one source.

| Command | What it does |
|---|---|
| `plan` | Lists every folder and every file in it: which are taken by name, each one's month (read from the file, in memory), and whether a run would file it, keep it as an earlier version, skip it as a copy or as too old. Writes nothing |
| `run [--dry-run]` | Files what's new or changed, and queues the summary job for a new month. What the scheduled task runs; outside `[schedule]`'s hours and days it does nothing. `--dry-run` is `plan` |
| `backfill --months N` (or `--since YYYY-MM`) `[--dry-run]` | Files everything from that month on, overriding the source's `since`. Queues no summary job: a summary nobody reads isn't worth writing. `--dry-run` says what it would do |
| `summary SOURCE YYYY-MM [--dry-run]` | Queues the source's job for a month already filed (after a backfill, or to run it again) |
| `convert FILE.pptx [--out FILE] [--drop PATTERN]` | Any deck to markdown, on the console or to a file. No sign-in, no settings |
| `sign-in` | Signs in at a console (a browser opens). Nothing else ever opens a browser |
| `autostart on \| off \| restart \| status` | The scheduled task, `sharepoint-files run`, from `[schedule]` |
| `config` | Creates the settings file if it's missing, and prints where it is |

Exit codes: 0 done; 1 something failed (a folder, a file, a commit); 2 the settings, the arguments, the sign-in or a
permission.

## Settings

```toml
base = "base-config.toml"     # optional: settings shared with other tools (sign-in, paths, [git], [review])
login_hint = "you@example.com"
# settle_minutes = 5              # quiet retries for this long after a wake or logon (0.2.0; 0 to 60, 0 off; usually from the base)
# scope = "Files.ReadWrite.All"   # or Files.Read.All: the one permission it asks for
# log_file, state_file            # default %LOCALAPPDATA%\sharepoint-files\
# journal_file = "%LOCALAPPDATA%/my-tools/journal.jsonl"   # the shared activity journal (optional)

[[source]]
name = "monthly-update"                    # names review items and the job's input; lower case and hyphens
page = "https://example.sharepoint.com/sites/Team/SitePages/Monthly-Update.aspx"   # for the record
folders = [
  { url = "https://example.sharepoint.com/sites/Team/SiteAssets/SitePages/Monthly-Update", label = "the page's folder" },
  { url = "https://example.sharepoint.com/sites/Team/Shared Documents/Archive", label = "the archive" },
  { url = "https://example.sharepoint.com/sites/Other/Shared Documents/Old", label = "the team archive", note = "from the team's archive, not published" },
]
match = '(?i)monthly.update'               # file names to take (default: every file of the types below)
exclude = '(?i)\btest\b'                   # and names to leave out
types = ["pptx"]
title = '(?i)Update\s+(?P<month>[A-Za-z]+)(?:\s*/\s*(?P<month2>[A-Za-z]+))?\s+(?P<year>\d{4})'
combined = "last"                          # "Jan/Feb 2026" filed under February ("first": January)
drop = ['(?i)^classified as \w+$']         # paragraphs left out of the markdown (a label on every slide)
# periods = { "Monthly Update Special.pptx" = "2026-01" }   # a file's month, where the file doesn't say
originals = "~/OneDrive/Reports/monthly-update"   # the files themselves and their PDFs: keep this outside the repo
folder = "../reports/monthly-update"               # the markdown
filename = "{yyyy}-{mm}-deck.md"
max_mb = 50                                # larger files are raised, not downloaded
since = "2026-01"                          # nothing for an earlier month is filed
job = "monthly-update"                     # a claude-headless job queued for each new month (optional)
review = false                             # true: a review item for each new month as well
# enabled = false                          # 0.3.0: kept in the settings, not read (default true)

[claude_headless]                          # needed when a source names a job
config = "claude-headless.toml"            # the claude-headless settings that define the job
# exe = "%LOCALAPPDATA%/Programs/claude-headless/claude-headless.exe"
# inputs = "%LOCALAPPDATA%/sharepoint-files/jobs"   # where each job's input is written

[git]                                      # commit the markdown it writes (optional)
repo = ".."

[review]                                   # where its items go (optional)
file = "%LOCALAPPDATA%/my-tools/review.json"
source = "sharepoint-files"

[schedule]
daily_at = "07:45"
at_logon = true
```

- **Paths** are relative to the settings file; `~`, `%VARIABLES%` and a base's `[paths]` work in all of them.
- **A folder's URL** is the folder's own address as SharePoint shows it in the browser's address bar when you open
  it in its library, or its "Copy link" with the query string taken off. Spaces may be written as spaces. A view's
  address (`.../Forms/AllItems.aspx?id=...`) isn't a folder's.
- **`title`** is a pattern (Python's `re` dialect) run over the first slide's text, title first. It needs named groups
  `month` (a month's name, "Sept" and "September" alike, or its number) and `year` (four digits, or two for 20xx);
  `month2` is the end of a combined "Jan/Feb". The default finds the first month and year anywhere on the slide, with
  or without a day ("12th Dec 2024").
- **`name_pattern`** is the same, run over the file name, for files that aren't decks (a PDF kept as it is).
- **`periods`** names a file's month by its name: the answer to a "which month?" item, or a correction.
- **`filename`** takes `{yyyy}`, `{mm}`, `{period}` (YYYY-MM) and `{source}`.
- **`enabled = false`** (0.3.0) keeps a source in the settings without reading it: `run`, `plan` and `backfill`
  skip it (one line says so) unless `--source` names it. With every source off, or none at all, a run is a quiet
  no-op: no sign-in, nothing written, nothing notified.
- **A base**: a base's `login_hint`, `tenant`, `msal_cache` and `journal_file` are used when this file doesn't set
  them; its `[git]` and `[review]` fill in this file's own sections (even empty ones).

## How each file is judged

Every folder of a source is listed first (if one can't be read, nothing is done for that source this run). Then each
file whose name matches, of the types named, is looked at in order of preference: the first folder's first, the newest
first within a folder.

**A folder you can't read is the exception (0.3.0):** Graph's 403 with the permission held, or a 404 (a folder moved,
deleted or not shared with you). It's skipped and the source reads the folders it can, so someone who can open only
the archive still gets its files; the log says so, and one `access/refused` review item is raised for the source
(below). It's never a failure or a notification, and the run's `checked` stamp is still written. When the folder can
be read again its item is cleared, and a month its copy holds replaces a less preferred folder's as usual.

| What | Shown as | What happens |
|---|---|---|
| Read before, same cTag | its status | Nothing: not downloaded again |
| Last changed before the month before `since` | `old` | Not downloaded: it can't be for a month in range |
| Over `max_mb` | `too-big` | Not downloaded; a `too-big` item, once per version of the file |
| Its month can't be read | `unknown` | Kept as `unknown-<name>` in originals; an `unknown-period` item asks which month (answer with `periods`) |
| A month before `since` | `old` | Recorded, not kept |
| A month nothing has yet | `new` / `filed` | Kept as `YYYY-MM.pptx` with `YYYY-MM.pdf`, converted, committed |
| The same file, new content | `changed` | The old copy kept as `YYYY-MM-vN.pptx` (and its PDF); the markdown rewritten, with `replaces:`; a `changed` item if its summary was already queued |
| A month held by a less preferred file (another folder's, or an older one in the same folder) | `replaces` | As `changed`: the one it replaces is kept as `-vN` |
| An older file in the same folder, for a month already filed | `version` | Kept as `YYYY-MM-vN.pptx`, not converted |
| A month a more preferred folder has | `duplicate` | Recorded, not kept |
| The same content under a new cTag | its status | Nothing ("its tag changed, its content didn't") |

**Downloads go to `<name>.partial` first** and are then moved into place, so a half-written file never replaces a
whole one.

## What it writes

**In `originals`** (outside the repo): `YYYY-MM.pptx`, `YYYY-MM.pdf` (Graph's conversion, `?format=pdf`, for Office
files), earlier versions as `YYYY-MM-vN.*`, and `unknown-<name>`.

**In `folder`**, for a deck: `YYYY-MM-deck.md` (by default), whose frontmatter is the record:

```yaml
---
title: "Monthly Update"              # the first slide's title
period: 2026-02
covers: [2026-01, 2026-02]           # only for a combined deck
file: "Monthly Update - Jan.pptx"
source: "https://example.sharepoint.com/sites/Team/Shared%20Documents/Archive/Monthly%20Update%20-%20Jan.pptx"
from: "the team archive"             # the folder's label
note: "from the team's archive, not published"   # the folder's note, if it has one
page: "https://example.sharepoint.com/sites/Team/SitePages/Monthly-Update.aspx"
modified: 2026-02-23T10:00:00Z
fetched: 2026-12-01T07:45:12
original: "C:/Users/you/OneDrive/Reports/monthly-update/2026-02.pptx"
pdf: "C:/Users/you/OneDrive/Reports/monthly-update/2026-02.pdf"   # or "none (why)"
sha256: 3f5a...
slides: 46
replaces: "..."                      # when it replaced an earlier copy
written: automatically by sharepoint-files (source monthly-update)
---
```

**The conversion**, from the deck's Open XML (no Office, no Python), is [background-tools-lib](https://github.com/gareth-jones-zen/background-tools-lib)'s
`Decks`, shared with doc-filer. Its picture extraction stays off here: the PDF kept beside each deck shows the pictures.

- `## Slide N: <title>` for each slide in the deck's order, `(hidden)` after a hidden one's.
- Text frames in reading order (top to bottom, then left to right), placeholders where their layout puts them, groups
  placed in slide space; several paragraphs become bullets, nested by their level.
- Tables as markdown tables (merged cells blank, `|` escaped). Charts as their type and title and a table of the
  cached series. SmartArt as bullets. Pictures as `[image: <alt text>]`, embedded objects as `[embedded object]`.
- **A slide with no readable text says so and names its page in the PDF** (a slide that's a picture of a summary, say).
- Speaker notes under `Notes:`, quoted.
- Only the slides are read, never the layouts or masters, so "Click to edit Master title style" never appears.
- Paragraphs matching a `drop` pattern are left out.

**The state** (`state_file`, outside the repo): each file's id, cTag, month, hash and what was done; `checked`, the
time of the last run that listed every folder (for a watchdog).

## The summary job and review items

**A job is queued only for a new month newer than any filed before**, on a `run` (never a backfill). **A source's
first fill by a run** (0.3.0: a new install's first run, filing everything from `since`) queues the newest month only,
so the first summary has the month before to compare with. The tool writes the input to `inputs/<source>-<YYYY-MM>.json` and runs
`claude-headless --config <config> queue <job> --input <file>`:

```json
{"source": "monthly-update", "period": "2026-11", "received": "2026-11-01T00:00:00+00:00", "title": "Monthly Update",
 "file": "Monthly-Update---Nov.pptx", "markdown": "reports/monthly-update/2026-11-deck.md", "previous_period": "2026-10",
 "previous": "reports/monthly-update/2026-10-deck.md", "pdf": "C:/.../2026-11.pdf", "original": "C:/.../2026-11.pptx",
 "url": "https://...", "from": "the page's folder", "page": "https://..."}
```

`received` is the month's first day, so a claude-headless job's `{date:yyyy-MM}` is the month. Paths in the repo are
relative to `[git]`'s repo. The job (its prompt, output, review item) is claude-headless's; the right-hand kit has one for a
monthly deck.

**Review items** (to `[review]`, as `source/type`):

| Type | When | Its fields |
|---|---|---|
| `new` | A new month was filed, with `review = true` | `from`, `period`, `markdown` |
| `unknown-period` | A file's month can't be read | `file`, `kept`, `url`, `fix` |
| `too-big` | A file is over `max_mb` | `file`, `size_mb`, `url` |
| `changed` | A month whose summary was queued was refiled | `period`, `markdown`, `replaces`, `fix` |
| `not-ours` | The markdown path holds a file it didn't write | `period`, `markdown`, `original`, `fix` |
| `not-committed` | `[git]` refused the commit | `error`, `files` |
| `queue-failed` | claude-headless wouldn't queue the job | `period`, `error`, `rerun` |

**A folder you can't read** (0.3.0) is one item per source under the queue source `access`, type `refused` (shared
with every tool that reads someone else's content, so one review guide covers them), with `tool`, `name` (the
source), `reason`, `since` and `fix`. It's raised once, not again while the folder stays unreadable (even if you've
cleared it), and cleared when the folder reads again or the source is switched off or removed. What's refused is
remembered in `sharepoint-files-access-refused.json` beside `state_file`. It's background-tools-lib's
`AccessRefusals`.

**The activity journal** (`journal_file`): a line per file kept, `what` = `file` (a new month) or `refile` (changed or
replaced), `subject` the file's name, `rule` the source, `why` the month and folder, `item` the markdown's path,
sensitivity `private`. No undo: the files stay.

## Committing: `[git]`

With `[git]`, each run's markdown is committed, **and only those files**: anything else changed or staged in the
repository is left as it is. The message names the source and months (`File monthly-update 2026-11
(sharepoint-files)`), never a file's contents. A commit that fails is raised (`not-committed`); a push that fails is
logged. git not installed, or a folder that isn't a repository's top, is quiet: the files are written, not committed.
It's [background-tools-lib](https://github.com/gareth-jones-zen/background-tools-lib)'s `RepoCommit`.

## Running daily: `autostart`

```
sharepoint-files autostart on       # the task 'sharepoint-files run', from [schedule]; and a run now
sharepoint-files autostart status   # says when [schedule] has changed since it was registered
sharepoint-files autostart off
```

The task runs `sharepoint-files-background.exe --config <file> run` as you, only while you're logged on, with no admin
rights; a missed run is caught up. `[schedule]` is background-tools-lib's shared table (`daily_at`, `every_minutes`,
`at_logon`, `after_unlock_minutes`, `hours`, `days`, `end_date`); the default is daily at 07:45 and at logon.

The task lives in Task Scheduler's own folder for your user (0.2.0; one registered earlier keeps working in the root
until the next `autostart on` moves it), and `autostart on` or `off` changes only a task that runs this copy's exe.
With `RIGHT_HAND_TASKS=off` set, `autostart` changes nothing (for test machines). When Task Scheduler refuses a
change, or the task belongs to another copy, `autostart` prints the reason on one line (with "Run `autostart on` again
in a minute." where retrying may help) and exits 1 (0.3.1).

## When something fails

- **Success is silent.** The log (`log_file`) has a line for each file filed, and the journal a line each.
- **A failure that may clear by itself** (the network, Graph, a folder briefly unreadable) is logged, and notified on
  the third failed run in a row; **one that won't** (the settings, the sign-in, a permission) at once. Once, until a run
  succeeds.
- **Quieter just after a wake (0.2.0).** The task often starts as the laptop wakes or you log on. A failure that
  passes by itself (the sign-in not ready, the network, a file held open) in the first **`settle_minutes`** (top level,
  usually in the base file; a whole number from 0 to 60, **default 5**, 0 turns it off) isn't counted or notified: the
  log says `settle: held, not notified: ...`, and the run tries again after 15 seconds, then every 30 seconds. Only a
  failure still there after the window is handled as above, with "(also failing since 08:44, just after waking)".
  **Graph throttling** (a 429, or a 503 with a Retry-After: every tool runs at once on a wake) is held the same way
  (0.3.2), whether it hits a folder's listing, a download or the PDF conversion, and is never taken for a folder you
  can't read; outside the window it's a failure as before. From 0.3.3 the tools share a cap of three Outlook requests
  in flight at once (background-tools-lib's); sharepoint-files calls only SharePoint and OneDrive, which aren't
  Outlook's, so it's never held by it.
- **A permission or sign-in problem says which kind it is**, through background-tools-lib's permission helper: not
  consented (run `sharepoint-files sign-in`), needs an admin's approval (the request for IT, word for word), or the
  sign-in expired. Nothing local is touched. **Refused by Graph with the permission held, or not found** (a folder you
  can't read) isn't a failure (0.3.0): the folder is skipped and one `access/refused` item raised, as above.
- **Graph's PDF conversion failing** isn't a failure: the original and the markdown stand, and the frontmatter says
  `pdf: "none (why)"`.
- **One file that can't be read** (not a deck, damaged) fails that file only; it's tried again next run.

## Sign-in and permissions

It signs in as Microsoft's "Microsoft Graph Command Line Tools" app, so there's no app to register, and only reads:
every call is a GET.

- **It needs `Files.ReadWrite.All` by default** (`scope`), the permission that reaches every SharePoint library you
  can open, Site Assets included. `Files.Read.All` is enough if your sign-in holds that instead.
- **It doesn't read the page itself.** Which file a page shows needs `Sites.Read.All`; watching the page's folder
  needs only the files permission. A file uploaded to that folder before the page is saved would be taken early.
- `msal_cache` shares another tool's sign-in; `tenant` pins the organisation.

The Graph calls: `GET /shares/u!{url}/driveItem` (a folder's address to its drive and id), `GET
/drives/{d}/items/{i}/children` (the listing), `.../content` (the file) and `.../content?format=pdf` (Graph's PDF).

## Building

It's .NET 11, published as Native AOT. It needs [background-tools-lib](https://github.com/gareth-jones-zen/background-tools-lib)
checked out beside this repository (or set the `BackgroundToolsLib` property to a checkout elsewhere), then:

```
dotnet test -c Release
dotnet publish src/SharePointFiles.Console -c Release -r win-x64 -o out
dotnet publish src/SharePointFiles.Background -c Release -r win-x64 -o out
```

The tests build small made-up decks in code. A tag `v*` builds and publishes a release.
