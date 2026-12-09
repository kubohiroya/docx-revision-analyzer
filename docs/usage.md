# Usage

English | [日本語](./usage.ja.md) · [Back to the README](../README.md)

Each command's options and how to read the figures it draws. For running it together with Word and Teams, see the [operations guide](operations-guide.md); for the JSON output and highlight rules, see [advanced usage](advanced.md).

Invoke the CLI as `docx-revision-analyzer <subcommand> [arguments] [options]`.
Use `docx-revision-analyzer --help` for the command list, and `docx-revision-analyzer flow --help` or `docx-revision-analyzer help flow` for detailed help.
`--lang en` / `--lang ja` can appear before or after the subcommand. See [Installation](installation.md#migrating-from-the-separate-commands) for migration and differences from the published release.

**Contents**

- [1. `docx-revision-analyzer chart` — SVG chart of the revision history](#1-docx-revision-analyzer-chart--svg-chart-of-the-revision-history)
- [2. `docx-revision-analyzer flow` — edit flow across editing sessions](#2-docx-revision-analyzer-flow--edit-flow-across-editing-sessions)
- [3. `docx-revision-analyzer score` — AI-misuse suspicion score](#3-docx-revision-analyzer-score--ai-misuse-suspicion-score)
- [4. `docx-revision-analyzer snapshot` — archive and chart submissions over time](#4-docx-revision-analyzer-snapshot--archive-and-chart-submissions-over-time)
- [5. `docx-revision-analyzer versions` — the document as it was at earlier points in time](#5-docx-revision-analyzer-versions--the-document-as-it-was-at-earlier-points-in-time)
- [Detecting traces of tampering](#detecting-traces-of-tampering)
- [When timestamps are missing (`--preserve-history`)](#when-timestamps-are-missing---preserve-history)
- [Settings file](#settings-file)
- [Language](#language)
- [Desktop app (preview)](#desktop-app-preview)
  - [Saved-version branch timeline](#saved-version-branch-timeline)
  - [Export a saved-version comparison as HTML](#export-a-saved-version-comparison-as-html)

## 1. `docx-revision-analyzer chart` — SVG chart of the revision history

```bash
docx-revision-analyzer chart <input.docx> [input2.docx ...] [options]
```

Multiple input files can be given at once. Each is processed independently, and a failure on one does not stop the rest. `-o/--output` can only be used with a single input file. On Windows, specify the subcommand explicitly (see [Windows](installation.md#windows)).

| Option | Description | Default |
|---|---|---|
| `-o, --output <file.svg>` | Output SVG path (single-file use only) | `<input filename>.svg` |
| `-b, --bucket <spec>` | Time bucket granularity: `auto`\|`second`\|`minute`\|`hour`\|`day`, or a number of seconds | `auto` |
| `-p, --gap-threshold <hours>` | Threshold (in hours) used to tell "periods of continuous editing" apart from "periods with no activity". When set, renders a separate, detailed chart per period and lays them out horizontally (see below) | unset (renders one single chart) |
| `-w, --width <px>` | Image width | `1100` (auto-computed from content when `-p` is used) |
| `-H, --height <px>` | Image height | `550` |
| `-t, --title <text>` | Chart title | `Revision history: <file name> (last modified <last-modified time>)` |
| `--bulk-chars <n>` | Treat insertions by the same author at the same time totalling at least this many characters as a bulk insertion (same rule as `docx-revision-analyzer flow`) | `150` |
| `--json [file.json]` | Also write the analysis (insertion windows and their features) as JSON. See [Analysis JSON](advanced.md#analysis-json---json) | off (`<output>.json` when given without a name) |
| `--rules <file>` | Rules file that assigns highlight levels to insertion windows (replaces `--bulk-chars`). See [Highlight rules](advanced.md#highlight-rules---rules) | none |
| `--window-seconds <s>` / `--window-chars <n>` / `--window-paras <n>` | Insertion windows: time window Δt, and distance in the document in characters / paragraphs. Overrides the rules' `window` | from the rules |
| `--template <file.docx>` | The template you handed out; each file is checked against it for traces of tampering ([Detecting traces of tampering](#detecting-traces-of-tampering)) | none |
| `--no-tamper-check` | Don't check for traces of tampering (no warning, no `-tampered`) | off |
| `--preserve-history` | If the document removes personal information (tracked-change authors and dates) on save, remove that setting, turn Track Changes on, and save it in place (the original is kept as a backup; fails if the document is open). `--preserveHistory` also works. See [When timestamps are missing](#when-timestamps-are-missing---preserve-history) | off |
| `--check-history-settings` | Don't draw a chart; only check the settings and print `ok` or `needs-fix` on the first line, followed by the confirmation text when `needs-fix` | off |
| `--lock` | Don't draw a chart; lock Track Changes in the given template and overwrite it (the original is kept as a backup). See [Locking with these tools](operations-guide.md#2-lock-tracking-optional) | off |
| `--drop` | Desktop drag-and-drop launch mode. When `-o` isn't given, names each output `<same directory as its input>/<filename>-<that input file's last-modified time>.svg` instead of the plain `<filename>.svg` default. Intended for the macOS Finder droplet or a launcher that supplies the subcommand on Windows (see [Installation](installation.md#finder-drag-and-drop-app-macos-only)) (or any other double-click/drag-drop launch with no terminal attached). On Windows, also shows a native message box summarizing the result | off |
| `--lang <en\|ja>` | Display language for messages and the figure (see [Language](#language)) | OS locale |

### How to read the chart

![Sample docx-revision-analyzer chart output](../fixtures/chart-demo.png)

This is the output of the command below for `fixtures/chart-demo.docx` (three writing sessions over two days: typed
in small steps while trimming a draft in deletions of varying size here and there, with one bulk paste at the start of
the second session, 14:50). With `-p 2` the chart is split at idle gaps longer than two hours, and the length of each
gap (4.5 h, 17 h) is shown between the periods.

```bash
docx-revision-analyzer chart fixtures/chart-demo.docx -p 2
```


- **X-axis**: time (aggregated per bucket)
- **Upward bars**: characters inserted within that bucket, stacked from the bottom in this order (same rules as
  `docx-revision-analyzer flow`):
  - **Green (fine-grained editing)**: insertions that are neither bulk nor moved
  - **Orange (bulk insertion)**: insertions by the same author at the same time totalling at least `--bulk-chars`
    characters — Word records a pasted passage as one insertion per paragraph, all with the same timestamp
  - **Blue (moves/reordering)**: insertions (20+ characters) matching text deleted elsewhere in the document, e.g.
    copy + paste + delete; shown (and listed in the legend) only when present
- **Downward bars (red)**: characters deleted within that bucket (shown as an absolute value)
- **Line (dark gray, right axis)**: the document's total character count at the end of each bucket (the estimated character count before tracking began, plus the running net change since then)

Changes Word recorded as moves (`w:moveFrom` / `w:moveTo`) don't change the character count and aren't included in
the bars.

```bash
docx-revision-analyzer chart fixtures/natural-writing.docx -o out.svg
```

Sample outputs are bundled under `fixtures/*.svg` (and `fixtures/*.png` for a
quick visual preview).

### The `-p` option: a detailed view per editing period

Passing `-p <hours>` treats any gap between two consecutive revision events
that exceeds that threshold as an "idle period", and splits the timeline
there. **Each period of continuous editing (a "session") gets its own
independent chart, laid out side by side.** Because each session is bucketed
independently, short bursts of editing that would otherwise be flattened into
a handful of coarse buckets in a single multi-day chart become visible in
detail, session by session.

Between two sessions, a narrow dashed gap — just wide enough for a label like
`"12 h"` (about 4 characters) — is inserted to show how long that idle period
was. The vertical scale for inserted/deleted characters, and the scale for
the total-character-count line (right axis), are shared across all sessions
so activity levels remain comparable. The total-character-count line is kept
as a separate polyline per session rather than one continuous line, so it
never visually bridges a gap where no time actually elapsed.

```bash
docx-revision-analyzer chart fixtures/multi-session.docx -p 12 -o out.svg
```

`fixtures/multi-session.docx` (writing spread across 3 days, with 29-hour and
20.5-hour idle gaps) is bundled as a test case; its `-p 12` output is at
`fixtures/multi-session-p12.svg` / `.png`. Compare it against the single-chart
rendering (`fixtures/multi-session-single.svg` / `.png`, generated without
`-p`) to see how much detail session-splitting recovers.

---

## 2. `docx-revision-analyzer flow` — edit flow across editing sessions

Splits the Track Changes history into sessions of continuous editing and draws, left to right in time order, the
document at the start of the first session and at the end of every session as columns of page thumbnails (a
schematic, not Word's real layout). Between two columns, bands connect each paragraph/figure/table as it changed during
that session. Nothing changes between sessions, so each session's end column doubles as the next session's start.

```bash
docx-revision-analyzer flow fixtures/flow-demo.docx -o flow.svg

# Limit the period and split sessions at idle gaps longer than 2 hours
docx-revision-analyzer flow report.docx --from 2026-06-01 --to "2026-06-02 18:00" -p 2
```

![Sample docx-revision-analyzer flow output](../fixtures/flow-demo.png)

| Option | Description | Default |
|---|---|---|
| `-o, --output <file.svg>` | Output SVG path | `<input name>-flow.svg` |
| `-p, --gap-threshold <hours>` | Start a new session after an idle gap longer than this | `1` |
| `--from <datetime>` / `--to <datetime>` | Period to analyze (local time, `2026-06-01` or `"2026-06-01 09:30"`; a date-only `--to` includes that whole day) | everything |
| `--bulk-chars <n>` | Treat insertions made at the same time totalling at least this many characters as a bulk insertion | `150` |
| `--json [file.json]` | Also write the analysis (insertion windows and their features) as JSON. See [Analysis JSON](advanced.md#analysis-json---json) | off (`<output>.json` when given without a name) |
| `--rules <file>` | Rules file that assigns highlight levels to insertion windows (replaces `--bulk-chars`). See [Highlight rules](advanced.md#highlight-rules---rules) | none |
| `--window-seconds <s>` / `--window-chars <n>` / `--window-paras <n>` | Insertion windows: time window Δt, and distance in the document in characters / paragraphs. Overrides the rules' `window` | from the rules |
| `--template <file.docx>` | The template you handed out; each file is checked against it for traces of tampering ([Detecting traces of tampering](#detecting-traces-of-tampering)) | none |
| `--no-tamper-check` | Don't check for traces of tampering (no warning, no `-tampered`) | off |
| `--page-width <px>` | Width of each page thumbnail | `150` |
| `--slope-width <px>` | Width of the band area between two thumbnail columns | `72` |
| `-t, --title <text>` | Title | `Edit flow: <file name> (last modified <last-modified time>)` |
| `--drop` / `--preserve-history` / `--check-history-settings` | Same as `docx-revision-analyzer chart`; `--drop` writes `<file name>-flow-<last-modified time>.svg` | |
| `--lang <en\|ja>` | Display language for messages and the figure (see [Language](#language)) | OS locale |

If there are no timestamped revisions, or none in the requested period, no SVG is written and the tool exits with an error.

### How to read it

- **Each column**: the first is the document just before session 1's first change; the others are the document at the
  end of each session (earlier changes applied, later ones undone), page by page. Gray bars are body lines, dark bars
  headings, bluish bars tables, crossed boxes figures. A column's heading also shows the idle gap that follows it.
- **Bands between two columns** show one session: they connect each paragraph/figure (a whole table counts as one) from its start position
  and height to its end position and height: a band that widens gained content, one that narrows lost it. A red band
  that ends in the middle was deleted during the session; a band that grows out of the middle was added (orange if
  bulk-inserted, green otherwise); gray means unchanged.
- **Blue (moves/reordering)**: a blue band runs from where the text was to where it went; where the order changed it
  crosses the other bands. Paragraphs that received moved text are painted blue.
- **Marks at a page's right edge**: paragraphs/figures deleted (red) or moved away (blue) in the next session.
- **Green (fine-grained editing)**: paragraphs that received many small insertions/deletions in the session.
  Intensity is the larger of (fine-edit characters ÷ paragraph length) and (number of fine edits ÷ 8), capped at 1.
- **Orange (bulk insertion / replacement)**: the share of the paragraph that arrived as a bulk insertion in the
  session. Intensity is bulk-inserted characters ÷ paragraph length.
- Green and orange are painted on the session's end column. A paragraph with both is filled with the stronger color, and
  the other is shown as a thin bar on its left.
- **Below each band area**: session start/end (month/day hour:minute), total inserted/deleted characters, and how much
  of the insertion was bulk.

### How bulk insertions are detected

When you paste several paragraphs, Word records each paragraph as a separate insertion (`w:ins`) with the same
timestamp. Insertions by the same author with the same timestamp are therefore grouped, and a group totalling at least
`--bulk-chars` characters counts as a bulk insertion. Deletions by the same author at the same timestamp as a bulk
insertion are treated as the replaced text and not counted as fine-grained editing.

### How moves and reordering are detected

How Word records reordering depends on how it was done:

- **Cut + paste, or drag and drop**: with "Track moves" on (the default), Word records a move
  (`w:moveFrom` / `w:moveTo`); source and destination are paired by the range name Word assigns.
- **Copy + paste + delete**, and cut + paste that Word didn't record as a move: recorded as an insertion plus a
  deletion. If inserted text (20+ characters) matches text deleted anywhere in the document, it's treated as
  reordering/duplication within the document, and if the matching deletion is in the same session the two are
  connected with a blue band.

Either way, reordered text counts neither as a bulk insertion (orange) nor as fine-grained editing (green). The caption
shows it as "N chars moved/reordered" (the total inserted/deleted characters still include reordering recorded as
insertion + deletion).

### Limitations

- Pages are a schematic, not Word's actual layout. These are reproduced from the document's settings:
  - per-section page size, margins and document grid, columns (two columns, a one-column title over two-column text
    with a continuous section break, column breaks), and vertical text
  - paragraph spacing, line spacing, indents, alignment and font size; pagination rules (keep with next, keep lines
    together, widow/orphan control); footnotes
  - table column widths and row heights; figure sizes and text wrapping around floating figures
  - for earlier sessions, the paragraph formatting and section settings in effect at that time (formatting changes
    recorded in the tracked changes)

  How many characters fit on a line (line-breaking rules, character spacing, English word wrap) and the height of a
  line depend on font metrics, so they are approximate. For the final state, the page breaks Word recorded when it
  last saved (`w:lastRenderedPageBreak`) are used as hints; documents without them are calibrated so the final state
  matches the page count Word saved (`docProps/app.xml`). Page breaks for earlier sessions have no such hints and are
  approximate.
- Word keeps no record when you delete text you inserted yourself, so text written and deleted within a session is
  not counted.
- Word often records timestamps to the minute, so typing more than `--bulk-chars` characters within one minute can
  also be classified as a bulk insertion.
- Formatting-only changes are not colored. Reordering recorded as insertion + deletion is detected only when the text
  matches exactly (ignoring whitespace); anything edited after pasting counts as editing, not reordering. An added figure with no text is
  shown as "added" (green) in the bands, but its paragraph isn't painted. Only the body
  (`word/document.xml`) is analyzed — footnotes, headers, and text boxes are not.
- Bulk-insertion detection is a heuristic, not evidence of misconduct (same caveat as `docx-revision-analyzer score`).

---

## 3. `docx-revision-analyzer score` — AI-misuse suspicion score

```bash
docx-revision-analyzer score <input.docx> [options]
```

| Option | Description | Default |
|---|---|---|
| `-o, --output <file.json>` | Where to write the result (stdout if omitted) | - |
| `--min-chars <n>` | Insertions smaller than this are always ignored (avoids false positives) | `20` |
| `--burst-low <n>` | Character-count threshold below which the burst score is 0 | `20` |
| `--burst-high <n>` | Character-count threshold above which the burst score is 100 | `300` |
| `--rate-low <cps>` | Insertion-speed threshold (chars/sec) below which the rate score is 0 | `8` |
| `--rate-high <cps>` | Insertion-speed threshold (chars/sec) above which the rate score is 100 | `40` |
| `--max-weight <0-1>` | Weight given to the single most suspicious event in the overall score (the rest is a character-weighted average) | `0.6` |
| `--pretty` | Pretty-print the JSON output | off |
| `--lang <en\|ja>` | Display language for messages and the figure (see [Language](#language)) | OS locale |

```bash
docx-revision-analyzer score fixtures/suspicious-paste.docx --pretty
```

### How the score is computed

Word records every inserted run of text as a `w:ins` element, timestamped to
the second. **When someone types and reviews their own text through Word's
UI, a single insertion event rarely grows by more than a few dozen
characters at once.** By contrast, **pasting in a finished passage written
externally (e.g. by an AI writing tool) typically adds several hundred
characters in a single insertion event, within one or two seconds.** This
tool looks for exactly that difference.

For each insertion event, two sub-scores (0–100) are computed, and the larger
of the two becomes that event's suspicion score:

- **Burst score**: how large the event is by itself (0 at or below
  `--burst-low` characters, 100 at or above `--burst-high`, linearly
  interpolated in between)
- **Rate score**: the implied insertion speed (characters/second) since the
  previous insertion event (0 at or below `--rate-low` cps, 100 at or above
  `--rate-high` cps, linearly interpolated)

Insertions smaller than `--min-chars` are always scored 0, to avoid false
positives from ordinary small edits.

The document-level score is a weighted blend:

```
score = max_weight × (score of the single most suspicious event)
      + (1 − max_weight) × (character-weighted average score across all events)
```

with `max_weight = 0.6` by default. Using only the maximum makes the score
too sensitive to a single false positive; using only the average lets one
large paste get diluted by many ordinary edits. Blending the two avoids both
failure modes.

`riskLevel` is a rough guide: `low` (0–19) / `medium` (20–44) / `high`
(45–74) / `very_high` (75–100).

### ⚠️ Limitations — please read before relying on this

This score is a **statistical heuristic — it is not proof of misconduct**.
It can score legitimately high in cases such as:

- Very fast typists, or people using voice dictation
- Someone who drafted in a separate notes app or editor and pasted the
  result into Word (their own writing can still look like "one big instant
  insertion" the moment it's pasted)
- Pasting a large table or a mechanically-generated reference list

Conversely, it can miss real cases, such as:

- AI-generated text that was slowly copied by hand, character by character
- A pasted passage that was subsequently reworked heavily enough to break it
  into many small insertion events

For these reasons, **treat this score only as a signal to look into further,
and always have a human (e.g. an instructor) make the final judgment call in
context.** It is strongly recommended that this never be used to
automatically penalize a student or author.

Other technical constraints:

- Documents saved with Word's "Remove personal information from file properties on save"
  option lose the `w:date` (and author) of every tracked change, so they cannot be analyzed.
  The tools report how many undated revisions were found in that case.
- `w:date` timestamps have one-second resolution, so sub-second gaps can't be
  distinguished.
- `w:moveFrom` / `w:moveTo` (drag-and-drop moves within the same document)
  are not treated specially in this version; depending on the Word version
  and settings, a move may be counted the same as a plain insertion.
- By default, only `word/document.xml` (the document body) is analyzed;
  Track Changes inside headers, footers, comments, or footnotes are not
  included.

---

## 4. `docx-revision-analyzer snapshot` — archive and chart submissions over time

Archives the submissions (snapshots) of a long-running document, such as a thesis handed in at the end of each
sprint, and analyzes them as one history. For the workflow, see
[Long-running writing](operations-guide.md#long-running-writing-such-as-a-thesis-submissions-at-each-sprint).

```bash
# Sprint 1: pass the folder of submissions (the first one is checked against the template you handed out)
docx-revision-analyzer snapshot archive/ submissions-sprint1/ --template template.docx

# Later sprints: pass that sprint's folder to the same archive
docx-revision-analyzer snapshot archive/ submissions-sprint2/

# Redraw the figures and the index from what is archived
docx-revision-analyzer snapshot archive/
```

For each submission it:

1. **Archives** it in the document's folder as `<name>-s01.docx`, `<name>-s02.docx`, … and records each one
   (source, time archived, SHA-256) in `snapshots.json`. A file identical to the previous submission is not archived
   again.
2. **Checks** it against the previous submission for [traces of tampering](#detecting-traces-of-tampering) (the
   first one against `--template`). Because the previous submission is the reference, `untrackedText` (text typed
   outside Track Changes) is checked even without a template. The lock's password is not compared, since the
   teacher re-locking the file to accept changes changes its hash. It also reports `datedBeforePrevious` when changes
   first seen in a submission are dated before the last change of the previous one (a file edited elsewhere swapped
   in, or rewritten dates).
3. **Draws each submission's figures**: a chart (`<name>-s01.svg`) and a flow (`<name>-s01-flow.svg`), with
   `-tampered` added when traces were found.
4. **Charts the whole history** (`<name>-through.svg`): one panel per submission, labeled "#1", "#2", … above
   it (in red when traces were found). Only the changes new in each submission are counted, so changes left in a
   file handed back without accepting them are not counted twice (changes with the same type, author, date and text
   are treated as the same change).
5. **Writes an index** next to the documents: `index.html` (links to every figure) and `summary.csv` (for Excel).

A document is identified by its path relative to the folder you pass (without the extension), so passing the same
folder layout each time keeps each document in the same place. If file names or the folders below change between
submissions, use `--key-depth <n>` to identify documents by only their first n folders (for example
`--key-depth 1` for `<student>/<assignment>/<file>.docx`).

| Option | Description | Default |
|---|---|---|
| `--template <file.docx>` | The template handed out at the start; the first submission is checked against it | none |
| `--key-depth <n>` | Identify a document by only this many leading folders of its path | none (the whole path) |
| `-p, --gap-threshold <hours>` | Session gap for each submission's flow | `1` |
| `--bulk-chars <n>` / `--rules <file>` | Bulk-insertion detection (as in `docx-revision-analyzer chart`) | `150` / none |
| `--no-tamper-check` | Don't check for traces of tampering | off |
| `--lang <en\|ja>` | Display language | from the OS |

## 5. `docx-revision-analyzer versions` — the document as it was at earlier points in time

Rebuilds the document as it was at earlier points in time from the dates of its tracked changes, and writes each
version out as `.docx` (and/or plain text). Changes dated up to that time are accepted and later ones undone, so a
version holds no tracked changes.

```bash
# The document at the end of each session, plus just before the first change (the default)
docx-revision-analyzer versions report.docx

# The document at given times
docx-revision-analyzer versions report.docx --at "2026-06-01 10:30" --at 2026-06-02

# Every 10 minutes from the first change, as .docx and as text
docx-revision-analyzer versions report.docx --every 10m -f docx,txt
```

The versions are written to `<name>-versions/` next to the input as `<name>-<YYYYMMDD-HHMMSS>.docx` (local time), and
`<name>.versions.json` lists each version's time, why it was made (`initial`, `at`, `every`, `session`), and how many
changes it includes.

How a version is rebuilt:

- Insertions, deletions and moves dated up to that time are accepted; later ones are undone.
- So are inserted and deleted paragraph marks: where a paragraph mark did not exist yet (or was already deleted),
  the paragraph is joined to the next one. Inserted and deleted table rows are handled the same way.
- Formatting changes made later (`w:rPrChange`, `w:pPrChange`, …) are reverted to the formatting recorded with them.
- Changes without a date (e.g. removed by the "remove personal information" setting) are treated as made before the
  first dated change, as in `docx-revision-analyzer flow`.
- Only what the tracked changes recorded can be rebuilt. Edits made while Track Changes was off, and changes that
  were accepted or rejected, are not in any version.
- `--every` skips intervals with no changes, so consecutive versions always differ.
- The text output has one line per paragraph (one per paragraph in a table cell) and leaves out figures.

| Option | Description | Default |
|---|---|---|
| `--at <datetime>` | Write the version at this time (`YYYY-MM-DD HH:mm` in local time, or ISO 8601; a date alone means the end of that day). Can be given more than once | none |
| `--every <interval>` | Write a version at this interval from the first change (`30s`, `10m`, `2h`, `1d`, or seconds), plus the version just before the first change | none |
| `--sessions` | Write the version at the end of each session, plus the version just before the first change | on when neither `--at` nor `--every` is given |
| `-p, --gap-threshold <hours>` | Session gap for `--sessions` (as in `docx-revision-analyzer flow`) | `1` |
| `-f, --format <list>` | `docx`, `txt`, or `docx,txt` | `docx` |
| `-o, --out-dir <dir>` | Folder to write the versions to | `<name>-versions` next to the input |
| `--lang <en\|ja>` | Display language | from the OS |

## Detecting traces of tampering

`docx-revision-analyzer chart` and `docx-revision-analyzer flow` check each file for traces of tampering with its tracked changes.
When they find any:

- The figure gets a red-bordered warning at the top listing the traces found.
- The output file name ends in `-tampered` (`report.svg` → `report-tampered.svg`, `report-flow.svg` →
  `report-flow-tampered.svg`), and so does the `--json` output. If you set the output path with `-o`, the name is
  left as is.
- The `--json` output lists the traces under `tamperEvidence`.

```bash
# Process a folder of submissions, checking each against the template you handed out
docx-revision-analyzer chart submissions/ --template template.docx
```

| Trace | What it means | `--template` |
|---|---|---|
| `trackingOff` | Track Changes was off when the file was saved | Not needed |
| `lockReleased` | The Track Changes lock was released; with a template, also when the template was locked but the file is not | Not needed |
| `authorDateRemoved` | Some changes have no author or date | Not needed |
| `notFromTemplate` | The file was not made from the template (its first editing session, rsidRoot, differs) | Needed |
| `lockChanged` | The lock's password differs from the template's | Needed |
| `untrackedText` | Text typed in editing sessions (rsid) that aren't in the template is outside the tracked changes: it was typed with tracking off, or its changes were accepted | Needed |

`untrackedText` is not checked without a template because it can't be told apart from a legitimate pattern:
creating a document, typing a little, and turning tracking on within the same editing session. In the settings
file, use `template: template.docx`; a relative path is resolved against the settings file's folder. To skip the
check, pass `--no-tamper-check`.

**A trace is not proof of tampering.** Saving with an app other than Word, an old Word version, or a converter can
produce the same marks. How files saved by Word for the web (often used when a Teams assignment is opened) come
out has not been fully checked yet. For example, `notFromTemplate` and `untrackedText` can't
be checked in a file saved by an app that doesn't write editing-session ids (rsid). Equally, finding no trace does
not prove there was no tampering. Check the file and ask the writer before drawing conclusions.

The desktop app's folder batch uses the same warning and file names for the checks that need no template, and
notes the traces in the summary (summary.csv, index.html). Library: `checkTamperEvidence(bytes, { template })` and
`addTamperWarning(svg, report)`.

## When timestamps are missing (`--preserve-history`)

"Remove personal information from file properties on save" is a per-document setting, stored as
`<w:removePersonalInformation/>` / `<w:removeDateAndTime/>` in `word/settings.xml`. While it is on, Word strips
the author and date of every tracked change each time the document is saved. Word for Windows can turn it off under
File > Options > Trust Center > Trust Center Settings > Privacy Options, but Word for macOS has no such option in
Settings > Security.

Before analyzing, `docx-revision-analyzer chart` and `docx-revision-analyzer flow` check this setting and, if it is on (documents that merely have Track Changes off are not flagged):

- **CLI:** when run from a terminal, asks `[y/N]` whether to perform the `--preserve-history` rewrite
  (Enter alone or Ctrl+D means No); when input isn't interactive (e.g. piped), it only prints a warning.
  Run with `--preserve-history` to skip the question and remove the personal-information setting, turn Track
  Changes (`<w:trackRevisions/>`) on, and save the file in place. The original is kept as `<name>.backup-<YYYYMMDD-HHMMSS>.docx` in the same folder.
- **macOS droplet:** shows an OK/Cancel dialog asking whether to enable saving editor names and edit times; OK reruns
  with `--preserve-history`, Cancel analyzes the file without changing it.
- **Windows `--drop`:** shows the same OK/Cancel message box.

Before rewriting, it checks that the document isn't open elsewhere (Word's `~$…` owner file; on Windows, whether the
file can be opened for writing; on macOS/Linux, `lsof`) and fails without touching the file if it is.
`--check-history-settings` only reports the settings (used internally by the droplet).

Edits made after the rewrite are timestamped; timestamps already removed cannot be recovered.

## Settings file

The unified CLI keeps the existing settings filenames per subcommand: `chart` → `docx-revision-chart.yml`, `flow` → `docx-revision-flow.yml`, `score` → `docx-ai-suspicion-score.yml`, `snapshot` → `docx-revision-snapshot.yml`, and `versions` → `docx-revision-versions.yml`. Only the selected subcommand's settings are loaded. The analysis JSON's `tool` identifiers also remain unchanged.

To change the defaults, put a YAML file named after the tool (`docx-revision-chart.yml`,
`docx-revision-flow.yml`, or `docx-ai-suspicion-score.yml`; `.yaml` also works) in the same folder as the executable.
For the macOS drag-and-drop apps, put it next to the `.app`; for an npm installation, next to the installed command.

```yaml
# docx-revision-flow.yml
gap-threshold: 2
bulk-chars: 200
page-width: 120
slope-width: 60
title: "Research proposal: edit flow"
output: out/flow.svg
lang: en
```

- Keys are the tool's long option names without `--` (for example `output`, `gap-threshold`, `bulk-chars`,
  `page-width`, `slope-width`, `title`, `bucket`, `from`, `to`, `lang`; for `docx-revision-analyzer score`, `min-chars`,
  `burst-low`, `pretty`, ...). Flags such as `pretty` take `true` / `false`.
- Options given on the command line take precedence over the settings file, which takes precedence over the
  built-in defaults.
- A relative `output` or `rules` path is resolved against the folder containing the settings file. `output` is ignored when
  several files are processed at once.
- Unknown keys and invalid values are reported as warnings and ignored; a file that isn't valid YAML is an error.
  The tool prints which settings file it used.

## Language

Messages, help, and the figures are shown in English or Japanese. The language is chosen in this order:

1. `--lang en` / `--lang ja`
2. `lang` in the [settings file](#settings-file)
3. The `DOCX_REVISION_LANG` environment variable
4. The `LC_ALL` / `LC_MESSAGES` / `LANG` environment variables
5. The OS language setting (on macOS, System Settings > General > Language & Region)

Anything other than Japanese falls back to English. The macOS drag-and-drop apps follow the macOS language setting.

## Desktop app (preview)

[`desktop/`](../desktop/) contains a desktop app (Electron) for people who don't use the command line: open or drop a
.docx to see the chart, the flow and the highlighted insertions. Analysis runs locally and the analysis window blocks
external network access. The app can also open a .docx from a OneDrive / SharePoint link (after signing in to Microsoft); the document is
only downloaded for analysis. Download the macOS or Windows installer from the [installation guide](installation.md#desktop-app).

**Moving around the figures.** Drag the chart or the flow to move it; Ctrl / ⌘ + wheel (or a trackpad pinch) zooms
around the pointer, while the wheel alone scrolls as usual. The buttons at the top right show the zoom and switch to
"Fit" (the whole figure) or "100%". Each figure keeps its zoom when it is redrawn (for example after changing a
setting). The minimap (bottom left in the chart, bottom right in the flow) shows the whole figure and the visible area: click or drag in it to move the
view, double-click to show everything, drag its inner edge to resize it, or hover over it and press an arrow key to
move it to another corner (its size and corner are remembered). In the flow, clicking a page highlights it with a
thick border and shows it enlarged on the right (clicking an annotated part also shows its popup). ↑ ↓ move to the
previous / next page in the same column, ← → to the same page in the previous / next column; click outside the pages
or press Esc to close. Drag the splitter between the two panes to change their widths. The highlight and the minimap
are not part of exported SVGs / PNGs.

**Folders (batch).** Drop a folder on the app (or its icon) to create a chart (`<name>.svg`) and a flow
(`<name>-flow.svg`) next to every `.docx` in it, including subfolders. Paste a SharePoint / OneDrive *folder* link in
"Open from URL…" — for example the folder where Microsoft Teams collects assignment submissions — and choose (or
create) an output folder: the source folder's hierarchy is recreated there with the SVGs inside (or, if you choose,
everything is put in one folder with the path in the file names). Both also write `summary.csv` (for Excel) and
`index.html` (links to every figure). By default, saving an SVG opens the figure in the browser, and batch processing
opens the index. Use the toolbar's **Open the SVG in the browser after saving** checkbox to change this. The CLIs
(and the macOS droplets) also accept folders: `docx-revision-analyzer flow
submissions/`.

**Lock template**: saves a copy of the opened document with Track Changes locked, through a save dialog (see
[Locking with these tools](operations-guide.md#2-lock-tracking-optional)).

**Watch for saves**: watches the opened document. For a local document (including one in a OneDrive sync folder) the
app watches the file; for a OneDrive / SharePoint document opened from a URL it asks Microsoft Graph every minute or two
(four times less often while the app is in the background) whether its content version (`cTag`) has changed, without
ever opening a sign-in page for that. Each time Word saves it, the figures are redrawn and the records folder keeps:

- every saved version (`snapshots.json` and `<name>-sNN.docx`, the same format as a `docx-revision-analyzer snapshot` archive),
  so the history survives a later "Accept All"
- the history of all comments in the document, including other people's: first seen, edited, resolved, deleted,
  reappeared (`comments.jsonl`, one JSON object per line, append-only; a comment deleted from the document stays in
  the record). The range of each comment is recorded by paragraph (`w14:paraId`), the quoted text with its context,
  and the tracked changes it overlaps
- the periods the document was watched and whether it changed while it was not (`watch.json`). When the app starts it
  resumes watching and archives the changes made in the meantime as one version

Nothing is written to the document while it is being watched. When the app detects that Word has closed the document
(the `~$…` owner file Word creates next to it is gone and, on Windows, Word no longer holds the file), it adds — for a
local document — a "preserved" reply (by `Docx Revision Analyzer`) to each newly recorded comment. Only the comment parts and the reply's
range markers in the body (next to the parent comment's markers) are written; the text, tracked changes and existing
comments are left alone, and the file is checked to be unchanged since it was last read. Resolving or deleting
comments is up to you; the record keeps them. The Comments tab lists the record, and the last column of the flow marks
paragraphs with comments (hover to read them; exported SVGs do not include comments). For a OneDrive / SharePoint
document, clicking a mark opens the document in Word for the web at that place (the heading or bookmark containing the
paragraph, or the start).

**Open a thread in a saved version**: In the Comments tab, choose **Show saved version** next to a recorded thread.
The app shows the passage and replies from the latest archived version where it can confirm that the thread was
present. The recorded events show when resolution, disappearance or reappearance was observed in a saved version.
If the saved copy or the exact location is unavailable, the app shows the recorded excerpt when one is available.
You can read an existing record for the open document without restarting watching. A thread that never appeared in
an observed save, such as one added and deleted between saves, cannot be recovered from the record.

To make a comment easier to find later, add any hashtag, such as `#source-check`, and paste a source URL into the
comment or a reply. The Comments tab can filter by recorded tags. Links pasted directly or inserted with a display
name in Word appear in the saved thread and open in your browser when you select them. The comment text can explain
which table, section or claim you checked and why you kept or changed the wording.

By default the records are kept in the app's data folder under `watch/`, one folder per document (changeable in
Settings). They are not put next to the document, so they are not shared with co-authors through OneDrive or Teams.
Watching is meant for keeping an eye on your own document, not for constantly monitoring other people's. No replies
are written to documents opened from a URL (they are opened with read-only access).

See [Export a saved-version comparison as HTML](#export-a-saved-version-comparison-as-html) for steps by version.
The **Versions in scope** table, the `--versions` option, per-version charts and flows, search and date filters, and the
[branch timeline](#saved-version-branch-timeline) are available in the v0.4.1 and later prereleases.

**Compare saved versions**: Open **Saved versions**.
Select **Choose DOCX files** or **Choose folders** to open the **Versions in scope** table. Folders are scanned recursively
for DOCX files. You can also drop multiple paths on the window or drop a file or folder on the **Saved versions** tab.

To supply paths at launch, pass `--versions` followed by DOCX files or folders to the desktop executable.

```sh
"/Applications/Docx Revision Analyzer.app/Contents/MacOS/Docx Revision Analyzer" --versions ./draft-1.docx ./drafts/
```

The launch option and dropping multiple files make the table available for the current session. To use the open document's
locally archived saves, select **Use the open document’s saved record**, then **Compare**.

Choose a pair of versions and switch between paragraphs and sentences. Select a relationship to see the source and
target passages, what changed and the evidence for the match. The related occurrences let you follow the passage
through earlier and later versions. The preview also shows clear examples of splits, merges, and possible copies
or reappearances. Repeated passages or competing matches can remain uncertain.

**Word comments in the comparison**: Choose a passage to see its recorded threads under **Word comments on related
passages**. A comment can appear on a row even if only the comment changed. Each thread shows the version in which
it was recorded. A thread absent from the latest readable version remains available with the replies, hashtags and
reference links from the earlier version. Choose **Open thread**, then **Go to the original passage** to highlight
the original text in that saved version.

Use **Word comments by version** to browse all threads in a particular save, including threads whose location or
cross-version correspondence cannot be established. If an archived DOCX is missing, the app can show a comment and
its recorded excerpt when the log identifies that version.

The preview compares visible body paragraphs and headings, including documents without Track Changes. File modification
and archive times describe the available versions. They cannot identify the time of an individual edit or reveal writing
that appeared and disappeared between saves. Gaps and unreadable saves are marked. The comparison reads each available
version locally.

**Search saved history (v0.5.0 or later)**: Open “Search saved history” from Saved versions or Review changes and comments. Search the selected versions or path for recorded insertions, deletions, moves, comments, replies, and quotations. If an earlier version still contains a tracked edit, it appears even when accepting it left the visible text unchanged. Use “Show source” to inspect the original range or thread. Expand a thread result to open the matching comments or replies from each observed version. Returning to the same comparison and scope preserves your filters and selected result. A resolved thread records a Word status. “No longer observed” means the entry was not found in the next readable version and gives no cause for its absence.

From a search result, you can look for the corresponding place in a later version. For files selected manually, put them in order and choose Compare, or select a branch path in the review window. The app shows the original range separately from any proposed location and withholds a match across gaps or unreadable versions. Change extraction and location matching cover body paragraphs and headings. Expand the version list in the search view to see whether the index could read each version and which areas, such as tables or formatting changes, are outside its scope. The app displays Word timestamps separately from version timestamps. Results are limited to the versions and observations you could read.

**Import OneDrive / SharePoint versions (v0.5.0 or later)**: Open a document from its URL. In Saved versions, choose “Import cloud versions” and select the versions to retrieve. Imported files are stored in the app data folder and reused in later comparisons and searches. Available history depends on the service's settings and retention period. Failed versions show a reason, and retrieved versions can still be compared. The version date comes from the cloud service, and the retrieval date is when the app first saved that version locally. The app preserves the order of the service's list. Skipped or unavailable versions leave gaps. The copy you opened is shown separately, with a gap because its position in that list is unverified. Saved-version comparison, indexing, search, location matching, and cloud import are on by default. To turn off a history feature, clear its setting and restart the app.

**Review changes and comments**: After comparing, open **Review changes and comments**. In **Versions in scope**, choose
versions using the filenames, dates, sizes, and visible text and heading counts. All loaded versions are selected initially.
Select a row or its checkbox to toggle it,
or use the header checkbox to select or clear all versions. Initially, the change list shows changes between consecutive
selected versions in chronological order. Use the [branch timeline](#saved-version-branch-timeline) to narrow the list to
a branch or interval. Select a column header to sort the table or drag a column boundary to resize it.
For a version with tracked changes, a count like `1,000(+200)` gives the current count and
the change since the text reconstructed by rejecting all remaining tracked changes. Sorting uses the current count. The three
comparison sections collapse independently.

In **Change list**, select the filter button to open **Search change text and comments**. You can search added and removed
text, text on both sides of a rewrite, and the full text of related Word comments and replies. A saved HTML report searches
the included change passages and comments. Use the calendar button to filter by the dates of the saved versions in which
the changes were observed. Search, dates, change type, and tags can be combined. The heading shows how many changes match and how many are in scope. The rows scroll inside the panel. Export checkboxes retain their state when you change filters.

Select a change to see its passages and related Word comments. The row title and detail heading show the added and deleted character counts for the full change. Select it again to clear the selection. The speech bubble next
to **Text range** opens and closes the comments panel. Choose **My Word author name** there to distinguish your posts from
other authors' posts and highlight the latest post when it is yours. **Go to the original passage** shows the location in the
app. **Open original file** uses the system's associated application and opens a read-only copy for an archived version.

**Chart and flow for a version.** In **Versions in scope**, select a thumbnail in the **chart** column to open that
file's chart, or select the filename to open its flow. Click a row to add or remove that version from the comparison.
**Revisions** counts tracked changes in the document body, including undated changes. The figures show Word's tracked
changes in that DOCX. Select **Back to comparison** or the × at the top right to return with your selections and draft intact.

When adjacent panels are expanded, drag the divider between them to adjust their relative heights. With the divider
focused, use the Up and Down arrow keys to resize. Double-click the divider to restore the original heights.

**Add a Word comment from the comparison**: Comment writing is available by default. To hide the writing controls,
turn it off in Settings and restart the app. Compare local DOCX files and choose a change with one corresponding
passage in the later version. Under **Add a Word comment**, check the file and paragraph, enter the author name and comment,
and select **Add to Word**. Archived and URL-based versions are for viewing. Close the target in Word before writing, or reload
the versions if the file changed after comparison. A failed save keeps the draft in the comparison window. Verification of comment
writing in Word for Windows is pending.

After a successful save, the comments panel refreshes. A `.backup-timestamp.docx` file in the same folder holds the pre-write
copy. To restore it, close Word, keep the current file under a different name, and save a copy of the backup under the original name.

**Export HTML**: Check **Export** on each change you want to include, open **HTML preview**, then choose **Save HTML…**.
The saved HTML includes the versions involved in the checked changes, the change excerpts, and the related Word comments,
replies, tags, reference links, and deleted threads. The heading comes from the filenames' common part. The single file opens
offline in a browser.

Use **Text range** in **Change details** to adjust the visible context from about 20 characters to a full page.
The initial range is about 200 characters. The same menu sets the maximum text range to export. Move the preview slider to its
highest position to inspect the longest exported excerpt. **Full page** includes body text and headings. Page boundaries derived
from incomplete Word pagination information are marked as estimated. When boundaries are unavailable, the report shows an excerpt.

**Saved pages**: the buttons at the top of the flow's right pane switch between "Schematic" (the page as this app draws
it) and "Saved pages": the real pages, as a PDF, of the version saved at that column's point in time — the last
version saved after the column's last change and before the next one. ↑ ↓ move through the pages of that version, ← →
to the previous / next column. While a document is watched, every saved version can have its pages; for a document that
isn't watched, only the last column has them (the document as it is now). The pages of the latest version are made when
Word closes the document or after the idle gap; those of any other version when you open them in the right pane.

- The latest version of a document on OneDrive / SharePoint is converted by OneDrive (Microsoft Graph, `?format=pdf`,
  the layout of Word for the web), where the document already is. Other versions, and documents on this computer, are
  converted on this computer by [LibreOffice](https://www.libreoffice.org/), which is not included with the app; install
  it yourself (Settings → Saved pages shows whether it was found and lets you choose where it is). LibreOffice runs one
  document at a time, at low priority, in a profile of its own, and is stopped after 60 seconds. On macOS the app tells
  it where the system fonts are and to use Hiragino for MS Mincho / Yu Mincho and MS Gothic / Yu Gothic / Meiryo.
  Revision marks are turned off for the conversion, so the pages show the text after the changes, as in Word's "Simple
  Markup" view. Line and page breaks from LibreOffice can differ a little from Word's.
- To keep the files small, images are reduced to 150 dpi (Settings: 96 dpi, or as in the document). For documents
  without vertical text, the embedded fonts are removed and the pages are shown with this computer's fonts: the line and
  page breaks stay as saved and only the shapes of the characters change (a font this computer doesn't have is replaced
  by a mincho or gothic font). Documents with vertical text keep their fonts, because the vertical forms of punctuation
  and small kana can't be recovered from the system fonts. Settings → Saved pages can keep the fonts of every document.
  Settings apply to pages made from then on.
- The PDFs of a watched document are kept in its records folder (`pages.json` and `<name>-sNN.pdf`, next to the
  versions). For documents that aren't watched, the last 10 are kept in the app's data folder (`pages/cache/`). The
  pages are drawn with pdf.js in a hidden window that cannot reach the network.

### Saved-version branch timeline

In v0.4.1 and later, **Review changes and comments** shows **Version branches** by default. Turn off
**Compare along inferred branches (preview)** in Settings to hide the timeline and use chronological comparison. The app
remembers an explicit off setting after restart.

The chart places the checked versions in observation order from left to right. It prefers archive time for archived copies
and modification time for local files, and groups undated versions under **Time unknown**. Solid lines show inferred
relations. Dashed lines show some of the candidates on hold. Select a version's dot to see the timestamp source, the reason
for holding a decision, or the matching paragraphs under **Evidence**.

1. Select a dot at the end of a solid line or use **Path to compare** to highlight the branch and its ancestors. Choose
   **All versions in scope (by date)** to review the selected files in chronological order.
2. Use a button on the highlighted line or **Interval** to show changes between two adjacent versions. Comment
   inheritance and deletion status use the entire branch path.
3. Check **Export** for the changes to include, then open **HTML preview** to check the contents before saving.

Use Tab to reach a button or selector and Enter or Space to activate a button. If a change to the versions in scope makes
the selected path unavailable, choose a path again before opening the preview.

### Export a saved-version comparison as HTML

#### Export in the v0.4.1 and later prereleases

The screenshots use a development build.

1. In **Saved versions**, select **Choose DOCX files** or **Choose folders**.

   ![Development build Saved versions tab with file and folder buttons](images/html-export/en-comparison.png)

2. Confirm the files under **Versions in scope**. To export changes from a particular branch or interval, select it using the
   [branch timeline](#saved-version-branch-timeline). In **Change list**, review the passages and check **Export** on the rows to
   include. Use the filter button to open search. The heading shows the matched and total counts.

   ![Development build review with chart thumbnails, one matching change out of three, and colored edit counts](images/html-export/en-review.png)

3. Open **HTML preview** to check the exported versions and changes, then select **Save HTML…**.

   ![Development build HTML preview showing two changes across three versions and the Save HTML button](images/html-export/en-preview.png)

#### Enable and run the comparison in v0.3.0 and v0.4.0

1. Open **Saved versions** at the top of the desktop app.
2. In **Saved versions**, select **Choose DOCX files** and pick at least two saved versions of the same document. Use the arrows to order them from earliest to latest, then select **Compare**. For versions archived while watching a document, open that document and choose **Use the open document’s saved record** before comparing.

#### Export in the v0.4.0 prerelease

1. Select **Review changes and comments** above the comparison results.

2. In **Versions to compare**, confirm the two selected versions or click filenames to change the selection. In **Version changes**, click a row's title to inspect the before and after text. Check **Export** at the right of each row you want to save.
3. To set how much text goes into the file, open **Text range** in **Before and after the change** and set **Maximum text range to export**.

4. Select **HTML preview** at the top. Review the included versions, changes, and comments. Open **Text range** and move the slider all the way to the right to inspect the full exported excerpt. Select **Review and comments** to revise your selection.
5. Select **Save HTML…** and choose the file name and location.

The standalone HTML includes the two selected versions, excerpts for checked changes, and related Word comments, replies, tags,
reference links, and deleted threads. Its heading comes from the filenames' common part. The file opens offline in a browser.

**Text range** starts at about 200 characters. **Full page** includes the page's body text and headings. If Word's pagination
information is incomplete, the app marks estimated pages. If it cannot find the page boundaries, it shows an excerpt.

#### Export in v0.3.0

1. Select **Export HTML** above the comparison results.
2. Choose the content to save under **Drafts to share** and **Changes to share**. Use **Include in the report** to set the text range or include Word comments.
3. Select **Preview what readers receive**, then **Save HTML…** and choose a location. The app saves the selected content as a single local HTML file.
