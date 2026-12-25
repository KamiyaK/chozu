<div align="center">

<img src="https://raw.githubusercontent.com/KamiyaK/chozu/main/docs/images/chozu.jpg" alt="Chozu, the ritual of rinsing one's hands before worship" width="720">

# chozu

**Turn Excel forms made for people to read into structured data machines can read.**

*Deterministic data extraction for form-shaped Excel sheets.*

**Comes with a desktop GUI.** Run `pip install chozu`, then `chozu ui` to open it.<br>
A command line (CLI) and a Python API are included too.

[![Python](https://img.shields.io/badge/python-3.11%2B-blue)](https://www.python.org/)
[![License](https://img.shields.io/badge/license-MIT-green)](https://github.com/KamiyaK/chozu/blob/main/LICENSE)
[![test](https://github.com/KamiyaK/chozu/actions/workflows/test.yml/badge.svg?branch=main)](https://github.com/KamiyaK/chozu/actions/workflows/test.yml)
[![Status](https://img.shields.io/badge/status-alpha-orange)](https://github.com/KamiyaK/chozu/blob/main/CHANGELOG.md)

[Try it first (5 minutes)](#try-it-first-5-minutes) ·
[Using the command line](#using-the-command-line) ·
[What it can do](#what-it-can-do) ·
[User guide (Japanese)](https://github.com/KamiyaK/chozu/blob/main/docs/USER_GUIDE.md) ·
[FAQ](#faq) ·
[日本語](https://github.com/KamiyaK/chozu/blob/main/README.md)

</div>

---

<div align="center">
<img src="https://raw.githubusercontent.com/KamiyaK/chozu/main/docs/images/ui-main-en.png" alt="The chozu desktop GUI: choose a config and files, then press Run" width="640"><br>
<sub>① Config TOML, ② files, ③ Preview HTML, then ④ Run</sub>
</div>

> **Language note:** chozu's GUI, logs, errors, and `--help` are available in
> English (`--lang en`, or automatically on a non-Japanese OS). The bundled
> sample workbook, the user guide, and the changelog are still in Japanese.
> CSV headers and the preview page also stay in Japanese unless you ask for
> English explicitly with `--lang en` or `CHOZU_LANG=en`, so that output files
> do not change depending on the machine that produced them.

## Where to start

| What you want | Entry | Go to |
|---|---|---|
| Try it and see what it does | GUI | [Try it first](#try-it-first-5-minutes) |
| Make a config for your own forms | Ask an AI | [Let an AI draft your config](#let-an-ai-draft-your-config) |
| Check that the results are right | GUI preview | [Finding and fixing what gets missed](#finding-and-fixing-what-gets-missed) |
| Run it monthly or in bulk | Command line (CLI) | [Using the command line](#using-the-command-line) |

The suggested path is **try the GUI → let an AI draft the config → check it in the
GUI preview → schedule it on the command line**. If you are at home on the command
line, start anywhere.
<sub>For engineers driving chozu from an AI or their own tools, there is also a
reference written for machines: [AGENT_REFERENCE.md](https://github.com/KamiyaK/chozu/blob/main/docs/AGENT_REFERENCE.md).</sub>

## Try it first (5 minutes)

Running it once in the GUI is faster than reading about it. We will extract
values from a fictional manufacturing specification sheet, complete with
inconsistent notation, mixed full-width and half-width characters, stray
spaces, junk cells, and merged cells.

**1. Install chozu and get the sample** (Python 3.11 or later)

```bash
pip install chozu
git clone https://github.com/KamiyaK/chozu.git    # for the sample files
```

If you do not have Git, downloading and unzipping the repository from
GitHub's "Code → Download ZIP" works just as well.

**2. Start the GUI**

```bash
chozu ui
```

**3. In the window**

| | Action | Choose |
|---|---|---|
| ① | **Browse...** next to "Config TOML:" | `chozu/examples/realistic_sample.toml` |
| ② | **Add files...** | `chozu/examples/realistic_sample.xlsx` |
| ③ | "Preview HTML:" | **NG sheets only** |
| ④ | **Run** | — |

After a few seconds the status becomes "Done", and the output folder
(by default `out` in the folder where you started `chozu ui`) contains:

- `output_SPEC.csv` — the extracted values (one sheet = one row)
- `output_SPEC_ng.csv` — everything that could not be picked up
- `preview/` — color-coded HTML showing which cell each value came from
  (open it in a browser)

**4. Look at the results**

- The **Dashboard** button — NG breakdowns by item and by sheet, and coverage
- The HTML in `preview/` — light blue is a value that was picked up, red
  stripes mark a required item left blank. In this sample, the width and the additional-test
  item on sheet `仕様_B202` are striped

<div align="center">
<img src="https://raw.githubusercontent.com/KamiyaK/chozu/main/docs/images/ui-dashboard-en.png" alt="GUI: NG/UNUSED dashboard" width="560"><br>
<sub>Dashboard — see what was missed and which rules are weak</sub>
</div>

To try chozu on your own forms, the **Draft from a form...** button (under
**More options**) drafts a starting config TOML for you (on the command line: `chozu init your-form.xlsx -o your-form.toml`).
The draft contains guesses, so check it with the "Check in preview" button that follows.
See the comments in
`examples/realistic_sample.toml` and the
[user guide (Japanese)](https://github.com/KamiyaK/chozu/blob/main/docs/USER_GUIDE.md)
for how to write one.

> If `chozu ui` fails with `No module named 'tkinter'`, your Python has no
> tkinter. On Windows, use the python.org installer with "tcl/tk and IDLE"
> checked; on Ubuntu and similar, `sudo apt install python3-tk` installs it.

**Next:** for your own forms → [Let an AI draft your config](#let-an-ai-draft-your-config)
(if you cannot use an AI, start from **Draft from a form...** above)

## What chozu is

`chozu` (手水, *chōzu*) extracts data from Excel sheets shaped like **forms,
not tables**: manufacturing specifications, inspection reports, drawing title
blocks — sheets where values are scattered around labels and
`pandas.read_excel()` cannot read them.

Extraction works by **landmarks**. A value is specified by a regular
expression matching a label plus a relative offset from it, as in "the cell
two columns to the right of the label `幅` (width)". Patterns are matched
from the start of the cell text, so `ばね幅` (spring width) in the diagram
below does not match `幅`. The reverse does happen: `幅` also matches a cell
that continues, such as `幅公差` (width tolerance), so anchor it as `幅$`
(`chozu check` warns about this). Because no cell addresses are hard-coded, one
config can cover form variants that drift slightly across years and product
lines.

```
┌─────────────┬──────┬──────┐
│ 2.台座      │      │      │      ┌─ find the label "幅" (the landmark)
├─────────────┼──────┼──────┤      │
│ ばね幅       │      │  6   │      │   ┌─ the cell [0, +2] from it is the value
├─────────────┼──────┼──────┤      │    │
│ 幅          │      │ 8.5  │ ◀────┘  ◀─┘   → width = "8.5"
├─────────────┼──────┼──────┤
│ 全長        │      │ 35mm │
└─────────────┴──────┴──────┘
```

## Why chozu

| | chozu | pandas / polars | AI-OCR / LLM | RPA |
|---|:---:|:---:|:---:|:---:|
| Reads forms (non-tabular sheets) | ✅ | △ if you code the cell positions | ✅ | ✅ |
| Deterministic (same result every time) | ✅ | ✅ | △ not guaranteed | ✅ |
| Tolerates layout drift | ✅ | ❌ | ✅ | ❌ |
| Reports everything it missed | ✅ built in | △ build it yourself | ❌ | △ build it yourself |
| Runs locally (no data sent anywhere) | ✅ | ✅ | △ usually sent out | ✅ |
| Config as version-controlled text | ✅ | ✅ as code | — | △ depends on the product |

Any of these can get close with enough work. What chozu has from the start is the
combination: the same result every time even when the layout drifts, and a full
report of everything it missed.

"Probably right" is not good enough when transcribing dimensions and
specification values. chozu returns **exactly the same output for the same
input**, and reports every item it could not pick up.

## Using the command line

Everything the GUI does is also available as commands, for bulk processing
and scheduled runs. Run these from the top of the repository you fetched in
[Try it first](#try-it-first-5-minutes).

```bash
# 1. Extract — produces CSV files
chozu extract examples/realistic_sample.xlsx SPEC --toml examples/realistic_sample.toml

# 2. Check the result visually — open the color-coded HTML in a browser
chozu preview examples/realistic_sample.xlsx SPEC --toml examples/realistic_sample.toml --sheet 仕様_B202 -o preview.html
```

`out/output_SPEC.csv` holds the extraction result and
`out/output_SPEC_ng.csv` reports what could not be picked up. The blank
width and additional-test items on sheet `仕様_B202` are reported as NG2.
For how to write a config, see the comments in
`examples/realistic_sample.toml`; for the smallest possible example, see
`examples/sample.toml` (details in
[examples/README.md](https://github.com/KamiyaK/chozu/blob/main/examples/README.md),
in Japanese).

From Python:

```python
import chozu

result = chozu.extract_workbook(
    "examples/realistic_sample.xlsx", "SPEC",
    toml_path="examples/realistic_sample.toml",
)
for row in result.rows:      # one sheet = one row (a list of values)
    ...
print(len(result.ngs))       # missed items plus UNUSED cells
```

## What it can do

<table>
  <tr>
    <td><img src="https://raw.githubusercontent.com/KamiyaK/chozu/main/docs/images/source-excel.png" alt="Input: a form full of inconsistent notation, spaces, and junk"></td>
    <td><img src="https://raw.githubusercontent.com/KamiyaK/chozu/main/docs/images/preview-en.png" alt="Preview: HTML with picked-up cells color-coded"></td>
  </tr>
  <tr>
    <td align="center"><sub>Input — a form with inconsistent notation, spaces, and junk</sub></td>
    <td align="center"><sub>Preview — where each value came from, and what is missing</sub></td>
  </tr>
</table>

- **Extraction** — one workbook, a whole folder at once, or several
  workbooks merged into one output
  `chozu extract "./in/*.xlsx" SPEC --merge`
- **Preview** — a single self-contained HTML file (no server needed) showing
  which cell each value came from. Values are light blue, required NG (NG2) has
  red stripes, optional NG (NG12) pale red stripes, and section headings carry OK/NG
  count badges. NG causes are shown, and `--suggest` adds near-miss
  candidates. With several sheets you can output only the sheets with
  required NG, only those with UNUSED cells, both, only those with value
  notices, or all sheets. Cells with a value notice (for example a date
  conversion) get a purple triangle in the top-right corner
- **Config drafting** — drafts a config TOML from a form, including a
  "teacher sheet" mode where you mark up one representative sheet
  `chozu init new-form.xlsx --annotated teacher.xlsx -o new-form.toml`
- **Config checking and formatting** — catches syntax errors, bad regular
  expressions, and misspelled names before you run
  `chozu check config.toml` / `chozu fmt config.toml`
- **GUI** — bulk runs, progress display, and option switches, plus
  pre-run config validation, an NG/UNUSED dashboard (charts, coverage,
  filtering, per-section views), and diffs against past results, all without
  a browser or other software
  `chozu ui` (or `chozu-ui` on Windows to start without a console window)

All commands and the config file format are documented in the
**[user guide](https://github.com/KamiyaK/chozu/blob/main/docs/USER_GUIDE.md)**
(currently in Japanese).

To drive chozu from an LLM or an agent, see
**[AGENT_REFERENCE.md](https://github.com/KamiyaK/chozu/blob/main/docs/AGENT_REFERENCE.md)**
(the config key reference, JSON output, and diagnostic procedures, written
for machines). The same document ships inside the package, and
`chozu agent-guide` prints the version matching your installed release.
The headless commands (JSON results, `dump` / `try` / `diff`) are covered in
section 3.6 of the user guide.

**To normalize spellings and units in the extracted values**, there is a separate
tool, [tenugui](https://github.com/KamiyaK/tenugui) (documentation in Japanese).
It reads chozu's CSV as is and turns, for example, `sus304` into `SUS304` and
`40mm` into `40` (`pip install tenugui`).

### Let an AI draft your config

Writing a config TOML from scratch is the hardest part. If you use an AI
assistant, hand it a few sample sheets together with the
[AI request template](https://github.com/KamiyaK/chozu/blob/main/docs/ai_request_template.en.md):
it asks the AI to read `chozu agent-guide` first, draft the config, run it
against the samples, and bring back a short list of questions for the
judgments the samples cannot settle. Extraction itself stays deterministic;
the AI only helps with setup.

**Next:** check the config in the GUI preview (the steps in [Try it first](#try-it-first-5-minutes),
with your own config and files) → to run it monthly, [Using the command line](#using-the-command-line)

## Finding and fixing what gets missed

chozu reports not only what it picked up but **everything it did not**, and
comes with the tools to grow a config until nothing is missed silently.

- **NG report** — every undetected item (`NG1`/`NG2`/`NG11`/`NG12`) and
  every leftover cell no rule picked up (`UNUSED`), one per line

  | Kind | Meaning | What to do |
  |---|---|---|
  | `NG1` | A **required** item's label was not found | Check the label pattern and notation variants |
  | `NG2` | A **required** item's label was found but its value cell is empty | A blank entry, or the offset is off |
  | `NG11` | An **optional** item's label was not found | Optional to address |
  | `NG12` | An **optional** item's label was found but its value cell is empty | Optional to address |
  | `UNUSED` | A leftover cell no rule picked up | A candidate miss |

- **Value notices** — things that must not pass silently when a value is
  read, reported separately from NG: a date converted from a plain number,
  a number format that could not be reproduced, and so on. They appear in
  the log, the JSON result, traces, and the preview (purple triangles)
- **Coverage** — health at a glance: the clean-sheet rate (sheets with no
  NG1/NG2) and the required-item fill rate
- **Dashboard** — NG counts per item, the sheets with the most NG, and the
  most common UNUSED values as charts, so weak rules stand out. It also
  lists rules that never matched, rules silently taking the first of several
  candidates, and rules that always return the same value, and groups misses
  by cell **position** to show "this spot is always missing"
- **Diff** — compare `_ng.csv` before and after a config change to confirm
  improvements and catch regressions
- **Noise reduction** — items that are legitimately blank use `allow_empty`;
  fields you do not need use `output = false` (no column is created; the cell
  is only marked as used), and neither shows up in NG or UNUSED
- **Config provenance** — the path, modification time, and content hash of
  the config TOML used for a run are stamped into the log, the NG report,
  and the preview, so "my config edit did not take effect" accidents are
  visible (`--timestamp` also dates the output filenames for history)
- **Condition (`when`) visibility** — the preview shows whether each
  condition held and whether its trigger could be read; the dashboard shows
  the hold rate across the whole run

## Requirements

- Python 3.11 or later (uses the standard library's `tomllib`)
- The only runtime dependency is `python-calamine` (a Rust-based reader)
- File formats: `.xlsx`, `.xlsm`, `.xls`, `.ods`. Reproducing display
  formats (`mode = "format"`) works for `.xlsx` / `.xlsm` only
  ([details](https://github.com/KamiyaK/chozu/blob/main/docs/USER_GUIDE.md#対応状況と既知の制限),
  in Japanese)
- For formatting (`chozu fmt`), install `pip install "chozu[fmt]"`
- Display languages are Japanese and English. The GUI, logs, errors, and
  help switch with `--lang ja/en` or the `CHOZU_LANG` environment variable,
  and otherwise follow the OS language (CSV headers stay in Japanese unless
  you ask explicitly). See the FAQ below for adding a translation

## FAQ

**Q. Can't pandas read this?**
If it is a table, yes. chozu is for forms that are not tables: one
specification per sheet, with values scattered around labels.

**Q. Does it use AI?**
Not in chozu's own operation. Extraction is entirely rule-based and
deterministic. Only config drafting (`chozu init`) and the `--suggest`
candidate display use estimation from character sequences and similarity
(not AI), and those results are meant to be checked by a person in the
preview before they enter a config; they never affect extraction itself.
chozu is, however, developed with AI assistance.

**Q. Is my data sent anywhere?**
No. Everything is processed on your own machine, with no external
transmission. Output CSVs and previews do contain the real cell values, so do
not pass them on as they are. `chozu report` prints a summary without cell
values, sheet names or file names. See the
[user guide](https://github.com/KamiyaK/chozu/blob/main/docs/USER_GUIDE.md#8-機密の守り方)
(in Japanese).

**Q. Are there regular expressions TOML cannot express? How do I write `\s`
or `(`?**
No. Patterns are passed to Python's `re` unchanged. The only thing to watch
is how `\` is written: use **single quotes (literal strings)** for patterns,
so `mark = '品\s*番'` keeps the `\` as-is. In double quotes, `\s` is treated
as a TOML escape and errors. Parentheses `()` can be written as-is; only a
literal `(` needs the regex escape `\(` (for example `'\(株\)'`). See the
[user guide](https://github.com/KamiyaK/chozu/blob/main/docs/USER_GUIDE.md#正規表現とtomlの引用符)
(in Japanese) for details.

**Q. Can the display language be something other than Japanese or English?**
Yes. Put a `<language-code>.toml` translated from `ja.toml` into
`chozu/i18n/locales/` in your installation, and it is picked up automatically
at startup (no Python code needed). Untranslated keys fall back to Japanese,
so a partial translation is usable. See the
[user guide](https://github.com/KamiyaK/chozu/blob/main/docs/USER_GUIDE.md#多言語対応)
(in Japanese) for details.

**Q. What does "chozu" mean?**
Chōzu (手水) is the ritual of rinsing one's hands before worship. The name
carries the idea of cleansing data before it enters a database.

## Changelog

chozu is currently alpha (0.x). During 0.x, the config TOML format and CLI
options may change. Changes are recorded in
[CHANGELOG.md](https://github.com/KamiyaK/chozu/blob/main/CHANGELOG.md)
(in Japanese). For production use, pin the version you install
(for example `pip install "chozu==0.26.0"`).

## Reporting bugs and requests

Please use GitHub Issues. Pasting the content of report.md made by
`chozu report your.xlsx --toml your.toml -o report.md` helps a lot; it contains no cell values,
sheet or file names, config content or field names. No response time is promised.
See [SUPPORT.md](https://github.com/KamiyaK/chozu/blob/main/SUPPORT.md) and the
[code of conduct](https://github.com/KamiyaK/chozu/blob/main/CODE_OF_CONDUCT.md).

## License

MIT License. See [LICENSE](https://github.com/KamiyaK/chozu/blob/main/LICENSE)
for details.
