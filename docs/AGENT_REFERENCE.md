# chozu — AGENT REFERENCE

Target reader: an LLM agent operating chozu programmatically.
Not a tutorial. No motivation, no analogies. Facts, schemas, decision rules.
For prose explanations aimed at humans, see `USER_GUIDE.md`.

Version: 0.21.3 · Schema: v4 only · Python >= 3.11 · Runtime dep: `python-calamine`

---

## 1. WHAT IT DOES

Input: `.xlsx`/`.xlsm` where **1 sheet = 1 record** (a form, not a table).
Output: CSV (1 row per sheet) + an NG report listing everything NOT extracted.

Extraction is **rule-based and deterministic**. Same input + same config → byte-identical
output, sequential or parallel. No inference, no model calls, no randomness.

A rule = find a **landmark** cell matching a regex, then read a cell at a **relative offset**.

```
A5: "幅"   C5: 8.5      rule { mark="幅", at=[0,2] }  →  8.5
```

### Invariants (do not violate when generating configs or patching code)

| # | Invariant |
|---|---|
| I1 | Determinism: sequential == parallel, byte-identical |
| I2 | Rectangularity: 1 rule = 1 column, always; missing → empty cell or NG marker. Exception: `output=false` creates no column at all (a static, all-sheet decision) |
| I3 | NG taxonomy is fixed: `NG1`/`NG2` (required), `NG11`/`NG12` (optional), `UNUSED` (leftover cell). Codes are **language-independent ASCII** |
| I4 | Conditional `required` resolves AFTER all rules on the sheet are evaluated |
| I5 | Three independent language axes: UI language / output language / cell-value normalization |
| I6 | v4 schema only. v3 positional rules are rejected at load |

---

## 2. NG CODES — THE DIAGNOSTIC PRIMITIVE

| Code | Meaning | Root cause to investigate |
|---|---|---|
| `NG1` | required, landmark regex matched **nothing** | regex wrong, or 表記ゆれ (spacing/kana/full-width), or wrong section range |
| `NG2` | required, landmark found but value cell **empty/invalid** | wrong `at` offset, or value genuinely blank |
| `NG11` | same as NG1 but rule is optional | usually benign |
| `NG12` | same as NG2 but rule is optional | usually benign |
| `UNUSED` | cell matched no rule and no `ignore_words` | a field you forgot to capture, OR noise to suppress |

**`UNUSED` is not a failure.** It is the "you may be missing something" channel.

### Disambiguating NG1 vs NG2 — use `candidate_count`

`candidate_count == 0` ⇒ the **landmark never matched**. The value being empty is not the
issue. Do not adjust `at`; fix `mark`.
`candidate_count >= 1` with `ng == "NG2"` ⇒ landmark fine, **offset or emptiness** is the issue.

Get this from the trace JSON (§6). It is the single highest-value field for debugging.

---

## 3. CONFIG SCHEMA (TOML)

Default path: `chozu.toml` in cwd. Override with `--toml`.

```toml
[ini]
schema_version = 4        # required; any other value → ProfileError

[SPEC]                    # profile name = table name (reserved: ini, meta, rule_groups)
section_headers = [["1.部品", 1], ["2.検査", 2]]
rules = [
  [ ... ],   # section 0 rules
  [ ... ],   # section 1 rules
  [ ... ],   # section 2 rules
]
```

`rules` is a list of lists. Index = section number. **Section 0 is implicit** — the region
before the first detected header. `section_headers` maps header text → section index;
multiple texts may map to the same index — this is the primary way to absorb 表記ゆれ
in headers (e.g. both `"2.測定条件"` and `"２．測定条件"` → 1), and is preferable to
`scan_missing_sections`.

### 3.0 TOML table ordering (frequent generation error)

All top-level keys of `[SPEC]` (`rules`, `section_headers`, …) must appear
**before** any `[SPEC.when.*]` subtable header. Re-opening `[SPEC]` after a
subtable is a TOML error (`Cannot declare ('SPEC',) twice`).

```toml
[SPEC]
section_headers = [...]
rules = [...]          # all [SPEC] keys first

[SPEC.when.cond]       # subtables last
rule = "kind"
equals = "a"
```

### 3.1 Profile keys

| Key | Type | Default | Note |
|---|---|---|---|
| `section_headers` | `[[str, int], ...]` | — | header text → section index |
| `rules` | `[[table, ...], ...]` | — | outer index = section |
| `output_columns` | `[[str, [str,...]], ...]` | auto | auto-derived from `column`/`name`. If given: section count must equal the number of `rules` groups, and each section's column count must equal its rules with `output=true` — otherwise ProfileError (columns would shift). Listing an `output=false` rule's column → ProfileError |
| `ignore_words` | `[[str,...], ...]` | `[]` per section | values excluded from UNUSED |
| `skip_sheets` | `[str, ...]` | `[]` | sheet names to skip entirely |
| `value_replacements` | `[[regex, repl], ...]` | `[]` | applied to extracted values |
| `cleanup` | `[str, ...]` | all | `strip`, `unwrap_brackets`, `dedupe_list` |
| `text_normalize` | `str` | `"ja"` | cell-value normalization strategy |
| `scan_missing_sections` | `bool` | `false` | see §3.5 |
| `include` | `[str, ...]` | `[]` | pull in `[rule_groups.<name>]`; concatenation only, no override, duplicates → error |
| `when` | table | `{}` | conditions, see §4 |

### 3.2 Rule keys (v4 inline table)

Unknown keys → ERROR from `chozu check`. Valid set:
`mark`, `at`, `name`, `mode`, `occ`, `required`, `column`, `sep`, `allow_empty`, `output`

| Key | Type | Default | Semantics |
|---|---|---|---|
| `mark` | regex str | **required** | landmark. Matched with `re.match` (prefix) against the normalized cell text. A mark that prefix-matches another rule's label in the same section (`外径` vs `外径公差`) silently takes that rule's value when the longer label comes first — `check` warns; anchor it as `外径$` |
| `at` | `[int,int]` or `[int,int,int,int]` | **required** | `[dRow, dCol]`; for `mode="range"` 4 elements. `"F"` = to end of section/sheet |
| `name` | str | **required** | identifier; also default column name; referenced by `when.rule` |
| `mode` | `"text"`\|`"date"`\|`"format"`\|`"range"` | `"text"` | `date`→`YYYY-MM-DD`; `format`→reproduce number format; `range`→join cells |

**`mode = "format"` scope.** Applied: quoted literals (`0"mm"`→`35mm`),
backslash escapes (`0"±"\1`→`590±1`), decimals / grouping / percent
(`0.000`→`8.500`, `#,##0`→`1,234,567`, `0%`→`20%`), including Excel built-in
format IDs. NOT applied — the raw value is returned instead:
date/time formats (a warning names the rule; use `mode = "date"`),
unparseable formats (exponent, fraction, conditional, alignment), and bare
`0` (integer rounding would drop significant digits). Use `chozu formats`
to survey which formats a real workbook actually contains.
| `occ` | int != 0 | `1` | which match. **Negative counts from the end**: `-1` = last. Non-adopted duplicate landmarks remain `UNUSED` — suppress with `ignore_words` or a consume-only rule if that is noise |
| `required` | bool \| condition-name | `true` (`false` if `output=false`) | see §4 |
| `column` | str | value of `name` | CSV header |
| `sep` | str | — | joiner for `mode="range"` (NOT inside `at`) |
| `allow_empty` | bool | `false` | landmark found + value empty ⇒ no NG2/NG12, cell consumed, excluded from coverage. NG1/NG11 still reported |
| `output` | bool | `true` | `false` ⇒ **no CSV column**, but cells are consumed so they leave UNUSED. Use for approval stamps / boilerplate |

### 3.3 Regex ⇄ TOML quoting (frequent generation bug)

Regexes contain `\`. In TOML **basic strings** (`"..."`) `\` is an escape character.

```toml
mark = "品\s*番"      # ✗ TOML SYNTAX ERROR
mark = "品\\s*番"     # ○ works, ugly
mark = '品\s*番'      # ◎ literal string — ALWAYS PREFER THIS
```

Literal strings cannot contain `'`. Only then fall back to `"..."` with `\\`.

`()` needs no escaping for TOML. It is regex-significant: `(a|b)` = group,
`\(` = literal paren → `'\(株\)'`.

**Semantic traps that compile but mean the wrong thing** (`chozu check` warns on the first two):

| Written | Actual meaning | Intended |
|---|---|---|
| `[図\|品]番` | char class: one of `図`,`\|`,`品` | `(図\|品)番` |
| `防振クリップ*` | `プ` repeated 0+ times | `防振クリップ.*` |
| `(株)` | group capturing `株` | `\(株\)` |

### 3.4 Section ranges

Section _n_ spans from its detected header row to the row before the next detected header.
Section 0 = row 1 to the row before the first detected header.
**Header not found ⇒ empty range ⇒ every rule in it yields NG1.**

### 3.5 `scan_missing_sections`

`true` ⇒ an undetected section is assigned the span between the previous and next **found**
headers instead of an empty range. Rescues content whose heading was lost to 表記ゆれ.
Ranges overlap neighbours, so rescued sections are evaluated **after** detected ones and skip
any cell (landmark or value) another section already used; UNUSED is reported once, by the
detected section that owns the row. In trace JSON a rescued section has `"rescued": true` and
`"detected": false` even though its range is non-empty.
Opt-in because it raises the chance of grabbing a neighbouring section's label.
**Prefer fixing the header regex; this is a fallback.**

---

## 4. CONDITIONAL REQUIRED (`when`)

`required` accepts a **condition name** instead of a bool.

```toml
[SPEC.when.kind_a]
rule = "kind"          # a rule `name` — its ADOPTED VALUE is tested
equals = "a"
```

Referenced from a rule:

```toml
{ mark = "a仕様", at = [0,2], name = "a_spec", required = "kind_a" }
```

Exactly one comparator per condition table: `equals` (str) | `in` (list) | `matches`
(regex, `re.match` = prefix).

### 4.1 Resolution semantics

| Trigger state | Condition | Effective required |
|---|---|---|
| value matches | holds | `true` → NG1/NG2 |
| value present, no match | fails | `false` → NG11/NG12 |
| **trigger rule not detected** | **fails** | `false` → NG11/NG12 |

The third row is the most common source of "my config looks right but nothing is required".
The real defect is upstream: the trigger rule itself is NG. **Fix the trigger first.**

Conditions resolve after all rules are evaluated (I4), so the trigger may live in **any**
section, including a later one.

### 4.2 Composition (AND / OR / NOT)

```toml
[SPEC.when.special]      # part
rule = "model_type"
matches = '特殊'

[SPEC.when.kind_a]       # part
rule = "kind"
equals = "a"

[SPEC.when.needs_base]   # composite
all_of  = ["kind_a"]
none_of = ["special"]    # negation lives here
```

`all_of` (AND) · `any_of` (OR) · `none_of` (NOT). Several in one table ⇒ AND-combined.
Composites may nest.

**Hard rules:**
- Own comparator (`rule`/`equals`/`in`/`matches`) and composition keys in the **same table**
  → ProfileError. Split into named parts.
- Reference to an undefined condition → ProfileError.
- Cycles (`a→b→a`, self-reference) → ProfileError at load time, with the path in the message.
- Nesting depth > 5 → WARNING (not an error).

There is no `!name` negation syntax and no expression syntax. Use `none_of`.

---

## 5. CLI

```
chozu extract <xlsx|glob> <PROFILE> [--toml PATH] [--out-dir DIR] [--tag NAME]
              [--merge] [--workers N] [--lang ja|en] [--timestamp]
              [--no-stats] [--no-ng-in-csv] [--no-clean-values] [--debug]
chozu preview <xlsx> <PROFILE> [--toml PATH] [--sheet NAME]
              [--all|--ng|--unused|--ng-unused] [-o OUT] [--out-dir DIR]
              [--format html|json|jsonl] [--indent] [--suggest] [--workers N]
chozu check   <toml> [--format text|json] [--indent] [--resolve PROFILE]
chozu init    <xlsx> [--annotated TEACHER] [-o OUT]
chozu fmt     <toml> [--diff]
chozu ui
```

Exit codes: `0` ok · `1` error. `check` returns 0 when only warnings exist.
`ChozuError` subclasses print a one-line message, no traceback. Other exceptions propagate.

Outputs: `output_<tag>.csv`, `output_<tag>_ng.csv`, `output_<tag>_merged.csv` (with `--merge`).
`--timestamp` appends `_YYYYmmdd_HHMMSS` (one shared timestamp per run).

### Preview selection modes

`all` · `ng` (required NG only) · `unused` · `ng_unused`.
`unused` is **disjoint from `ng`**: sheets with no NG can still have UNUSED cells.

---

## 6. MACHINE-READABLE OUTPUT

### 6.1 Trace — `--format json|jsonl`

Built from the same `SheetTrace` as the HTML preview, so they cannot drift.
Prefer `jsonl` (1 line per sheet: greppable, appendable, truncatable).
Compact + `ensure_ascii=False` by default. JSON written to stdout (`check --format json`,
`formats --format json`) is **always UTF-8**, whatever the console/locale encoding — read the
pipe as UTF-8 (on Japanese Windows the locale default is cp932; do not use it here).

```jsonc
{
  "schema": 1, "sheet": "S001", "source": "book.xlsx", "profile": "SPEC",
  "config": {"path": "...", "mtime": "...", "digest": "3de0f104e282"},
  "sections": [{"index":1,"name":"1.部品","start_row":3,"end_row":9,"detected":true,"rescued":false}],
  "rules": [{
    "name":"pn", "section":0, "pattern":"品番", "mode":"text", "offsets":[0,1],
    "occurrence":1, "required":true, "output":true,
    "candidates":[{"row":1,"col":1,"a1":"A1","text":"品番"}],
    "candidate_count":1,
    "chosen":{"row":1,"col":1,"a1":"A1"},
    "target_cells":[{"row":1,"col":2,"a1":"B1"}],
    "raw_value":"X-100", "value":"X-100", "ng":null
  }],
  "conditions": [{"name":"needs_base","composite":true,"trigger_rule":null,
                  "trigger_value":null,"trigger_missing":false,
                  "test":"all_of ['kind_a'] かつ none_of ['special']",
                  "members":["kind_a","special"],"holds":false}],
  "unused":  [{"section":1,"row":9,"col":5,"a1":"E9","text":"余り"}],
  "ignored": []
}
```

Contains only facts — no interpretation, no "possibly". Coordinates are 1-based
`row`/`col` plus A1 notation.

### 6.2 Check — `--format json`

```jsonc
{"schema":1,"path":"chozu.toml","ok":false,"errors":1,"warnings":2,
 "config":{"digest":"..."},
 "messages":[{"level":"WARN|ERROR","where":"[SPEC] rules[1][0]",
              "message":"...","profile":"SPEC","section":1,"rule_index":0}]}
```

`profile`/`section`/`rule_index` locate the offending rule without parsing `where`.
Profile-wide findings have `section: null`.

### 6.3 NG report CSV

Columns (positional; header text is localized, **NG codes are not**):
`sheet, section, name, ng_type, pattern, required`.
Line 1 may be a `# chozu: <path> (更新 ... / sha256:...)` provenance note —
`load_ng_csv()` skips `#` lines; files without it still load.

---

## 7. PYTHON API

```python
import chozu
```

### Core

```python
extract_workbook(excel_path, profile: Profile|str, toml_path=None, options=None,
                 progress=None, workers=None, should_cancel=None) -> WorkbookResult
run_extraction(excel_path, profile_name, toml_path, out_dir="./out", out_tag=None,
               debug=False, ng_placeholders=True, clean_values=True, progress=None,
               workers=None, lang=None, timestamp=False, collect_stats=True,
               should_cancel=None) -> RunResult
run_batch(patterns, profile_name, toml_path, ..., merge=False, merge_tag=None) -> BatchResult
load_profile(toml_path, profile) -> Profile
list_profiles(toml_path) -> list[str]
```

`extract_workbook` performs **no file I/O for output**. Use it when embedding.

### Result objects

| Type | Fields |
|---|---|
| `WorkbookResult` | `profile, header_rows, rows, ngs, sheets_skipped, ng_sheets, elapsed_sec, coverage, stats` + `sheets_done` |
| `RunResult` | `csv_path, ng_path, sheets_done, sheets_skipped, ng_count, elapsed_sec, ng_sheets, ngs, coverage, stats` |
| `BatchResult` | `succeeded, failed, merged_csv` |
| `NgRecord` | `sheet, section, name, ng_type, pattern, required` |
| `Coverage` | `sheets_total, sheets_clean, req_total, req_filled, opt_total, opt_filled, unused, conditions` + `clean_rate()`, `fill_rate(include_optional=False)` |
| `ConfigStamp` | `path, mtime, digest, size` + `oneline()`, `ConfigStamp.of(path)` |

`rows[i][0]` is the sheet name (with `--merge`: `[0]`=file, `[1]`=sheet).
`header_rows` is `(section-name row, column-name row)`; **only the column row is written to CSV**.

### Analysis

```python
summarize_ngs(ngs) -> NgSummary          # .type_counts() .top_items(n) .top_sheets(n) .top_unused(n)
NgFilter(ng_types=None, section=None, required=None, sheet_contains=None).apply(ngs)
load_ng_csv(path) -> list[NgRecord]
diff_ngs(old, new) -> NgDiff             # .regressions .fixes .common_count
sections_of(ngs) / ng_types_of(ngs)
```

`RunStats` (`result.stats`, `None` if `collect_stats=False`) — whole-run analytics:

| Method | Finds |
|---|---|
| `dead_rules()` | hit rate 0% across all sheets ⇒ rule never matched anywhere |
| `ambiguous_rules()` | 2+ candidates on some sheet ⇒ `occ=1` silently took the first |
| `constant_rules()` | same value on every sheet ⇒ probably grabbing a fixed neighbouring label |
| `top_unused_spots(n)` | UNUSED clustered by **cell position** (`UnusedSpot.row/col/count/samples/label_hint`) |
| `outlier_sheets()` | sheets whose missing-rule signature differs from the majority |
| `rule_list()` | per-rule `hit_rate()`, fill rate, candidate distribution |

`RunStats` is mergeable (`.merge(other)`); parallel workers merge automatically.
Overhead measured: +4.5% (400 sheets × 40 rules) to +8.9% worst case.

### Trace / check

```python
from chozu import preview, trace_json
recs = preview.collect_traces(xlsx, profile, toml, which="ng", sheets=None)
trace_json.write_traces("trace.jsonl", recs, jsonl=True, indent=False)
trace_json.sheet_to_dict(sheet_trace, profile, source=None) -> dict
trace_json.dumps(obj, indent=False) -> str      # ensure_ascii=False, compact

from chozu.check import check_messages, check_report
check_messages(toml) -> list[(level, where, text)]
check_report(toml)   -> dict                    # same as --format json
```

### Exceptions

`ChozuError` ⊃ `ProfileError` (config), `SheetError` (workbook), `Cancelled` (user abort —
not a failure; no output files are written).

### Cancellation

`should_cancel: Callable[[], bool]`. Checked per sheet (sequential) / per chunk (parallel).
The in-flight unit finishes; no partial CSV is written. Raises `Cancelled`.

---

## 8. DIAGNOSTIC DECISION TREE

Given a complaint "value X is not extracted":

```
1. Run: chozu preview <xlsx> <PROFILE> --format jsonl -o t.jsonl
2. Locate the rule by "name" in t.jsonl.

   candidate_count == 0
     → landmark never matched.
       a. Is the rule's section "detected": false?    → header regex broken,
                                                        or set scan_missing_sections
       b. Compare "pattern" against the actual cell text (check "unused" entries
          nearby for the real string) → 表記ゆれ: spaces, full/half width, kana,
          brackets, trailing colon
       c. Check the semantic traps in §3.3
     → DO NOT touch `at`.

   candidate_count >= 1, ng == "NG2"
     → landmark fine, value not read.
       a. Wrong `at` offset — compare "chosen" (landmark) with where the value
          actually sits
       b. Value legitimately blank → set allow_empty = true
       c. Wrong occurrence — see candidate list; use occ=N or occ=-1

   ng == null but value wrong
     → occ picked the wrong candidate (check candidates[]), or
       cleanup/value_replacements altered it (compare raw_value vs value)

   rule required but never enforced
     → inspect "conditions": trigger_missing==true means the TRIGGER rule is NG.
       Fix the trigger, not this rule.
```

**`coverage` of 1.00 does not mean nothing was missed.** Coverage only measures rules
that exist. A field with no rule at all is invisible to it and surfaces only as `UNUSED`.
Always check `UNUSED` and `RunStats` before declaring a config complete.

For "we are missing fields we didn't notice":
`RunStats.top_unused_spots()` → recurring UNUSED at the same cell position ⇒ an
uncaptured field. Add a rule, or `ignore_words`, or an `output=false` consume-only rule.

---

## 9. CONFIG GENERATION LOOP

```
1. chozu init <xlsx> -o chozu.toml        # optional draft (uses inference)
2. chozu check chozu.toml --format json   # structural validity + lint
   → fix using profile/section/rule_index; repeat until errors == 0
3. chozu preview <xlsx> <P> --all --format jsonl -o t.jsonl
   → for each rule with candidate_count == 0 or ng != null, apply §8
4. chozu extract <xlsx> <P>
   → inspect result.coverage.clean_rate() / fill_rate(), RunStats.dead_rules()
```

Step 2 is cheap and catches: unknown keys, bad offsets, duplicate `name`
(**ERROR when referenced by a `when`**, since the trigger becomes ambiguous),
undefined condition references, condition cycles, regex traps.

`chozu init` uses inference; everything after is deterministic. Keep inference to
step 1 only.

---

## 10. GOTCHAS

- `name` duplication across rules is legal but harmful: CSV columns become
  indistinguishable and `when.rule` cannot resolve. Use distinct `name`, and `column`
  to control the header.
- `occ = 0` is rejected. Negative = from the end.
- `matches` is `re.match` (prefix), **not** `fullmatch` or `search`. Anchor with `.*`
  when you mean "contains": `'(?!.*X).*'` for "does not contain X" (or better: `none_of`).
- Adding a `when` condition that no rule references → WARNING (dead config).
- Config not found / malformed → `ProfileError` with guidance, not a traceback.
- The config's SHA-256 digest is stamped into the log, ng.csv line 1, preview HTML and
  trace JSON. **If a change appears to have no effect, compare digests** — the usual
  cause is editing a different file than the one being run.
- Locale files: dropping `<code>.toml` into `chozu/i18n/locales/` adds a UI language at
  startup; missing keys fall back to Japanese; `[meta] language_name` sets the display name.
