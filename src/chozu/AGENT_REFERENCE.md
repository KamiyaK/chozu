# chozu — AGENT REFERENCE

Target reader: an LLM agent operating chozu programmatically.
Not a tutorial. No motivation, no analogies. Facts, schemas, decision rules.
For prose explanations aimed at humans, see `USER_GUIDE.md`.

This file ships inside the package. `chozu agent-guide` prints the copy that matches the
installed version (`--toc` lists sections, `--section 6` prints one section). Prefer it over
a copy found elsewhere: flags and JSON keys below are only guaranteed for that version.

Version: 0.28.0 · Schema: v4 only · Python >= 3.11 · Runtime dep: `python-calamine`

**Reading order by task** (read these first; the rest is reference to look up):

| Task | Read first |
|---|---|
| Draft or fix a config for a human | §9 (workflow, decision cards, hand-off) → §3 (schema) → §10 (gotchas) |
| Diagnose NG / UNUSED on an existing config | §2 → §8 → §6.4 (value notices) |
| Drive chozu from code or another tool | §5 (CLI) → §6 (JSON) → §7 (Python API) |

---

## 1. WHAT IT DOES

Input: a workbook where **1 sheet = 1 record** (a form, not a table). `.xlsx` / `.xlsm`
fully; `.xls` / `.ods` too, except that `mode = "format"` returns raw values there.
Output: CSV (1 row per sheet) + an NG report listing everything NOT extracted.

Interfaces: a **desktop GUI** (`chozu ui`; tkinter from the standard library, so it does not
show up in the dependency list), a CLI, and a Python API. This file covers the CLI and the
API; send human users who do not use a terminal to the GUI.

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

`[ini]` holds `schema_version` (always write `4`) and optional defaults for `max_row` /
`max_col` (§3.1).

```toml
[ini]
schema_version = 4        # write it; missing → WARN, treated as 4; any other value → ProfileError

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
| `section_headers` | `[[str, int], ...]` | — | header text → section index (1–999; `0` is rejected). **Plain text, exact match — not a regex.** See §3.4 |
| `rules` | `[[table, ...], ...]` | — | outer index = section |
| `output_columns` | `[[str, [str,...]], ...]` | auto | **Omit it** — see §3.6. Auto-derived from `column`/`name`. If given: section count must equal the number of `rules` groups, and each section's column count must equal its rules with `output=true` — otherwise ProfileError (columns would shift). Listing an `output=false` rule's column → ProfileError |
| `ignore_words` | `[[str,...], ...]` | `[]` per section | outer index = section. A cell whose whole normalized text equals one of these is not reported as UNUSED. Exact match, not regex. No other effect (a rule can still read the cell) |
| `skip_sheets` | `[str, ...]` | `[]` | sheet names to skip entirely |
| `value_replacements` | `[[regex, repl], ...]` | `[]` | `re.sub` on extracted values, after `cleanup`. See §3.7 |
| `cleanup` | `[str, ...]` | all three | subset of `strip`, `unwrap_brackets`, `dedupe_list`. See §3.7 |
| `text_normalize` | `str` | `"ja"` | `"ja"` \| `"nfkc"` \| `"casefold"` \| `"none"`. See §3.7 |
| `header_match` | `"exact"` \| `"ignore_space"` | `"exact"` | how `section_headers` are compared, see §3.4. Any other value → ProfileError |
| `scan_missing_sections` | `bool` | `false` | see §3.5 |
| `max_row` | int 1–1048576 | none | read only rows 1..max_row. Cells below are ignored entirely (not extracted, not UNUSED); how many had a value is reported in `outside_limits` (§6.4) and logged once per workbook (`preview`, `dump` and `try` log it too). Omitted ⇒ read everything (pre-0.24 behaviour) |
| `max_col` | int 1–16384 or column letters (`"AZ"`, case-insensitive) | none | same for columns |
| `include` | `[str, ...]` | `[]` | pull in `[rule_groups.<name>]`; concatenation only, no override, duplicates → error. See §3.8 |
| `when` | table | `{}` | conditions, see §4 |

`max_row` / `max_col` may also be written in `[ini]` as the default for every profile that
does not set its own. Each key is resolved separately: profile value, else `[ini]` value,
else no limit. To read everything for one profile under an `[ini]` default, write the Excel
maximum in that profile (`max_row = 1048576`, `max_col = "XFD"`).

### 3.2 Rule keys (v4 inline table)

Unknown keys → ERROR from `chozu check`. Valid set:
`mark`, `at`, `name`, `mode`, `occ`, `required`, `column`, `sep`, `allow_empty`, `output`

| Key | Type | Default | Semantics |
|---|---|---|---|
| `mark` | regex str | **required** | landmark. Matched with `re.match` (prefix) against the normalized cell text. If it also prefix-matches another rule's label in the same section (`外径` vs `外径公差`), extraction takes the wrong cell without any NG on sheets where the longer label comes first. `check` warns (`mark-prefix-shadow`); anchor it as `外径$` |
| `at` | `[int,int]` or `[int,int,int,int]` | **required** | `[dRow, dCol]` from the landmark cell to the value cell; negative = up/left. Integers only (no floats, no strings), within ±1,048,576. For `mode="range"`: `[dRow_start, dCol_start, dRow_end, dCol_end]` — exactly this is where `"F"` is allowed; see "`mode = "range"`" below |
| `name` | str | **required** | identifier; also default column name; referenced by `when.rule` |
| `mode` | `"text"`\|`"date"`\|`"format"`\|`"range"` | `"text"` | `date`→`YYYY-MM-DD`; `format`→reproduce number format; `range`→join cells |
| `occ` | int != 0 | `1` | which match. **Negative counts from the end**: `-1` = last. Non-adopted duplicate landmarks remain `UNUSED` — suppress with `ignore_words` or a consume-only rule if that is noise |
| `required` | bool \| condition-name | `true` (`false` if `output=false`) | see §4 |
| `column` | str | value of `name` | CSV header |
| `sep` | str | `"/"` | joiner between **rows** for `mode="range"` (NOT inside `at`) |
| `allow_empty` | bool | `false` | landmark found + value empty ⇒ no NG2/NG12, cell consumed, excluded from coverage. NG1/NG11 still reported |
| `output` | bool | `true` | `false` ⇒ **no CSV column**, but the landmark and value cells are marked used, so they are not reported as UNUSED. Use for approval stamps / boilerplate |

**`mode = "format"` scope.** Applied: quoted literals (`0"mm"`→`35mm`),
backslash escapes (`0"±"\1`→`590±1`), decimals / grouping / percent
(`0.000`→`8.500`, `#,##0`→`1,234,567`, `0%`→`20%`), including Excel built-in
format IDs. NOT applied:

| Format | Output | Warning |
|---|---|---|
| bare `0` (integer rounding would drop significant digits) | raw value (`211.2`) | none |
| date / time / 和暦 | ISO form: `2026-04-01`, `12:00:00`, `2026-04-01 12:00:00` | notice `format-date` (§6.4) |
| exponent, fraction, conditional (even with a quoted literal) | raw value | notice `format-not-applied` |
| unquoted currency with no literal (`¥#,##0`) | raw value | notice `format-not-applied` |
| color / alignment / locale-only `[$-411]` (removed before judging: `[Red]#,##0`, `0.0_ `) | reproduced (`1,234`, `10.0`) | none |
| General, `@`, no digit placeholder | raw value | none |
| with a quoted literal: color / alignment / locale-only `[$-411]` dropped | `[Red]0"mm"`→`35mm` | none (meaning unchanged) |
| with a quoted literal: unquoted currency, `[$¥-411]`, a 2nd number token dropped | partly reproduced (`¥#,##0"円"`→`1,235円`) | notice `format-partial` |
| negative value with a 2nd section, zero with a 3rd section (`#,##0;(#,##0)`) | first section used (`-1,234`) | notice `format-partial` (positive values: none) |
| any format in `.xls` / `.ods` | raw value | log once per workbook + notice `format-unavailable` per rule (§6.4) |

Use `mode = "date"` for dates. `chozu formats` surveys which formats a workbook
contains. For date/time formats, `raw` / `samples` keep the serial (`'46113'`) and
`current` is what extraction outputs (`2026-04-01`, `2026-04-01 12:00:00`, `12:00:00`,
`46113 days, 12:00:00`; 1904 date system handled). `notices` names a sample that is not
a normal date with the value-notice kind (`date-unconvertible`, `date-serial-1900`).

**`mode = "range"`.** `at = [dRow_start, dCol_start, dRow_end, dCol_end]` — two corners,
each an offset from the landmark cell, **both inclusive**. Not height/width.

```
landmark at A1, at = [1, 1, 3, 2]  →  rows 2..4, columns B..C
```

- `"F"` as `dRow_end` = down to the last row of the section; as `dCol_end` = right to the
  last used column of the sheet. (`"F"` in a start position means 0 and `check` warns.)
- With `dRow_end = "F"` the range also **stops before the first later row that holds another
  rule's landmark** (same section). Without this an open range would swallow the following
  items. A numeric `dRow_end` is taken literally.
- Merged cells: the value lives only in the merged block's top-left cell. A range picks it up
  only if that top-left cell is inside the range; the rest of the block reads as empty.
- `"F"` never goes past `max_row` / `max_col`: cells outside them are not read at all
  (neither extracted nor UNUSED).
- Join order is **row-major**: within a row, cells are concatenated left to right with
  **no separator**; rows are joined with `sep`. Rows with no value contribute nothing
  (no empty segment, no trailing `sep`).
- Skipped: empty cells, cells whose text is `None`/`none`/`NULL`/blank, and the landmark
  cell itself. **Not skipped: `ignore_words`** — those only affect UNUSED reporting.
- No value in the whole range ⇒ NG2/NG12.
- `cleanup` and `value_replacements` are **not applied** to range values — not even
  `strip`. Tabs and full-width spaces around each cell's text stay in the output
  (`"\tP-01  /\u3000P-02"`). Tidying is for the next stage (e.g. Tenugui), not chozu.
- Values are the original cell text (`mode="text"` rendering), not the normalized text.
- A numeric `dRow_end` is a hard limit: rows beyond it are dropped. When the row right below
  still has values, the value notice `range-truncated` is raised (§6.4). For a list of varying length, set it to the largest count the form can have, and
  ask the human for that number (§9). `"F"` avoids the limit, but in a section rescued by
  `scan_missing_sections` (§3.5) the range overlaps its neighbours and can pick up
  stray cells below the list — prefer a numeric end there.

```toml
{ mark = "特記事項", at = [1, 0, "F", 3], name = "notes", mode = "range", sep = "\n" }
```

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
| `固定クリップ*` | `プ` repeated 0+ times | `固定クリップ.*` |
| `(株)` | group capturing `株` | `\(株\)` |

### 3.4 Section headers and ranges

**How a header is recognized.** For each row, only its **first non-empty cell** is looked
at. The row is a header if that cell's normalized, whitespace-trimmed text is **equal** to
a `section_headers` text (normalized and trimmed the same way). No regex, no prefix or
substring match.

| Sheet cell (first in row) | `section_headers` text | Header? |
|---|---|---|
| `1.部品` | `"1.部品"` | yes |
| ` １．部品 ` (full-width, padded) | `"1.部品"` | yes — normalization (§3.7) makes them equal |
| `1.部品表` | `"1.部品"` | **no** — add `["1.部品表", 1]` |
| `1.部品` in column B, something else in column A | `"1.部品"` | **no** — not the first cell of the row |
| `1.部品` | `"1\\.部.*"` | **no** — the text is not a regex |

**`header_match = "ignore_space"`** removes every whitespace character (`\s`: ASCII and
ideographic space, tab, newline inside a cell) from both sides before comparing — removed,
not collapsed, so `1 .寸 法` equals `1.寸法`. Affects `section_headers` only (`mark` is a
regex: keep writing `\s*`; `ignore_words` is unchanged). Two headers that become equal
with different indexes → ProfileError; with the same index → fine. Detected header cells
are not UNUSED; the first occurrence still starts the section. Under `"exact"` (default)
results are unchanged. Use it whenever headers carry stray spaces — it is cheaper and
safer than `scan_missing_sections`, which only rescues what is still undetected after it.

To absorb other 表記ゆれ, list every variant with the same index:
`[["1.部品", 1], ["1.部品表", 1], ["部品", 1]]`. Two texts that normalize to the same string
but carry different indexes → ProfileError. `preview --suggest` proposes the line to add (§6.1).

**Ranges.** Section _n_ spans from its header row to the row before the next detected header.
Section 0 (implicit, never listed in `section_headers`) = row 1 to the row before the first
detected header.

- The same header appearing twice on a sheet: the **first** row starts the section; later
  occurrences are ordinary rows inside whatever section contains them (not an error, not UNUSED).
- **Header not found ⇒ empty range ⇒ every rule in it yields NG1/NG11.** The header cell
  itself is then reported as **UNUSED** — a header text in the UNUSED list means a
  `section_headers` mismatch, not a missing rule. Whitespace inside the cell
  (`1. 寸 法`, `2.部　品`) is the usual cause: it is not removed by normalization; set
  `header_match = "ignore_space"`.
- Indexes must be contiguous from 1 in practice: `rules` needs exactly
  `max(index) + 1` groups (more → ProfileError; fewer → the missing sections extract nothing).
- A sheet with no headers at all is one big section 0. For such forms use one placeholder
  header that never occurs, e.g. `section_headers = [["__none__", 1]]`, `rules = [[…], []]`.

### 3.5 `scan_missing_sections`

`true` ⇒ an undetected section is assigned the span between the previous and next **found**
headers instead of an empty range. Rescues content whose heading was lost to 表記ゆれ.
Ranges overlap neighbours, so rescued sections are evaluated **after** detected ones and skip
any cell (landmark or value) another section already used; UNUSED is reported once, by the
detected section that owns the row. In trace JSON a rescued section has `"rescued": true` and
`"detected": false` even though its range is non-empty.
Opt-in because it raises the chance of grabbing a neighbouring section's label.
**Prefer `header_match = "ignore_space"` or adding the header variant to `section_headers`
(§3.4); this is a fallback.** It applies only to sections still undetected after
`header_match`; a section found by `header_match` is detected, not rescued.

### 3.6 Section labels and `output_columns`

Each section has a label. It appears as `section` in the NG report and in JSON, never in the
main CSV. Without `output_columns` it is the first `section_headers` text for that index, and
`"0.概要"` for section 0. Column headers come from each rule's `column` (default: `name`).

`output_columns = [[label, [header, ...]], ...]` overrides both, **positionally**: entry _i_
is section _i_ (entry 0 = section 0; give it any label, e.g. `"0.概要"`), and its headers are
laid over that section's `output = true` rules in rule order.

- It **cannot reorder or drop columns** — column order is always rule order. A header list
  in a different order silently mislabels the values.
- It adds nothing `column` cannot do, and every rule edit must be mirrored in it
  (count mismatch → ProfileError).

**When generating a config: do not emit `output_columns`.** Use `column` for header text.
Keep it only when editing an existing config that already has it.

### 3.7 Normalization and cleanup

Two different things, applied at different points:

| | Applied to | Purpose |
|---|---|---|
| `text_normalize` | every **string cell** as it is read | what `mark`, `section_headers`, `ignore_words` are matched against |
| `cleanup`, `value_replacements` | the **extracted value** of non-range rules — the original cell text, **not normalized** | tidy the output |

**`text_normalize`** (number/date cells are not normalized; they become text as `450`, `8.5`):

| Value | Effect |
|---|---|
| `"ja"` (default) | Unicode NFKC, except hiragana/katakana/`ー` in U+3040–U+30FF are left as they are. So: full-width alphanumerics and symbols → half-width (`Ａ１`→`A1`, `（`→`(`, `：`→`:`, `．`→`.`), ideographic space → ASCII space, half-width kana → full-width (`ｶﾞ`→`ガ`), compatibility characters decomposed (`①`→`1`, `㎜`→`mm`) |
| `"nfkc"` | plain NFKC (differs from `"ja"` only for a few kana compatibility forms) |
| `"casefold"` | NFKC + case-insensitive (`ABC`→`abc`); write `mark` in lower case |
| `"none"` | no change |

Consequences for writing `mark`:
- Write `mark` in **normalized form**: half-width digits/letters/parentheses/colon, full-width
  kana. `'外径\(mm\)'` matches a cell showing `外径（ｍｍ）`; `'外径（mm）'` never matches.
  (`section_headers` and `ignore_words` texts are normalized for you; `mark` is a regex and is not.)
- Whitespace is **not removed or collapsed** — `品 番` stays `品 番`. Use `'品\s*番'`.
- Leading/trailing whitespace of a cell is kept for `mark` matching (`re.match` anchors at
  position 0, so a leading space defeats `'品番'`); it is trimmed only for header and
  `ignore_words` comparison.
- Do not guess: `chozu dump` prints the normalized `text` of every cell (§6.5).

Consequences for writing `value_replacements`: the pattern sees the **original** text, so
full-width variants are not folded for you. `'\s*mm$'` does not strip `１５０ｍｍ`; write
the variants as character classes: `'\s*[mｍ][mｍ]$'`. The same holds for digits and
punctuation inside the pattern.

The extracted **value** keeps the cell's original notation (`mode="text"` returns `ＡＢ-1`
as written); normalization is for matching only.

**`cleanup`** steps run in this fixed order, then `value_replacements`:

| Step | Effect | Examples |
|---|---|---|
| `strip` | trim surrounding whitespace | `" x "`→`x` |
| `unwrap_brackets` | remove **one** pair of round brackets `()` / `（）` enclosing the **whole** value, only if no other round bracket is inside | `(F0012)`→`F0012`; `(a)(b)`, `[x]`, `F(12)` unchanged |
| `dedupe_list` | split on `,` `、` `，`; **only if a duplicate exists**, drop duplicates (first kept) and rejoin with `,`. **Skipped if any part is a plain number** (thousands separators, dimensions) | `A,A`→`A`; `A、B，A`→`A,B`; `A,B`, `1,000,000`, `10,10,5` unchanged |

`cleanup = []` disables all three. If the result would be empty, the original value is kept.
`value_replacements = [[regex, repl], ...]` is `re.sub` (anywhere in the value, all
occurrences), applied in list order. CLI `--no-clean-values` turns off both. The trace
shows `raw_value` (before) and `value` (after).

### 3.8 `rule_groups` (shared rules)

```toml
[ini]
schema_version = 4

[rule_groups.common]
rules = [
  [ { mark = '品\s*番', at = [0, 1], name = "part_no" } ],   # section 0
  [ { mark = "材料", at = [0, 2], name = "material" } ],      # section 1
]

[SPEC]
include = ["common"]
section_headers = [["1.部品", 1]]
rules = [
  [ { mark = "発行日", at = [0, 1], name = "issue_date", mode = "date" } ],
  [ { mark = "幅", at = [0, 2], name = "width" } ],
]
```

- A group has **one key: `rules`**, with the same shape as a profile's `rules` (outer index =
  section). `ignore_words`, `when`, `section_headers` etc. inside a group are ignored — put
  them in the profile.
- Result per section: rules of the included groups (in `include` order) **first**, then the
  profile's own. CSV column order follows. Above: `part_no, issue_date | material, width`.
- No override: an identical rule in two places → ProfileError. A group may use fewer
  sections than the profile; it may not use more.
- A profile must still define `section_headers` and `rules` itself (`rules = [[], []]` is fine).
- `chozu check <toml> --resolve SPEC` prints the merged rule list with each rule's origin.

### 3.9 Types are checked at load

A value of the wrong TOML type is a `ProfileError` (`check`: `profile-load`), never a
traceback and never a silent reinterpretation. Up to five problems are listed per load.

| Written | Why it is rejected | Write instead |
|---|---|---|
| `skip_sheets = "表紙"` | a string is not a list | `skip_sheets = ["表紙"]` |
| `skip_sheets = [2024]` | a number never equals a sheet name | `skip_sheets = ["2024"]` |
| `value_replacements = ["ab"]` | each entry is a `[regex, replacement]` pair of strings | `[["a", "b"]]` |
| `equals = 1` / `in = "ab"` | cell values are compared as strings; `in` is a list | `equals = "1"` / `in = ["a", "b"]` |
| `at = [0, 1.5]`, `at = [0, "F"]` without `mode = "range"` | offsets are integers | `at = [0, 1]` |
| `occ = 1.5`, `occ = true` | non-zero integer | `occ = 1` |
| `name = 5`, `name = ""` | non-empty string | `name = "5"` |
| `schema_version = "4"` | integer | `schema_version = 4` |

`section_headers` text and `ignore_words` entries may be numbers (`[[2024, 1]]`); they are
compared as text. `mode = "range"` needs all four `at` elements.

The config file must be UTF-8. A leading BOM (Windows Notepad's "UTF-8 with BOM") is
accepted; UTF-16 / Shift_JIS files are rejected with a message saying so.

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

The compared value is the trigger rule's **adopted output value**: after `cleanup` and
`value_replacements` (a `range` value gets no cleanup), and **without** `text_normalize`
(that is only for matching landmarks). A full-width `Ａ` in the cell does not equal
`equals = "A"`; unify it with `value_replacements`, or write `equals` as the cell shows it.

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
              [--format text|json] [--fail-on ng|any]
chozu preview <xlsx> <PROFILE> [--toml PATH] [--sheet NAME]
              [--all|--ng|--unused|--ng-unused|--notices] [-o OUT] [--out-dir DIR]
              [--format html|json|jsonl|sources] [--indent] [--suggest] [--workers N]
              [--lang ja|en]
chozu check   <toml> [--format text|json] [--indent] [--resolve PROFILE]
chozu dump    <xlsx> [PROFILE] [--toml PATH] [--sheet NAME]... [--rows A-B]
              [--list] [--formats] [--normalize NAME] [-o OUT]
chozu try     <xlsx> [PROFILE] [--toml PATH] --rule '<inline table>'
              (or --mark RE --at OFFSETS [--mode M] [--occ N] instead of --rule)
              [--normalize NAME]
              [--section N|NAME] [--replace RULE_NAME] [--sheet NAME]...
              [--all-sheets] [--limit N] [--format text|json]
chozu diff    <old_ng.csv> <new_ng.csv> [--format text|json] [--limit N] [--all]
              [--fail-on regression|any]
chozu formats <xlsx>... [--format text|json] [--indent]
chozu init    <xlsx> [--sheet NAME] [--annotated TEACHER] [--profile-name NAME] [-o OUT]
chozu fmt     <toml> [--diff]
chozu report  [<xlsx> [PROFILE]] [--toml PATH] [--rules] [--format markdown|json] [-o OUT]
              (for issue reports: no cell values, sheet/file names, config content or rule names)
chozu agent-guide [--toc] [--section N] [--path]
chozu ui
```

| Command | Reads | Writes | Use it to |
|---|---|---|---|
| `extract` | xlsx + toml | CSV, NG CSV; result JSON on stdout (`--format json`) | run the extraction, get the run summary (§6.4) |
| `preview --format jsonl` | xlsx + toml | trace file | see why one sheet/rule failed (§6.1) |
| `check` | toml | stdout | validate a config before running it (§6.2) |
| `dump` | xlsx (+ toml) | stdout / file | see the sheet **as chozu sees it** before writing rules (§6.5) |
| `try` | xlsx (+ toml) | stdout | evaluate one rule on every sheet without editing the toml (§6.6) |
| `diff` | two NG CSVs | stdout | confirm an edit fixed things without breaking others (§6.7) |

### Language of messages and outputs

Every command accepts `--lang ja|en` (anywhere on the command line).

| What | Decided by (first match wins) |
|---|---|
| Messages: logs, errors, `--help`, `check` messages, text reports | `--lang` > env `CHOZU_LANG` > OS locale (Japanese → `ja`, anything else → `en`) |
| Files: CSV headers, preview HTML | `--lang` > env `CHOZU_LANG` > `ja` (the OS locale is **not** used) |

So an agent in an English environment gets English messages, while the CSVs it writes keep
the same headers as on a Japanese PC. Set `CHOZU_LANG=en` to make files English as well.
The `# chozu:` stamp on line 1 of the NG CSV never changes with the language. NG codes,
`check` codes and JSON keys are ASCII and never translated; cell values and names from the
config are never translated either. In Python, `chozu.i18n.set_language("en")` switches
messages (the default is `CHOZU_LANG`, else `ja`).

`dump`, `try`, `diff`, `check`, `formats`, `agent-guide` never write to the config or to
the extraction outputs. `try` and `dump` take the profile as an **optional** positional.

### Exit codes

| Code | Meaning |
|---|---|
| `0` | ran to completion. **NG may exist** — NG is a result, not a failure |
| `1` | failure: config error, a workbook could not be read, an output could not be written, `check` found ERRORs |
| `2` | bad command line (argparse) or unknown command |
| `3` | ran to completion, and the condition given by `--fail-on` was met |

`--fail-on` (opt-in): `extract --fail-on ng` → 3 if any required NG (NG1/NG2);
`--fail-on any` also counts optional NG (NG11/NG12). UNUSED never triggers it.
`diff --fail-on regression` → 3 if any required NG is new; `any` also counts optional.
`check` returns 0 when only warnings exist.

### stdout / stderr

Logs go to **stderr**. With `--format json` stdout carries JSON only, always UTF-8
(on Japanese Windows the locale default is cp932 — do not decode with it).

Expected failures print a message to stderr (`Error: ...` / `エラー: ...`), no traceback, exit code 1.
If the command line asked for `--format json` (not `jsonl`), the same error is also written
to stdout so a JSON reader never sees empty output:

```jsonc
{"schema":1,"kind":"error","error_type":"ProfileError","message":"..."}
```

| `error_type` | Cause |
|---|---|
| `ProfileError` | config missing, not UTF-8, TOML syntax, wrong type, unknown profile |
| `SheetError` | workbook missing / in a format calamine cannot read / damaged / password-protected, unknown sheet, no input matched, a sheet whose used range is too large (§10) |
| `ChozuError` | output path equals an input file or is a folder, a file given to `diff` is not an NG report |
| `PermissionError`, `FileExistsError`, … (`OSError`) | an output could not be written (open in Excel, `--out-dir` is a file) |

Other exceptions are bugs and propagate with a traceback.

In batch mode (several inputs) an unreadable workbook does not stop the run: it is listed
in `failed[]` and the exit code is 1 (§6.4).

`init -o`, `dump -o` and `preview -o` refuse an output path that is the input workbook or
the config — nothing is overwritten.

Outputs: `output_<tag>.csv`, `output_<tag>_ng.csv`, `output_<tag>_merged.csv` (with `--merge`).
`--timestamp` appends `_YYYYmmdd_HHMMSS` (one shared timestamp per run). Without it,
`extract` replaces earlier files of the same name without asking and logs one line per
workbook naming them; if the person may have edited the CSV by hand, use `--timestamp`.
With several inputs the tag is `<profile>_<workbook file name>`; a second workbook with the
same file name (from another folder) gets `_2`, `_3`, … so no result is overwritten.
`--tag` must be a plain file-name part (no path separators).
Preview files are `preview_<tag>_<sheet>.html` (`preview_<tag>_<book>_<sheet>.html` when the
folder already holds previews of a different workbook with the same sheet names); a sheet name containing characters that
Windows cannot store (`< > : " / \ | ? *`) is written with those replaced by `_` plus a
6-hex-digit suffix.
Do not construct these names — read `csv` / `ng_csv` from the result JSON (§6.4).

### Preview selection modes

`all` · `ng` (required NG only) · `unused` · `ng_unused` · `notices`.
`unused` is **disjoint from `ng`**: sheets with no NG can still have UNUSED cells.
`notices` (`--notices`, `which="notices"`) picks sheets with value notices (§6.4); it is
also independent of NG. In the preview HTML a notice cell has a **purple triangle in its
top-right corner** (background and outline keep their usual meaning); hover shows every
notice on that cell (kind, description, raw → output, note; `\t` / `\u3000` shown as
escapes, an emptied value as "(empty)"). The sidebar shows the total and per-kind tags;
clicking a tag jumps to the next notice cell.

---

## 6. MACHINE-READABLE OUTPUT

Every JSON document carries `"schema": 1`; all except the trace and the check report also
carry `"kind"`. Keys may be **added** without changing `schema`; a key is removed or changes
meaning only together with a `schema` bump. Ignore keys you do not know.

| `kind` | Produced by | § |
|---|---|---|
| *(none)* — has `rules` | `preview --format json\|jsonl` (one per sheet) | 6.1 |
| *(none)* — has `messages` | `check --format json` | 6.2 |
| `extract_result` | `extract --format json` | 6.4 |
| `sheet_dump` / `sheet_list` | `dump` / `dump --list` | 6.5 |
| `try_result` | `try --format json` | 6.6 |
| `ng_diff` | `diff --format json` | 6.7 |
| `error` | any command given `--format json`, on `ChozuError` or `OSError` | 5 |

### 6.1 Trace — `--format json|jsonl`

Built from the same `SheetTrace` as the HTML preview, so they cannot drift.
Prefer `jsonl` (1 line per sheet: greppable, appendable, truncatable).
Compact + `ensure_ascii=False` by default. JSON on stdout is always UTF-8 (§5).

```jsonc
{
  "schema": 1, "sheet": "S001", "source": "book.xlsx", "profile": "SPEC",
  "config": {"path": "chozu.toml", "mtime": "...", "digest": "3de0f104e282"},   // file name only, no folder
  "sections": [{"index":1,"name":"1.部品","start_row":3,"end_row":9,"detected":true,"rescued":false}],
  "rules": [{
    "name":"pn", "section":0, "pattern":"品番", "mode":"text", "offsets":[0,1],
    "occurrence":1, "required":true, "output":true,
    "candidates":[{"row":1,"col":1,"a1":"A1","text":"品番"}],
    "candidate_count":1,
    "chosen":{"row":1,"col":1,"a1":"A1"},
    "target_cells":[{"row":1,"col":2,"a1":"B1"}],
    "raw_value":"X-100", "value":"X-100", "ng":null,
    "notices":[]          // §6.4: e.g. {"kind":"date-from-number","row":1,"col":2,"a1":"B1",
                          //   "raw":"1234567","output":"5280-02-15","note":""}
  }],
  "conditions": [{"name":"needs_base","composite":true,"trigger_rule":null,
                  "trigger_value":null,"trigger_missing":false,
                  "test":"all_of ['kind_a'] かつ none_of ['special']",
                  "members":["kind_a","special"],"holds":false}],
  "unused":  [{"section":1,"row":9,"col":5,"a1":"E9","text":"余り","shape":"text"}],
  "ignored": []
}
```

`shape` sorts a cell by its characters only, never by meaning: `blank` (whitespace only),
`symbol` (no letter or digit: `★` `?` `- - -` `※`), `value` (ASCII letters/symbols with a
digit: `P-01`, `12.5`), `text` (anything else). Use it to group UNUSED for decision cards;
whether a group is noise is for the human to say (§9).

Contains only facts — no interpretation, no "possibly". Coordinates are 1-based
`row`/`col` plus A1 notation. The trace is written to a file (`-o`, or
`<--out-dir>/trace.jsonl`), not to stdout.

**With `--suggest`** the record gains `"suggest": true`, and near-miss candidates are
attached where they apply. These are the **only estimated values** in any chozu output —
they come from string similarity and can name unrelated cells. Verify with `chozu try`
before editing the config.

```jsonc
// on a rule whose ng == "NG1"
"suggestions": [{"row":2,"col":1,"a1":"A2","text":"外径寸法","score":95,
                 "proposed_mark":"外径$|外径寸法",      // original mark + this cell as an alternative
                 "impact_count":1,                      // cells newly matched in this section
                 "impact":[{"row":2,"col":1,"a1":"A2","text":"外径寸法"}]}]
// on a section with "detected": false (or "rescued": true)
"suggestions": [{"row":4,"col":1,"a1":"A4","text":"1. 部品表","similar_to":"1.部品",
                 "score":95,"proposed_header":"[\"1. 部品表\", 1],"}]   // a line for section_headers
```

Without `--suggest` neither `suggest` nor any `suggestions` key is present.

**Source-cell table — `--format sources`.** The same trace as a Markdown table
(default file `sources.md`), one row per rule: sheet, field, value, cells, landmark
(the A1 of the chosen landmark cell), status (`OK`, the NG kind, or notice kinds).
The value is what `extract` writes, **not tidied**: it is wrapped in `「」` so leading and
trailing spaces show, and tab, newline, U+3000, `\` and `|` are written as `\t` `\n`
`\u3000` `\\` `\|`. When you report a source-cell table, give this file instead of
copying the trace by hand.

### 6.2 Check — `--format json`

```jsonc
{"schema":1,"path":"chozu.toml","ok":false,"errors":1,"warnings":2,
 "config":{"path":"...","mtime":"...","digest":"..."},
 "messages":[{"level":"WARN","code":"mark-prefix-shadow",
              "where":"[SPEC] rules[1][0]","message":"...",
              "profile":"SPEC","section":1,"rule_index":0,
              "rule":{"name":"od","mark":"外径","origin":"[SPEC] rules"},
              "fixes":[{"action":"set_rule_key","key":"mark","old":"外径","new":"外径$"}]}]}
```

- `code` — stable identifier of the finding. **Branch on `code`, never on `message`**
  (the wording is for humans and may change).
- `profile` / `section` / `rule_index` — position **after `include` expansion**. With
  `include`, this is not the position in the TOML text.
- `rule` — present for rule-level findings. `origin` tells where the rule is written:
  `"[SPEC] rules"` or `"[rule_groups.<name>] rules"`. To find the rule in the TOML, search
  `origin` for the inline table with this `name` and `mark`.
- `fixes` — always a list; empty when there is nothing mechanical to propose. More than one
  entry means the right one depends on intent (each then has a `note`). chozu never applies
  a fix; apply it yourself, then re-run `check`.

| `fixes[].action` | Fields | Meaning |
|---|---|---|
| `set_rule_key` | `key`, `old`, `new` | in the rule identified by `rule`, change `key` from `old` to `new` |
| `rename_key` | `old`, `new` | rename a misspelled profile key |
| `set_key` | `table`, `key`, `new` | add/set a key in a top-level table (e.g. `[ini] schema_version`) |
| `remove_rule` | — | delete the rule identified by `rule` |
| `set_condition_key` | `condition`, `key`, `old`, `new` | change a key of `[<profile>.when.<condition>]` |

| `code` | Level | Meaning |
|---|---|---|
| `file-not-found`, `toml-syntax` | ERROR | the file cannot be read / parsed; nothing else is checked |
| `schema-version-missing` | WARN | no `[ini] schema_version` (fix offered) |
| `schema-version-unsupported` | ERROR | newer than this chozu supports |
| `no-profiles`, `profile-not-table` | ERROR | no usable profile table |
| `unknown-key` | WARN | unknown profile key; fix offered when a known key is close |
| `profile-load` | ERROR | `load_profile` rejected the profile; `message` is the loader's text (bad regex, unknown rule key, bad `occ`, column-count mismatch, undefined/cyclic condition, duplicate rule, …). No `fixes`, no `rule` |
| `condition-unused` | WARN | a `when` condition nothing references |
| `condition-empty-compare` | WARN | comparing with `""` never holds |
| `name-duplicate` | WARN | same `name` on several rules |
| `name-duplicate-in-condition` | ERROR | …and a `when` refers to that `name` |
| `section-count-mismatch` | WARN | `rules` groups ≠ sections |
| `offset-open-start`, `offset-invalid`, `range-offsets-short` | WARN/ERROR | bad `at` |
| `rule-duplicate`, `condition-rule-missing` | WARN/ERROR | identical rule twice / `when.rule` names no rule. Normally the loader rejects these first, so they arrive as `profile-load` |
| `regex-pipe-in-class` | WARN | `[図\|品]` — `\|` inside a character class (fix offered) |
| `regex-star-after-char` | WARN | `事項*` — `*` repeats one character (two fixes offered) |
| `mark-prefix-shadow` | WARN | `mark` also prefix-matches another rule's label in the same section → silent wrong value (fix offered: append `$`) |

### 6.3 Output CSVs

**Main CSV** (`output_<tag>.csv`, UTF-8 with BOM) — one header row, one row per sheet:

```
<sheet>, <section 0 rule columns…>, missing_info0, missing_info1,
         <section 1 rule columns…>, missing_info0, missing_info1, …
```

- Column 1 is the sheet name (with `--merge`: source file, then sheet name).
- One column per `output = true` rule, in section order then rule order.
- Each section ends with two diagnostic columns, **named identically in every section**
  (address them by position, not by name): `missing_info0` = `name`s of that section's
  required rules that got NG1, joined with `/`; `missing_info1` = that section's UNUSED cell
  texts, joined with `/`.
- A required rule with no value holds the literal text `NG1` or `NG2` in its cell
  (`--no-ng-in-csv` leaves it empty). Optional rules with no value are empty.
  **Filter these markers out before treating the column as data**, or use the NG report.
- When chozu itself creates the `out` folder (the default `--out-dir`), it also writes `out/.gitignore`
  so the output stays out of git. It does not touch an `out` folder that already existed, or any folder
  with another name. Do not count that file as output.
- Normalizing values (spelling variants, units, splitting `100±5V`) is out of scope for chozu.
  The companion tool `tenugui` (`pip install tenugui`) takes this CSV as is, with or without
  `--merge`, and passes the NG markers through unchanged. `tenugui draft <csv>` writes starter rules.

**NG report** (`output_<tag>_ng.csv`). Columns (positional; header text is localized,
**NG codes are not**):
`sheet, section, name, ng_type, pattern, required`; with `--merge`, a 7th column
`source file` (the same label as in the main CSV: the file name, prefixed with folder names
only when two inputs share a name).
Line 1 may be a `# chozu: <path> (更新 ... / sha256:...)` provenance note —
`load_ng_csv()` skips it; files without it still load. Encoding: UTF-8 with BOM.

### 6.4 Extract result — `extract --format json`

One JSON document on stdout for the whole run. It is the summary a human gets from the GUI
dashboard: use it to decide **where to look next**, then use the trace (§6.1) for the detail.

```jsonc
{
  "schema": 1, "kind": "extract_result", "chozu_version": "0.28.0",
  "profile": "SPEC", "config": {"path":"...","mtime":"...","digest":"..."},
  "totals": {"files":1,"failed":0,"sheets_done":412,
             "ng_required":37,"ng_optional":5,"unused":120,
             "notices":{"date-from-number":12},
             "sheets_skipped":1,"outside_limits":3},
  "files": [{
    "source": "book.xlsx",
    "csv": "out/output_SPEC.csv", "ng_csv": "out/output_SPEC_ng.csv",
    "sheets_done": 412, "sheets_skipped": 1, "elapsed_sec": 1.234,
    "skipped_sheets": ["表紙"],
    "outside_limits": {"sheets":1,"cells":3,"first_truncated":false,
                       "first":[{"sheet":"S377","a1":"B240","cells":3}]},
    "coverage": {"sheets_total":412,"sheets_clean":390,"clean_rate":0.9466,
                 "required_total":8240,"required_filled":8203,"fill_rate":0.9955,
                 "optional_total":412,"optional_filled":407,"unused":120,
                 "conditions":[{"name":"kind_a","holds":200,"fails":210,"trigger_missing":2}],
                 "notices":[{"kind":"date-from-number","rule":"issued","count":12}]},
    "ng": {"required":37,"optional":5,"unused":120,
           "unused_by_shape":{"blank":0,"symbol":64,"value":21,"text":35},
           "by_type":{"NG1":30,"NG2":7,"NG11":5,"NG12":0,"UNUSED":120},
           "by_item":[{"name":"od","count":22}],
           "worst_sheets":[{"sheet":"S031","count":6}], "worst_sheets_truncated":false},
    "stats": {
      "attention": {"dead":["ghost"],"ambiguous":["material"],"constant":["unit"]},
      "rules": [{"name":"material","section":"1.部品","pattern":"材料",
                 "sheets":412,"hits":412,"filled":412,
                 "candidates":{"zero":0,"one":10,"many":402,"max":3},
                 "distinct_values":4,"flags":["ambiguous"],
                 "top_values":[{"value":"SUS304","count":300}],
                 "multi_sheets":["S001","S002"]}],
      "unused_spots": [{"a1":"C44","row":44,"col":3,"count":398,
                        "samples":["AB-1","AB-2"],"row_label":"承認番号"}],
      "unused_spots_truncated": false,
      "outlier_sheets": [{"sheets":["S377"],"missing_rules":["od","id"],
                          "count":1,"share":0.0024}],
      "outlier_sheets_truncated": false
    }
  }],
  "failed": [{"source":"broken.xlsx","error":"..."}]
}
```

- `files[]` has one entry per workbook. With `--merge` every entry points at the same
  `csv`/`ng_csv`, and the top level also has `merged_csv` / `merged_ng_csv`.
- `failed[]` non-empty ⇒ exit code 1; the other workbooks were still processed.
- `stats` is `null` with `--no-stats`.
- `skipped_sheets`: names of the sheets excluded by `skip_sheets`, in workbook order (all of
  them; the final log line shows the number only).
- `outside_limits` (always present, zeros when nothing was left out): values outside `max_row` /
  `max_col`. `cells` = number of **cells that hold a value** (not rows or columns; blank and
  `None`-like cells are not counted, a merged block counts once). `first` = per sheet, the
  first such cell in row-major order and that sheet's count, at most 50 sheets. The values
  themselves are never shown. `totals.outside_limits` sums `cells`. The exit code does not
  change. `preview`, `dump` and `try` log the same warning (on stderr) for the sheets they
  read, but their JSON output has no such field. If a sheet looks empty there, check stderr.
- `notices` (always present): value notices, separate from NG — see the table below.
  `totals.notices` sums them per kind (kinds with 0 are omitted).

**Value notices (`notices`).** Things chozu did to a value that must not pass silently.
Not NG: the value may still be output. Logged once per (kind, rule) with the count.

| `kind` | When | Output |
|---|---|---|
| `date-from-number` | `mode = "date"`, cell is a plain number (no date format) | converted (`1234567` → `5280-02-15`) — check the rule picks the right cell |
| `date-serial-1900` | same, and the serial is 1–60 (also counted as `date-from-number`); not for `.ods` or 1904-date-system workbooks (those convert from 1904-01-01) | converted; Excel's 1900 system shows a date one day later (60 = the non-existent 1900-02-29, in `note`) |
| `date-unconvertible` | `mode = "date"`, negative / non-finite / too large number | **empty** (⇒ NG2 / NG12; no NG with `allow_empty`) |
| `date-bool` | `mode = "date"`, TRUE/FALSE | **empty** (as above) |
| `date-time-only` | `mode = "date"`, a time or duration cell | as read (`12:00:00`, `46113 days, 12:00:00`) |
| `format-date` | `mode = "format"` on a date/time format | ISO form (`2026-04-01`); use `mode = "date"` |
| `format-unavailable` | `mode = "format"` on a number, workbook without format info (`.xls`, `.ods`) | raw value |
| `format-not-applied` | `mode = "format"` on a number, format chozu cannot reproduce (exponent, fraction, condition, unquoted currency without a literal); `note` = the format | raw value |
| `format-partial` | `mode = "format"` on a number, format reproduced in part: a leftover other than color / alignment / locale-only, or a negative / zero value whose own section was not used (also when the first section is a bare `0`); `note` = the format | partly reproduced value |
| `range-truncated` | `mode = "range"` whose end row is a number (not `"F"`): the row right below the range, within its columns, still has values (not empty, not another rule's landmark or the next section header, not a total line). `note` = how many such rows follow (`+3`). Raised regardless of `when` | the range as read (rows below are lost) |

An empty `value` with a `date-unconvertible` / `date-bool` notice means "there was a value,
but it is not a date" — not "the cell was blank". Strings are never parsed as dates and
get no notice.
- `stats.rules[].flags` — mechanical facts, not judgements:

| Flag | Condition | What it usually means |
|---|---|---|
| `dead` | `hits == 0` on every sheet | the `mark` is wrong (or the section is never detected) |
| `ambiguous` | 2+ landmark candidates on some sheet | `occ` picked one silently; check `multi_sheets` |
| `constant` | filled on ≥2 sheets, always the same value | may be reading a fixed neighbouring label — or the value really is constant |

  `top_values`, `missing_sheets` (sheets where the landmark did not match),
  `multi_sheets` (sheets with 2+ candidates) — ≤10 examples each — appear only on flagged rules.
- `unused_spots` — UNUSED grouped by **cell position**. A high `count` means the same cell
  is left over on many sheets: an uncaptured field. `row_label` is the first cell of that row.
- `outlier_sheets` — sheets whose set of missing rules differs from the majority: a
  different form layout mixed in. Rarest first.
- `hits` counts sheets where the landmark matched; `filled` counts sheets where a value was
  obtained. `hits > filled` ⇒ NG2-type problem (offset / empty); `hits` low ⇒ NG1-type.

### 6.5 Sheet dump — `chozu dump`

JSONL on stdout (or `-o FILE`), one line per sheet. No extraction is performed; a config is
optional. This is the ground truth for writing `mark` and `at`: **do not read the workbook
with another library to decide what a rule will see** — normalization, number rendering and
date handling will differ.

```jsonc
{"schema":1,"kind":"sheet_dump","sheet":"S001","source":"book.xlsx",
 "last_row":44,"last_col":9,
 "profile":"SPEC",
 "sections":[{"index":1,"name":"1.部品","start_row":7,"end_row":14,"detected":true,"rescued":false}],
 "cells":[
   {"a1":"A1","row":1,"col":1,"text":"品 番 ABC","value":"品 番　ＡＢＣ"},
   {"a1":"B1","row":1,"col":2,"text":"450","type":"number"},
   {"a1":"C11","row":11,"col":3,"text":"12","type":"number","fmt":"\"φ\"0","format":"φ12"},
   {"a1":"B3","row":3,"col":2,"text":"2026-07-01","type":"date","date":"2026-07-01"}
 ]}
```

| Cell key | Present | Meaning |
|---|---|---|
| `text` | always | normalized string. **`mark` regexes are matched against this** (`re.match`, prefix) |
| `value` | only if ≠ `text` | what `mode="text"` returns (original notation, not normalized) |
| `type` | non-string cells | `number` / `date` / `bool` |
| `fmt` | when formats are read | the cell's Excel number format |
| `format` | only if ≠ plain value | what `mode="format"` returns |
| `date` | date cells / date-formatted numbers | what `mode="date"` returns |

Empty cells are omitted. `profile`, `sections` appear only when a profile is given; the
profile also selects the normalization strategy and applies `skip_sheets` (a sheet named
with `--sheet` is dumped even if skipped). Formats are read when the profile has a
`mode="format"` rule or `--formats` is given — without them `fmt`/`format` are absent, which
does **not** mean the cell has no format.

`chozu dump <xlsx> --list` → `{"schema":1,"kind":"sheet_list","source":"…","sheets":[{"name":"S001","skipped":false}]}`.
Limit output with `--sheet` (repeatable) and `--rows 1-40` (also `10-`, `-40`, `12`); a full
dump of a large workbook is large. With `--rows` the record carries
`"rows": {"from": 1, "to": 40}` and `cells` holds only those rows; `last_row` / `last_col`
still describe the whole sheet.

### 6.6 Rule trial — `chozu try`

Evaluates **one rule** on every sheet with the real extraction engine, without editing the
TOML. The result equals what the same rule yields once written into the config.

```
chozu try book.xlsx SPEC --toml chozu.toml \
    --rule '{ mark = "外径$", at = [0, 2], name = "od" }' --replace od --format json
```

`--rule` takes the same inline table as the TOML (`name` optional; all rule keys of §3.2
allowed). `--mark REGEX --at 0,2 [--mode M] [--occ N]` is an equivalent shorthand.

| Invocation | The rule is evaluated |
|---|---|
| no profile | alone, over the whole sheet (no sections) |
| profile | appended to section `--section` (index or name; default 0), next to the existing rules |
| profile + `--replace NAME` | in place of the existing rule `NAME`; result is compared with it |

Give the profile whenever the rule is meant for that config: section ranges limit the
search, and an open range (`"F"`) stops at other rules' landmark rows.

```jsonc
{"schema":1,"kind":"try_result","source":"book.xlsx","profile":"SPEC","section":"1.部品",
 "rule":{"name":"od","pattern":"外径$","mode":"text","offsets":[0,2],"occurrence":1},
 "result":{"sheets":412,"hits":410,"filled":408,
           "candidates":{"zero":2,"one":405,"many":5,"max":2},
           "distinct_values":37,"top_values":[{"value":"12","count":40}]},
 "replaces":{"name":"od","pattern":"外径","mode":"text","offsets":[0,2],"occurrence":1},
 "before":{"sheets":412,"hits":412,"filled":412,"candidates":{…},"distinct_values":41,"top_values":[…]},
 "changes":{"gained":0,"lost":4,"changed":22,"same":386},
 "sheets":[{"sheet":"S031","status":"no_mark","candidate_count":0,"candidates":[],
            "chosen":null,"target_cells":[],"value":null,
            "before":"12±0.1","change":"lost"}],
 "sheets_listed":"notable","sheets_truncated":false}
```

- `status`: `ok` (value obtained) · `no_mark` (landmark matched nothing → fix `mark`) ·
  `no_value` (landmark matched, no value → fix `at`/`occ`, or the cell is blank).
- `replaces` / `before` / `changes` / per-sheet `before`, `change` appear only with `--replace`.
  `changes`: `gained` (was empty, now a value) · `lost` (had a value, now none) ·
  `changed` (both have a value, different) · `same`.
  **`changed` is not automatically good or bad** — inspect the sheets: a fix for a
  prefix-shadowing rule shows up as `changed`.
- `sheets` lists only notable sheets by default (status ≠ ok, 2+ candidates, or change ≠ same),
  capped by `--limit` (default 50). `--all-sheets` lists every sheet.
- `candidates` per sheet is capped at 5; `candidate_count` is exact.

### 6.7 NG diff — `chozu diff`

Compares two NG reports produced from the **same input**. chozu cannot verify that; if the
inputs differ the diff describes the data, not the config change.
Both files must be NG reports: a row whose 4th column is not one of
`NG1 NG2 NG11 NG12 UNUSED` is an error (exit 1), so passing the main CSV by mistake fails
instead of reporting every NG as fixed.

```jsonc
{"schema":1,"kind":"ng_diff",
 "old":{"path":"a_ng.csv","config":"… sha256:aaa","total":{"required":37,"optional":5,"unused":120}},
 "new":{"path":"b_ng.csv","config":"… sha256:bbb","total":{"required":15,"optional":5,"unused":98}},
 "same_config": false, "source_note": null,
 "regressions":{"required":2,"optional":0,"unused":0},
 "fixes":{"required":24,"optional":0,"unused":22},
 "common": 138,
 "by_item":[{"name":"width","regressions":2,"fixes":0,"net":2},
            {"name":"od","regressions":0,"fixes":22,"net":-22}],
 "regression_records":[{"sheet":"S377","section":"1.部品","name":"width","ng_type":"NG1","pattern":"幅$"}],
 "fix_records":[…], "truncated": false}
```

- Identity of a record is `(sheet, section, name, ng_type, pattern)`. Consequences:
  changing a rule's `mark` turns every NG it still has into one fix + one regression
  (the pattern differs); NG1 → NG2 on the same item is one fix + one regression.
  **Read `by_item[].net`** for the per-item change; `net > 0` is a real worsening.
- When both files have the `source file` column (`--merge`), `source` is part of the identity
  and appears in the records. `source_note` is `null`, or `"missing_column"` (only one side has
  it: same-named sheets of different files are collapsed into one record; re-run the old side
  with this version), or `"no_common_file"` (no file with NG is on both sides, e.g. renamed
  files: every NG shows up as a fix or a regression).
- `by_item` is sorted worst first. UNUSED is not an item and is excluded from it.
- `same_config`: `true` (same digest — the diff then reflects input differences),
  `false`, or `null` when either file lacks the provenance line.
- `regression_records` / `fix_records` are capped at `--limit` (default 200) each; the
  counts in `regressions` / `fixes` are always exact. `--all` removes the cap.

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
| `WorkbookResult` | `profile, header_rows, rows, ngs, sheets_skipped, ng_sheets, elapsed_sec, coverage, stats, notice_sheets, skipped_sheets, outside_limits` + `sheets_done` |
| `RunResult` | `csv_path, ng_path, sheets_done, sheets_skipped, ng_count, elapsed_sec, ng_sheets, ngs, coverage, stats, profile, notice_sheets, skipped_sheets, outside_limits` |
| `BatchResult` | `succeeded, failed, merged_csv, merged_ng, outputs` (`outputs[input_path] = (csv, ng_csv)`; empty with `merge`) |
| `NgRecord` | `sheet, section, name, ng_type, pattern, required` |
| `Coverage` | `sheets_total, sheets_clean, req_total, req_filled, opt_total, opt_filled, unused, conditions` + `clean_rate()`, `fill_rate(include_optional=False)` |
| `ConfigStamp` | `path, mtime, digest, size` + `oneline()`, `ConfigStamp.of(path)` |

`rows[i][0]` is the sheet name (with `--merge`: `[0]`=file, `[1]`=sheet).
`header_rows` is `(section-name row, column-name row)`; **only the column row is written to CSV**.

### Analysis

```python
summarize_ngs(ngs) -> NgSummary          # .type_counts() .top_items(n) .top_sheets(n) .top_unused(n)
NgFilter(ng_types=None, section=None, required=None, sheet_contains=None).apply(ngs)
load_ng_csv(path, strict=False) -> list[NgRecord]   # strict=True: reject rows that are not NG records
diff_ngs(old, new) -> NgDiff             # .regressions .fixes .common_count .source_note
                                         # NgRecord.source is "" unless the result was merged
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
recs = preview.collect_traces(xlsx, profile, toml, which="ng", sheets=None, suggest=False)
# which: "all" | "ng" | "unused" | "ng_unused" | "notices" | [sheet names]
trace_json.write_traces("trace.jsonl", recs, jsonl=True, indent=False)
trace_json.sheet_to_dict(sheet_trace, profile, source=None,
                         suggestions=None, header_suggestions=None) -> dict
trace_json.dumps(obj, indent=False) -> str      # ensure_ascii=False, compact
trace_json.print_json(obj, indent=False)        # stdout, UTF-8 regardless of locale

from chozu.check import check_messages, check_report
check_messages(toml) -> list[Message]           # each unpacks as (level, where, text);
                                                # also .code, .fixes, .rule
check_report(toml)   -> dict                    # same as --format json
```

### Agent-facing commands as functions

Each returns the same dict the CLI prints with `--format json`. None writes a file.

```python
from chozu import summary, dump, trial, ngdiff, guide
summary.from_run(source_path, run_result) -> dict          # §6.4, from run_extraction
summary.from_batch(batch_result) -> dict                   # §6.4, from run_batch
dump.iter_dump(xlsx, profile=None, sheets=None, rows=None,
               normalize=None, formats=False) -> Iterator[dict]   # §6.5, one per sheet
dump.list_sheets(xlsx, profile=None) -> dict
trial.run_trial(xlsx, trial.build_rule({"mark": "外径$", "at": [0, 2]}),
                profile=None, section=None, replace=None,
                sheets=None, limit=50) -> dict              # §6.6 (limit=None → all sheets)
ngdiff.compare(old_ng_csv, new_ng_csv, limit=200) -> dict  # §6.7
guide.text() -> str                                        # this document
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
1. Run: chozu preview <xlsx> <PROFILE> --sheet <S> --format jsonl -o t.jsonl
   (add --suggest for near-miss candidates; they are estimates)
2. Locate the rule by "name" in t.jsonl.

   candidate_count == 0
     → landmark never matched.
       a. Is the rule's section "detected": false?    → the header text on this sheet
                                                        differs: add the variant to
                                                        section_headers (§3.4)
       b. Compare "pattern" against the actual cell text → 表記ゆれ: spaces,
          full/half width, kana, brackets, trailing colon. Get the real string from
          `chozu dump <xlsx> <PROFILE> --sheet <S>` ("text" is what the regex sees),
          or from the "unused" entries nearby
       c. Check the semantic traps in §3.3
     → DO NOT touch `at`.

   candidate_count >= 1, ng == "NG2"
     → landmark fine, value not read.
       a. Wrong `at` offset — compare "chosen" (landmark) with where the value
          actually sits (`chozu dump` gives the coordinates of both)
       b. Value legitimately blank → set allow_empty = true
       c. Wrong occurrence — see candidate list; use occ=N or occ=-1

   ng == null but value wrong
     → occ picked the wrong candidate (check candidates[]), or
       cleanup/value_replacements altered it (compare raw_value vs value)

   rule required but never enforced
     → inspect "conditions": trigger_missing==true means the TRIGGER rule is NG.
       Fix the trigger, not this rule.
```

Before writing the corrected rule into the TOML, confirm it across all sheets:

```
chozu try <xlsx> <PROFILE> --rule '{ mark = "...", at = [...], name = "<name>" }' \
      --replace <name> --format json
→ changes.lost == 0, and every "changed" sheet is a change you intended
```

A rule that fixes one sheet and loses ten is the normal failure mode of regex edits.

**`coverage` of 1.00 does not mean nothing was missed.** Coverage only measures rules
that exist. A field with no rule at all is invisible to it and surfaces only as `UNUSED`.
Always check `UNUSED` and `RunStats` before declaring a config complete.

For "we are missing fields we didn't notice":
`stats.unused_spots` in the extract result (§6.4; API: `RunStats.top_unused_spots()`) →
recurring UNUSED at the same cell position ⇒ an uncaptured field. Add a rule, or
`ignore_words`, or an `output=false` consume-only rule.

---

## 9. CONFIG GENERATION LOOP

**Before step 0, ask the human how much real data you may see.** Until answered, do not open
workbooks or run commands that print cell values (`dump`, `try`, `extract`, `preview`, `init`).
Options to offer: (a) real workbooks are fine; (b) only a copy whose values are replaced with
made-up ones; (c) no AI. `chozu report` without `--rules` prints no cell values, sheet names or
file names. Treat every output file (CSV, NG report, preview HTML, trace) and `ignore_words` in the
TOML as real data: never paste them into issues, public repositories or web searches, and keep
quoted values in decision cards to the minimum needed.

```
0. chozu dump <xlsx> --list                        # sheet names
   chozu dump <xlsx> --sheet <S> [--formats]       # what chozu sees on a representative sheet
1. chozu init <xlsx> -o chozu.toml                 # optional draft (uses inference)
2. chozu check chozu.toml --format json            # structural validity + lint
   → for each message: branch on "code", apply one of "fixes" (or edit by hand using
     "rule".origin/name/mark); repeat until errors == 0 and no warning is left unexamined
3. chozu extract <xlsx> <P> --out-dir run1 --format json --fail-on ng
   → exit 0: no required NG. exit 3: read the JSON:
     stats.attention.dead        → rules that never match          (fix mark / section)
     stats.attention.ambiguous   → rules with several candidates   (anchor mark with $, or occ)
     stats.unused_spots          → fields with no rule             (add rule / ignore_words)
     stats.outlier_sheets        → another layout mixed in         (separate profile, or accept)
     ng.worst_sheets             → which sheets to trace
4. chozu preview <xlsx> <P> --sheet <S> --format jsonl -o t.jsonl [--suggest]
   → apply §8 to each rule with ng != null, and check each rule with notices
     (in HTML: purple corner triangle; usually a rule pointing at the wrong cell)
5. chozu try <xlsx> <P> --rule '{…}' --replace <name> --format json
   → adopt the rule only if changes.lost == 0 and "changed" is intended
6. edit the TOML → step 2 → chozu extract … --out-dir run2 --format json
7. chozu diff run1/output_<P>_ng.csv run2/output_<P>_ng.csv --format json --fail-on regression
   → exit 3 / by_item[].net > 0: the edit broke something; go to 4 for those sheets
   → else run2 becomes the new baseline; repeat from 3 until done
```

Stop conditions: `totals.ng_required == 0`, no `dead` rules, every `ambiguous` rule and
every high-count `unused_spots` entry examined and either fixed or deliberately accepted.
Remaining required NG that is **true** (the form really lacks the value) is a correct
result — do not loosen a rule to make it disappear. Use `required = false`,
`allow_empty = true` or a `when` condition only when that reflects the form's actual rules.

**Deliverable to the human.** A config is not finished when NG reaches zero. Hand over:

1. **Source table** — for each sheet and field: the value and its source cell, **copied
   verbatim** from the trace (`rules[].value`, `chosen`, `target_cells`). Do not tidy it:
   keep tabs, full-width spaces, `NG2`. Show invisible characters (`\t`, `\u3000`) or use
   `repr`. A tidied table hides exactly what the human needs to judge.
2. **Decision cards** — the meaning decisions the samples cannot settle. At most ~5, most
   impactful first. Typical: which fields are required (and under which `when`), whether
   blank is valid (`allow_empty`), the maximum length of repeated lists (`range` end),
   whether to normalize here or downstream, which UNUSED groups to silence. Ask about
   UNUSED by **group** (title, symbols, notes), not cell by cell; the trace's `unused[].shape`
   and the run JSON's `ng.unused_by_shape` give a first split by characters. **Offer only options chozu
   can do** (one rule = one column; no splitting a list into several columns, no value
   conversion). Something chozu cannot do goes in a separate "feature request" note, not
   in a card. Sheet selection is by `skip_sheets` (exact names) only: "only sheets whose
   name starts with 仕様" becomes `skip_sheets` listing today's other sheets. A sheet added
   later that should be skipped is then read and shows up as NG/UNUSED (noticed, not
   silent); say so to the human. Each card:

   ```
   Q1. <question>
   Facts:     仕様_B202 C6 is blank; the form has no 追加試験 row on 標準 sheets
   Assumed:   追加試験 required only when 品種 = 特殊 (in the config now)
   Options:   A) as assumed → NG2 on 仕様_B202 only
              B) always optional → no NG; blanks go unnoticed
              C) always required → NG1 on 仕様_A101, 仕様_A102 as well
   Recommend: A
   Answer:    "all recommended" or "Q1=B"
   ```

3. Until answered, proceed on the assumption, and record it in **both** places: a comment
   on the rule in the TOML (`# assumed: …, see Q1`) and the card.
4. **UNUSED stays reported by default.** Do not add `ignore_words` or consume-only
   (`output = false`) rules to make UNUSED go away on your own: UNUSED is how a missed
   field is noticed. Silence only the groups the human calls noise in their answer.

Step 2 is cheap and catches: unknown keys, bad offsets, duplicate `name`
(**ERROR when referenced by a `when`**, since the trigger becomes ambiguous),
undefined condition references, condition cycles, regex traps, prefix-shadowing marks.

`chozu init` and `--suggest` use inference; everything else is deterministic. Treat
their output as a draft to verify (steps 2–5), never as a result. What the `init`
draft does: whitespace inside a label becomes `\s*` (`'品\s*番'`); headers with stray spaces
are written without them, with `header_match = "ignore_space"`; labels that are only symbols
(`★`, `?`, `- - -`) or look like values (`P-01`) are kept as **commented-out** rules marked
"low priority" — uncomment one only if it is a real label (`φ` is not demoted). It still
guesses the value cell (right, else below): check each rule in the preview. Field names, and so
the CSV columns, come from the label with whitespace removed (`品  番` → `品番`; one space is kept
between ASCII words) and a trailing colon dropped, cut at 30 characters. A repeated label gets
`_2`, `_3`; labels that are only symbols or look like values get `field_NN`. `@tag` names are used
as written. A wrong guess also gives a wrong column name, so rename where the label is not the field.

Strings are never parsed as dates: `mode = "date"` on a cell holding `２０２6／4／3` (mixed full/half-width, as written in the sample)
outputs it as written, with no notice. Normalizing such values is for the next stage.

---

## 10. GOTCHAS

- Duplicate `name` across rules loads (`check`: WARN), but the CSV columns become
  indistinguishable, and a `when.rule` pointing at it is a `check` ERROR. Use distinct `name`s,
  and `column` to control the header.
- `occ = 0` is rejected. Negative = from the end.
- `matches` is `re.match` (prefix), **not** `fullmatch` or `search`. Start with `.*`
  when you mean "contains" (`'.*X'`). For "does not contain X", prefer `none_of` over
  `'(?!.*X)'`.
- Adding a `when` condition that no rule references → WARNING (dead config).
- Config not found / malformed → `ProfileError` with guidance, not a traceback
  (and `{"kind":"error"}` on stdout when `--format json` was given).
- `extract` exits 0 even when NG exists. Use `--fail-on ng`, or read `totals` in the
  result JSON. Do not infer success from the exit code alone.
- `mark` is a **prefix** match: `外径` also matches `外径公差`. When both labels exist in a
  section, the shorter one silently takes the other's value on sheets where it comes first.
  `check` reports this as `mark-prefix-shadow`; anchor with `$`.
- The config's SHA-256 digest is stamped into the log, ng.csv line 1, preview HTML and
  trace JSON. **If a change appears to have no effect, compare digests** — the usual
  cause is editing a different file than the one being run.
- Locale files: dropping `<code>.toml` into `chozu/i18n/locales/` adds a UI language at
  startup; missing keys fall back to Japanese; `[meta] language_name` sets the display name.
  Messages are translated separately in `chozu/i18n/messages/<code>.toml`, keyed by the
  Japanese source text (`[[m]] ja = "..." text = "..."`); an untranslated message is
  shown in Japanese.
- **Easy to miss — notices are not NG; check the run JSON / preview / trace:**
  value notices (§6.4: non-date numbers converted by `mode = "date"`, unconvertible values
  emptied, formats not reproduced or reproduced in part by `mode = "format"`, format loss in
  `.xls` / `.ods`) are not NG: look for them in the run JSON, the trace, or
  the preview HTML (purple corner triangle; `--notices` selects those sheets). By design, hidden sheets are processed like any other (use `skip_sheets`).
- **Used range limit.** A sheet whose used range exceeds 100,000,000 cells
  (`core.MAX_SHEET_CELLS`) is refused with `SheetError` naming the sheet. The usual cause is
  one stray cell at the far right and one at the far bottom (`A1:XFD1048576`). Fix the
  workbook or add the sheet to `skip_sheets`. A single far cell (a tall or a wide range) is
  still read. `max_row` / `max_col` do not help here: calamine allocates the whole used
  range when the sheet is opened, before any limit is applied.
- **Every sheet is a record**, including hidden sheets and chart sheets (a chart sheet has
  no cells, so it yields a row of NG1). List them in `skip_sheets`.
- **Cell texts that look like chozu's own markers.** A cell whose text is `None`, `none`,
  `NULL` or blank counts as empty (→ NG2/NG12). A cell that really contains `NG1` or `NG2`
  is output as that text and is indistinguishable from the placeholder in the main CSV —
  use the NG report, or `--no-ng-in-csv`, when such values can occur.
- **`mode = "date"` on a plain number still converts it**, but reports it
  (`1234567` → `5280-02-15` with notice `date-from-number`); TRUE/FALSE and numbers that
  cannot be dates become empty (`date-bool`, `date-unconvertible`). See the value-notice
  table in §6.4. A `date-from-number` notice usually means the rule points at the wrong cell.
- **Invisible characters in labels** (zero-width space U+200B etc.) are not removed by
  normalization, so `'品番'` does not match `品<U+200B>番`. `chozu dump` shows the text
  as matched; write `'品.?番'` or fix the sheet.
- A user-written regex with nested repetition (`(a+)+$`) can take unbounded time on a
  long cell; chozu does not time-limit `mark`, `matches` or `value_replacements`.
