# Request template: asking an AI to draft a chozu config

Fill in "Fill in here" below and give it to the AI together with sample workbooks.
**If your forms contain confidential values, use samples with the values replaced.**

## Fill in here
- Kind of form: (e.g. product specification; one sheet = one product)
- Sample files: (e.g. sample1.xlsx, sample2.xlsx)
- Target sheets: (e.g. all sheets; list any to skip, such as a cover or index sheet)
- Config name (profile name): (e.g. SPEC; also used in output file names. Leave it to the AI if unsure)
- New config or fix an existing one: (e.g. new / fix the existing spec.toml)
- Fields to extract: (e.g. part number, width, length, inspection date; or "up to you")
- Fields that must always be filled: (fields that should be NG when empty)
- What the output is for: (e.g. totals in Excel; width/unit/notation variants are cleaned up later)

## Request to the AI
1. First run `chozu agent-guide` and follow it (especially the workflow section).
2. Before drafting, look at **every sheet** with `chozu dump`,
   so that fields present on only some sheets are not missed.
3. Draft with `chozu init` and bring `chozu check` to zero errors.
   Do not force warnings away; explain the ones you keep.
4. Run against the samples and confirm where each value comes from in the trace
   (`chozu preview --format jsonl`). Check NG, UNUSED and value notices too.
   Also produce the preview HTML for people to look at.
5. Do not decide what the samples cannot settle; put it in "decision cards".
   - Offer only options chozu can do; list what it cannot do separately as feature requests
   - Keep UNUSED reported, and ask per group whether it is noise
6. Return:
   - The config TOML (mark assumptions with `# assumed:` comments)
   - The decision cards (a list of questions)
   - A source-cell table (sheet, field, value, source cell; copied as the trace shows,
     with tabs and full-width spaces written visibly as `\t` `\u3000`)
   - A summary of the run (number of sheets; counts of NG, UNUSED and value notices;
     whether any rule never matched or had several candidates)
