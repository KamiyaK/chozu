# Request template: asking an AI to draft a chozu config

Fill in "Write here" below and give it to the AI together with sample workbooks.
**If your forms contain values that must not leave the company, use samples with the values replaced.**
Check first that your company allows using AI for this.

## Write here
Only the two [Required] lines are needed. Leave [Optional] lines blank and the AI will decide.
- [Required] What kind of form is it: (e.g. a product specification; one product per sheet)
- [Required] Sample files: (e.g. sample1.xlsx, sample2.xlsx)
- [Optional] Which sheets should be read: (blank = all of them. E.g. not the cover and index / only sheets whose name starts with "SPEC")
- [Optional] Name for the config: (e.g. SPEC; it also becomes part of the output file names)
- [Optional] A new config, or fixing an existing one: (blank = new. E.g. fix spec.toml)
- [Optional] Fields to extract: (blank = the AI picks. E.g. part number, width, length, inspection date)
- [Optional] Fields that must not be empty: (e.g. part number and inspection date; sheets where they are empty are reported as NG)
- [Optional] What the extracted values are for: (e.g. totals in Excel; full-width/half-width differences are cleaned up later)

## Request to the AI
1. First run `chozu agent-guide` and follow it (especially the workflow section).
2. Before drafting, list the sheets with `chozu dump --list`, then look through
   the sheets to be read with `chozu dump`, so that fields present on only some
   sheets are not missed. If there are many sheets, pick representative ones.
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
   - A source-cell table (the output of `chozu preview … --format sources`, as is;
     do not copy it by hand)
   - A summary of the run (number of sheets; counts of NG, UNUSED and value notices;
     whether any rule never matched or had several candidates)
   - Where the preview HTML was saved
