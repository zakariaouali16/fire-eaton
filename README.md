# fire_bot — CAL FIRE incident-update scraper and checker

Opens every status update for a CAL FIRE incident in Chrome. It can then:

- **fill**: build the compiled spreadsheet (79 template columns, a PDF of each report, and its page count)
- **check**: compare an existing spreadsheet with the live website and list every cell that differs

## Setup (once)

```bash
pip install -r requirements.txt
```

You also need Google Chrome installed. Selenium 4 downloads a matching chromedriver automatically.

## Fill the spreadsheet

```bash
python fire_bot.py fill --incident eaton -o eaton_fire_compiled.xlsx
python fire_bot.py fill --incident palisades -o palisades_fire_compiled.xlsx
```

What you get:

- **the professor's template, filled in.** If `Eaton_fire_compiled_template (blank).xlsx` is in the folder, the bot fills a copy of it, so the first sheet has exactly the template's 70 columns, header colours, column widths and cell formats. Use `--template X.xlsx` to pick a different template file.
- column B as in the template: blank header, with the update title from the index page in each row, e.g. `Update as of August 6, 2026 at 10:47 AM`
- rows numbered `001` (oldest) to `211` (newest)
- an `Extra_Sections` sheet for sections the template has no column for, such as School_Closures, Forest_Closures and Do_Not_Drink_Order. Its rows line up with the main sheet by `Report_Sequence`.
- a `Sources` sheet with each row's title, `Report_ID` (e.g. `EF_20250107_1849`: fire initials, date, 24-hour time; `_2` for a second post in the same minute), PDF name and source URL
- `<incident>_pdfs/`: one PDF per report, named the way the existing workbook names them. A second report posted in the same minute gets `_part2`.
- `NEW_COLUMNS_README_<incident>.md`: written only if a page has a heading that no column covers. That heading gets its own column on the `Extra_Sections` sheet, named from the section title (e.g. `Utility_Restoration`). The instructions say to tell your supervisor about any new columns, and this file lists them for you.
- `verify_report_<incident>.xlsx`: the automatic PDF check (see below).

If the workbook is open in Excel when the bot saves, it saves a copy with a timestamp in the name instead of failing.

Try `--limit 5 --no-pdf` first for a quick test run.

## Check an existing spreadsheet

```bash
python fire_bot.py check --incident eaton --workbook eaton_fire_compiled.xlsx
```

This writes `check_report_eaton.xlsx` with three sheets:

| Sheet | Contents |
|---|---|
| Summary | Row counts and how many cells differ in each column |
| Differences | Each mismatched cell: workbook value, website value and source URL |
| Missing | Reports that are on the site but not in the workbook (or the other way round), plus duplicate rows |

Rows are matched by `PDF_File_Name`, so the row order in the workbook doesn't matter. Spacing and line breaks are ignored when comparing. Add `--no-pdf` to skip page counts and finish faster.

## Verify against the PDFs

```bash
python fire_bot.py verify --incident eaton --workbook eaton_fire_compiled.xlsx
```

Runs offline (no browser) on the PDFs in `<incident>_pdfs/`. `fill` runs it automatically at the end unless you pass `--no-pdf` or `--no-verify`. It writes `verify_report_<incident>.xlsx` and checks that:

- every line of every filled cell appears in that report's PDF
- every empty Incident Facts field (injuries, fatalities, containment…) is also empty in the PDF
- `PDF_Page_Count` matches the PDF
- all PDF text, apart from headings and field labels, appears somewhere in the row

## Options

| Option | Meaning |
|---|---|
| `--incident` | `eaton`, `palisades`, or any CAL FIRE `.../updates` URL |
| `--newest-first` | Number row 001 as the newest report. The default, 001 = oldest, matches the methods memo |
| `--template X.xlsx` | Fill this template file (default: `Eaton_fire_compiled_template (blank).xlsx` if present) |
| `--no-verify` | Skip the automatic PDF check after `fill` |
| `--limit N` | Only process the first N reports on the index |
| `--no-pdf` | Skip printing PDFs |
| `--delay S` | Pause between pages, in seconds (default 0.5) |
| `--show-browser` | Show the Chrome window instead of running headless. **Needed for fire.ca.gov**, which blocks headless Chrome ("Access Denied") |

## Changing where text goes

All the routing is in the dictionaries at the top of `fire_bot.py`:

- `FACT_LABELS`: Incident Facts / Assigned Resources labels → column
- `HEADING_ALIASES`: section headings (with alternate wordings) → column
- `INLINE_LABELS`: bold labels (the label itself is the column name, so only the text after it is copied) at the start of a paragraph, such as *Small Animals:*, *Westside Location*, *OPEN TO RESIDENTS ONLY!* or *Missing Persons Hotline:* → column
- `LINE_RULES`: paragraphs matched by pattern. For example, curfew lines inside the evacuation sections go to `Curfew_Order`.

If a new heading shows up in `NEW_COLUMNS_README_*.md`, add it as an alias and run the bot again.

## Quality checks

Before writing, the bot checks:

- sequence numbers run from 001 with no gaps
- no column header is blank
- every Report_ID matches its date and time and is unique
- every row has a name, date, time and containment value
- no cell holds N/A, None or Unknown. Rule 3 says leave the cell blank instead. A value the page itself shows, such as 0%, is kept.

If the sequence, header or Report_ID check fails, it stops without overwriting the workbook.

For the instructions' required final check, run `check` mode after `fill`. It compares every report with the website, which covers the 5–10 random spot checks and more.
