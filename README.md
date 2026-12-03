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
- `Report_ID` in column B (the template leaves that header blank; the instructions name it), e.g. `EF_20250107_1849`: fire initials, the date, then the time on a 24-hour clock. If two updates were posted in the same minute, the later one gets `_2`.
- rows numbered `001` (oldest) to `211` (newest), in chronological order as the instructions require
- new columns (Rule 4) for sections the template has no column for, such as School_Closures, Forest_Closures and Do_Not_Drink_Order. They are on the main sheet, to the right of the template's last column (PDF_Page_Count).
- a `Sources` sheet with each row's index-page title (`Update as of …`), Report_ID, PDF name and source URL
- `<incident>_pdfs/`: one PDF per report, named the way the existing workbook names them. A second report posted in the same minute gets `_part2`.
- `NEW_COLUMNS_<incident>.txt`: a note for your supervisor listing every new column: its column letter, how many reports use it, the first and last report, and the section title(s) on the pages. Rule 4 says to inform the supervisor about new columns. A heading that no column covers gets its own column, named from the section title (e.g. `Utility_Restoration`).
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
- `CONTENT_HEADINGS`: headings that belong in an existing column (Rule 4 adds a column only when nothing fits). The heading text is copied into the cell too, e.g. *State & Local Road Closures* → `Road_Closure_Sources`, and the sub-headings of the *Do Not Drink Order* notice → `Do_Not_Drink_Order`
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
