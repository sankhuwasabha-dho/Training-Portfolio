# Sankhuwasabha Training Portfolio

Training registration and public portfolio for Health Office Sankhuwasabha.
Health workers register through a form; approved entries appear on a public
portfolio page. The records live in a Google Sheet, backed by Apps Script.

## Layout

The four files at the repo root are the deployed application — GitHub Pages
serves `index.html` from here, so **don't move them into a subfolder.**

```
index.html   Public portfolio page (the site GitHub Pages serves)
form.html    Registration form
Code.gs      Apps Script backend (Google Sheet: submission_pending / submission_approved)
logo.png     Health Office logo

data/        Everything spreadsheet-side. Git-ignored — see "Data and privacy".
```

### `data/`

| Folder | What's in it |
|---|---|
| `portfolio/` | **`SANKHUWASABHA TRAINING  PORTFOLIO.xlsx`** — the working master. Its `Submissions` tab mirrors the Google Sheet's `submission_approved` and uses the same 38 columns as `COLUMNS` in `Code.gs`. |
| `sources/` | Raw inputs that records were built from — attendance sheets, the compiled master list, the historical CSV, the registration form PDF. |
| `imports/` | For each import: the rows that were added (`.tsv`, in `submission_approved` column order) plus a report of the mapping decisions. |
| `backups/` | Dated copies of the portfolio taken before an import. |

## How the Google Sheet is structured

`Code.gs` keeps two tabs. A submission lands in `submission_pending`; flipping
its `status` cell to `Approved` fires `onEdit`, which moves the row to
`submission_approved` and deletes it from pending. `index.html` reads only
`submission_approved`.

Importers in `Code.gs`, each documented above its function:

| Function | Use |
|---|---|
| `importPreparedRows` | Loads a TSV from `data/imports/` that is already in the sheet's own 38-column schema. Safe to re-run — dedupes on name + training + fiscal year + ward, and refuses a tab whose header doesn't match. This is the one to use for attendance imports. |
| `importMasterList` | One-off smart merge of the compiled master list XLSX. |
| `importHistoricalCsv` | One-off load of the historical CSV. |
| `migrateOnce` | One-off migration from the old single `Submissions` tab. |

### Getting prepared rows into the Sheet

The workbook under `data/portfolio/` and the live Google Sheet are **separate** —
rows added to the workbook do not appear on the site until they are also in the
Sheet. To load them:

1. Google Sheet → *File → Import → Upload* the `.tsv`, location
   **Insert new sheet(s)**, separator **Tab**.
2. Rename the new tab to exactly `RowsImport`.
3. *Extensions → Apps Script* → run `importPreparedRows`. A popup reports
   added/skipped counts.
4. Delete the `RowsImport` tab.

## Imports done so far

| Import | Rows | Marked as (`submitted_at`) |
|---|---|---|
| Historical CSV | 827 | `Historical Import` |
| Compiled master list | 912 | `Master List Import` |
| FY 2082/83 attendance sheets | 280 | `Attendance Import 2082/83` |
| Form submissions | 10 | timestamp |

Total: **2,029 records.** The `submitted_at` value is what tells one batch from
another, so keep using a distinct label for each new import.

### FY 2082/83 attendance import

Source: `data/sources/Training Attendance Format 2082-83 FORMAT.xlsx`, one tab
per training. Nepali names, palikas, health facilities and posts were romanised
into the spellings the portfolio already uses; `name_nepali` keeps the original
Devanagari. Details and the anomalies worth reviewing are in
`data/imports/2082-83-attendance/import_report_2082_83.txt`.

Note the `fiscal_year` column (J) is a formula deriving FY from the start date,
handling both BS (`2082/10/03`) and AD (`2026-06-22`) dates. Anything written to
that sheet by a tool other than Excel should preserve it.

## Data and privacy

`data/` is git-ignored on purpose. Those files carry names, phone numbers,
emails, citizenship and PIS numbers for roughly two thousand health workers, and
this repository is on GitHub. Keep participant data out of commits.
