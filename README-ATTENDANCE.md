# Staff Attendance – fixed Apps Script

## What was wrong

- `NOV26` had 31 day blocks: an extra 31-10-2026 block at the start. Every date was one day behind the real punch day, and the last block (1 Dec data) stayed inside November.
- `DEC26` had only 30 blocks, so 31 December was missing. Its red “Sunday” blocks were on 5, 12, 19 and 26 December – all wrong days.
- The red Sunday blocks were left over from an old template and did not match the real calendar. Sundays were not calculated from the month being edited.
- Consolidated **Late** only summed the daily Late column. It ignored `L1` and `L2`.
- The download produced a separate simplified matrix instead of the real Google Sheet tab.

## Files to install

Copy these four files into the Apps Script project of the attendance spreadsheet:

| Local file | Apps Script type | Name in editor |
|---|---|---|
| `apps-script/MonthSheet.gs` | Script | `MonthSheet` |
| `apps-script/MergeAttendance.gs` | Script | `MergeAttendance` |
| `apps-script/WebUpload.gs` | Script | `WebUpload` |
| `apps-script/Upload.html` | HTML | `Upload` |

Steps:

1. Open the attendance Google Sheet.
2. **Extensions → Apps Script**.
3. Create the three script files and the HTML file with the names above. Paste the matching local file content.
4. Save, then reload the Google Sheet.
5. The **Attendance** menu appears.

> If the project already has these files, replace their content. Keep only one copy of each function.

## First run – repair the existing book

1. Click **Attendance → Repair all month sheets (dates / Sundays / Late total)**.
2. Confirm **Yes**.
3. Read the result box:
   - `NOV26: rebuilt, … overflow row(s)`
   - `DEC26: rebuilt`
   - other months: `rebuilt` or `already correct`
4. Check the tabs:
   - `NOV26` → 30 blocks, 1 Nov … 30 Nov. Sundays 1, 8, 15, 22, 29 are fully red.
   - `DEC26` → 31 blocks, 1 Dec … 31 Dec. Sundays 6, 13, 20, 27 are fully red.
   - The old 31st November block (1 Dec punches) is moved to `DEC26` 1 December.
5. A new tab **Repair_Overflow** keeps a safety copy of every moved overflow row.

The repair keeps staff columns A–F and every In / Out punch. It rebuilds only the day columns, formulas, Sunday colour and consolidated totals.

## Consolidated Late

`Consolidated Late = SUM(daily Late) + SUM(daily L1) + SUM(daily L2)`

This is controlled by `MONTH_LAYOUT.LATE_TOTAL_MODE` in `MonthSheet.gs`:

- `LATE_PLUS_L1_L2` – default, as requested
- `L1_L2_ONLY`
- `LATE_ONLY` – old behaviour

## Merge a generated matrix

1. Import the matrix `.xlsx` into the spreadsheet (**File → Import → Insert new sheet(s)**).
2. **Attendance → Merge matrix into month sheet**.
3. The target month is repaired automatically before writing.
4. Only empty In / Out cells are filled. Existing punches are never overwritten in `FILL_BLANKS` mode.

Use **Preview only (no changes)** first if you want to see what would change. If it says the month needs repair, run **Repair all month sheets** once.

The imported matrix tab is detected by its A1 / A2 title and is **not** treated as a month tab, even if its name looks like `NOV'26`.

## Download the matrix as Excel

- **Attendance → Download this month (Excel)**
- **Attendance → Download all months (Excel)**

The script copies the actual Google Sheet tab(s) into a temporary spreadsheet and exports that as `.xlsx`. Formulas, colours, borders, merged date headers and column widths are preserved – it is not a separate simplified format.

## Web upload (optional)

1. In Apps Script: **Deploy → New deployment → Web app**.
2. Execute as **Me**; choose who may access it.
3. Open the web app URL.
4. Paste the ALOG text (or load the `.txt` / `.tsv` file).
5. Enter the secret from `WEB.SECRET` (default `tec`; change it in `WebUpload.gs` and use the same value on the page).
6. Keep **Preview only** ticked for the first run, then untick it and upload.

ALOG rows are split by their real `YYYY-MM-DD` date, so a file covering 1 Nov – 31 Dec writes each day to the correct month tab.

If the script is stand-alone, set `WEB.SHEET_ID` in `WebUpload.gs` to the spreadsheet ID. When opened from the sheet, leave it empty.

## Menu reference

| Menu item | Purpose |
|---|---|
| Merge matrix into month sheet | Repair target month, then fill empty In / Out from the imported matrix |
| Preview only (no changes) | Show what the merge would fill |
| Repair all month sheets | Fix dates, day count, Sundays, L1/L2 and consolidated totals |
| Create next month sheet | Copy the staff list into a new month tab |
| Sundays red + fix dates (this sheet) | Repair only the active month tab |
| Download this month (Excel) | Export the active month tab as `.xlsx` |
| Download all months (Excel) | Export every month tab into one `.xlsx` |
| Auto-create month every day (install) | Daily trigger that creates the new month tab when needed |

## Notes

- Dates are written at **12:00 noon** so a timezone conversion cannot move them one day back.
- Sundays are calculated with the real calendar, so the code works for every month and year, including leap years.
- A manual red holiday block is kept when it is not part of an old repeating 7-day Sunday pattern.
- The repair is safe to run again; already-correct months are skipped.
- `node test/mock-test.js` contains the offline checks for dates, Sundays, overflow, holidays, formulas and month splitting. It does not need Google Sheets.
