# Annotation Sanity Checker

Checks an annotation workbook against rules kept in `rules.xlsx`. It flags values outside the dropdown lists, missing required values, bad links and conflicting column combinations. Nothing project-specific is in the code.

## Folders

| Folder | Purpose |
|---|---|
| `input/` | Put the workbooks to check here. |
| `output/` | Checked workbooks: `<name>_QC.xlsx`. |
| `report/` | One HTML report per workbook: `<name>_QC_report.html` (totals, problems by column, rule and annotator, and every problem). Open it in a browser. |

## Run

- **Whole input folder:** double-click `run_checker.bat`. Only files in `input/` that have no up-to-date `<name>_QC.xlsx` in `output/` are checked. A file counts as processed when its output exists and is not older than the input, so an edited input is checked again. Add `--force` to check everything again, for example after editing `rules.xlsx`.
- **One file:** drag it onto `run_checker.bat`. The result still goes to `output/` and `report/`.
- **Command line:**

```
python sanity_checker.py [INPUT.xlsx] [--rules rules.xlsx] [--sheet Annotation] [--out OUT.xlsx] [--live]
                         [--id-col place_id] [--annotator-col Annotator]
                         [--input-dir DIR] [--output-dir DIR] [--report-dir DIR] [--no-report]
```

Needs Python 3.10+ and `pip install openpyxl`. Works offline.

- The input file is never modified. If an input is itself a `_QC.xlsx`, the output is `<name>_rerun.xlsx`.
- `--out` works with a single input file. With several files use `--output-dir`.
- If one file in a batch can't be read, the others still run.
- Exit code: `0` no errors, `1` errors found, `2` could not run (bad input, missing sheet, bad rules).
- `--id-col` and `--annotator-col` override the `Settings` sheet.
- A rule column that is missing from the sheet prints a warning and its rules are skipped.
## Different layouts and blank rows

- **Columns are found by header text, never by letter.** A workbook may have any number of columns before the annotator columns, and the annotator columns may sit in a different position. Headers are matched after trimming, collapsing spaces and lower-casing.
- **Renamed sheet or moved header row.** If the sheet named in `Settings` is missing, the tool picks the visible sheet whose headers match the rules best and prints a note. If the header row isn't where `Settings` says, it uses the row in the first 30 that matches the most rule headers. `--sheet` turns off the sheet search; a wrong `--sheet` is an error.
- **Missing columns.** A rule column that isn't in the sheet prints a warning and its rules are skipped. The run goes on.
- **Blank rows.** A row inside the data with nothing in any checked column gets `BLANK` in `QC_Flags`. It is not counted as a checked row and raises no errors. `QC_Summary` and the HTML report list how many blank rows there are and which ones. Unused rows after the last row that holds any data are not marked. The run always continues past blank rows.
## Output

| Where | What |
|---|---|
| Data sheet | Problem cells filled red (any error) or yellow (warnings only) with a note listing each problem. Columns `QC_Errors`, `QC_Warnings`, `QC_Flags` are appended. No cell values change. |
| `QC_Issues` | One row per problem. The `Cell` column is a hyperlink to the cell. |
| `QC_Summary` (first sheet) | Totals, problems by column, by rule and by annotator. |

Re-running on a `_QC` file first removes the old `QC_*` sheets, QC columns, notes, the checker's fills (the original fill is restored), and earlier `--live` dropdowns and highlighting.

### `--live`

Adds checks that work while annotators type:
- Stop-style dropdowns on every `List` column, replacing any existing dropdowns on those columns.
- Red highlighting for a value not exactly in its list, a blank required cell on an active row, a link not starting with `http`, a bad date, and every combination rule (yellow for warnings).
- A hidden `_QC_Lists` sheet holds the lists.

The red/yellow cell fills from the check run are a snapshot. They stay after a cell is corrected, until the file is checked again. The live highlighting updates immediately.

## Editing `rules.xlsx`

**Settings** (Key / Value): `Data sheet`, `Header row`, `ID column` (several names allowed, separated by `|`), `Annotator column`, `URL severity` (`Error` or `Warning`; severity of a link that does not start with http).

Severity in the starter rules: dropdown values and status-vs-standard-comment rules (C01-C08) are **Errors**. Source and link rules (C11-C19, C21) and the link-format check are **Warnings**. Change the `Severity` cell of a rule to move it either way.

**Columns**: `Column | Type | Required | Allowed value 1 | Allowed value 2 ...`
- Type: `List`, `URL`, `Date`, `Text`. Required: `Yes` / `No`.
- One allowed value per cell. Spaces count, including double and trailing spaces. Do not retype them; copy the existing cell text.
- Only columns listed here are "checked" for deciding whether a row is active (a row with all of them empty is skipped).

**Conditions**: `ID | If column | Has value | Then column | Must be | Values | Severity | Message`
- Several values in one cell are separated by `|`.
- `Has value` can be `(filled)` or `(blank)`.
- `Must be`: `one of`, `not one of`, `filled`, `blank`.
- Severity: `Error` or `Warning`. `Message` is optional.
- The flagged cell is the `Then column`. `one of` / `not one of` skip an empty cell, because the required check already reports it.

Headers are matched by normalized text (trimmed, spaces collapsed, lower-case), never by column letter. The condition lists compare in the same normalized form. A value with only a spacing or case difference is flagged once, by the list check.

Rule IDs in the reports: `V-REQ` (required blank), `V-LIST` (not in list), `V-URL`, `V-DATE`, and the condition IDs. `C20` and `C22` from the spec are retired. `C23` and `C24` (which tied the Google status to the OW/TP status) are removed because the two sections are checked independently. To bring them back, add a row to the `Conditions` sheet. `build_rules.py` regenerates the starter `rules.xlsx`.

## Workbook wording vs. the work instruction

The rules use the strings in the workbook dropdowns. If the owner changes the dropdowns, edit `rules.xlsx` only.

| # | Work instruction | Workbook dropdown |
|---|---|---|
| M1 | OW/TP Active: "POI active as per latest Google / Third Party review" | OW/TP list says "recent Third party update or Review". The "latest google/Third party review" text is in the Google list. |
| M2 | OW/TP Unsure: "Third-party listing without any updates" | Missing from the OW/TP list |
| M3 | Google Unsure: only "Google coded POI on map without any updates" | Google list also has "Unsure - No recent updates available." |
| M4 | Google DNE: "Found POI outside 250m. (Google)" | "Does not exist - Poi found above 250m" |
| M5 | Distance > 1 km: "Does Not Exist - POI not found at the provided location." | No such option |
| M6 | "Street View", "third-party", "Temporarily Closed" | "Streetview", "third party  reviews" (two spaces), "Temporarily closed" |

## What the checker cannot verify

- Review recency (6 months). No review-date column exists.
- Distance rules (250 m / 1 km). No distance column; `Comment4` is free text and is ignored.
- Government websites only for monuments, heritage sites and city halls; no AI tools; special characters checked with the PSP tool.
- `Spectre Comment` and `Verify by Which name ?` are not checked at all (ignored by the project owner).

## Known trade-offs

- **Pivot tables refresh when the output opens in Excel.** openpyxl spends about 30 of 40 seconds loading pivot-cache copies of the source data. The checker skips them (about 7 s total on the sample) and marks each pivot cache `refreshOnLoad`. Pivot layout is kept.
- **Excel-extension dropdowns are dropped** on save (openpyxl limitation). Use `--live` to rebuild them.
- Shapes, slicers and charts in the input are not preserved by openpyxl.
- Fills that were not solid RGB colours on a flagged cell (theme colours, patterns) are cleared, not restored, on a re-run.

## Tests

```
python -m unittest discover -s tests
```

`tests/test_sample.py` runs the acceptance numbers on `samples/Spectre_Matched_Sensitive (QA).xlsx` (about 25 s, it runs the checker twice).
