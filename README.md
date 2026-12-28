# Developer Toolbox

Static browser tools hosted by GitHub Pages. The organization-change tool compares local `.xlsx` workbooks; workbook data is processed in the browser and is not sent to a server.

## Run on Windows

1. Install Node.js 20 or later.
2. From the repository root, run `npm.cmd install` and `npm.cmd test`.
3. Start a local static server with `py -m http.server 8000`.
4. Open `http://localhost:8000` and select **組織單位異動比對**.

The GitHub Pages site uses the same static files. No API, login, build step, or network access is required by the tool at runtime.

## Direct tool links

The toolbox URL accepts a `tool` query parameter using the stable ID in `tools.json`, for example `?tool=organization` or `?tool=json`. Selecting a tool from the menu updates the address bar, and browser back/forward restores the selected tool.

## Organization-change workflow

1. Select an `.xlsx` file (maximum 15 MB) and set the change year.
2. Review the detected header row and column mapping for each visible worksheet. Detection scans the first 30 rows; enter any valid row number to select a later header manually. Select every sheet that should be analyzed; mapping can be changed manually.
3. Review the old/new classification, matched suggestions, conflicts, and source rows. Records that do not meet the explicit date rules remain unclassified until manually assigned.
4. Correct a unit code in the **本次使用代號** column, change pair selectors, cancel an incorrect pair, confirm a no-match result, or add a pairing row. Every edit is limited to this browser session.
5. Analysis automatically downloads a formatted draft, with unresolved items clearly marked. After manual review, recheck the PASS / FAIL / WARNING panel and download the updated two-sheet `.xlsx` result.

The source-row detail control exposes source cells for review. Formula cells and Excel error values are not evaluated or used as data; affected rows receive a warning. Hidden worksheets are not included. `.xls`, `.xlsm`, and files larger than 15 MB are rejected. Use a current Microsoft Edge or Chrome for the local styled `.xlsx` download.

Rows that cannot be reliably classified remain unclassified and require manual review. For visibility, the tool provisionally places them in the old-unit columns by default; it suggests the new-unit columns when the effective date is January 1 of the selected year, when a positive 「更名／改名」 remark is present without evidence of an existing unit, or when the remark includes 「新增」 and the end-date column exists and is blank. An earlier effective date, selected-year change date, blank end-date column, and positive 「改隸／轉隸／更名」 remark instead suggest a continuing unit on the old side. Negated remarks do not trigger these hints. This is only a review hint: the row remains **待分類**, is not treated as a confirmed classification or pairing, and still fails the processed-data check until manually classified. The unit identity appears once in columns A–D, with its source reference in the visible **未分類來源** column; formula warnings are retained.

### Conservative matching rules

- Old units are classified only when the end date is December 31 of the year before the selected year or January 1 of the selected year.
- New units are classified only when the effective date is January 1 of the selected year and no end date is present.
- For an otherwise unclassified row, an effective date of January 1 in the selected year is enough to place it provisionally on the new-unit side, with the note 「按照啟用日判斷為新單位；請人工確認。」.
- An otherwise unclassified row with an earlier effective date, no end date, a change date in the selected year, and a positive transfer or rename remark is shown as an existing unit on the old side with a concise reminder to review SmartFlow hierarchy / approval settings.
- A positive rename remark outside that existing-unit date pattern is a new-side hint; when no old unit can be reliably paired, the tool does not invent one and marks the SmartFlow old code as requiring review.
- For a new-side unit with change and effective dates both on January 1 of the selected year and a rename remark, the SmartFlow column flags possible reactivation for human verification, even if a matching old unit is present.
- Other dates, including in-year changes to continuing units, require manual classification. Change date is context, not proof that a unit is new or old.
- An explicit, unique code in an old unit's remark can create a confirmed candidate only when the target exists uniquely among new units. Conflicting or duplicate codes are not auto-matched.
- A destination name explicitly introduced in an old unit's remark can also create a confirmed match when it exactly matches one eligible new unit after whitespace and Unicode normalization, and both source and target codes are unique. Near-matching remark names may be shown as extra review evidence, but are never auto-confirmed; ambiguous names remain for manual review.
- A unique SmartFlow six-character prefix is shown as **SmartFlow免換碼**. This only describes the code change and does not confirm organization, management, or approval-flow changes.
- A unique exact name is a candidate; similar names are suggestions only. Duplicate names are not merged.
- The result retains source file, sheet, row, and original code. Corrections change only the in-memory comparison session.

The **Excel測試** worksheet summarizes five checks: data completeness, code uniqueness, explicit matching conflicts, items awaiting human review, and classification progress. Completeness covers selected, parsed source rows and flags missing output rows, missing codes or names, and parsing warnings. The review count is per comparison row, counted once even when it has multiple issues; classification progress is per source row and excludes provisional placements. One-to-many and many-to-one relationships are flagged for review, not automatically treated as errors.

The report retains per-source-row detail and spreadsheet formulas. Explicit conflict markers reflect the analysis at export time: editing remarks directly in Excel does not rerun the matching logic. Reanalyze in the tool to update them. Conditional formatting follows the recalculated formula results in Excel. A PASS or 100% coverage does not prove that pairings are correct. The exported workbook follows the supplied AI整理 example's dark-blue headers, wrapped cells, category fills, column widths, filters, and frozen panes.

## Tests and local regression workbook

Run `npm.cmd test`. Synthetic cases cover the matching rules, duplicate-code repair, missing output rows, changed header order, same-name ambiguity, dates, merged cells, formula handling, and export formula safety.

If `temp/2027-單位異動.xlsx` exists locally, Vitest also runs a structural regression check against it. The `temp/` directory is ignored by Git; do not add company workbooks or generated results to the repository.

SheetJS Community Edition 0.20.3 is vendored at `tools/vendor/xlsx.full.min.js` for offline use. The matching and export logic is separate from the spreadsheet library and has no external service integration.
