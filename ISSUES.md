# Issues log

Differences found by comparing the extension's export with Tableau's native
*Crosstab to Excel* export. Test dashboards: Superstore sample, Approval Dashboard.

Status: **Open** = to review / fix later · **Accepted** = known limitation, agreed ·
**Fixed** = resolved (kept for regression reference).

## Open

| # | Issue | Where seen | Cause | Possible fix |
|---|---|---|---|---|
| O-1 | Text alignment differs: Tableau's file centers cells vertically (headers and values) | Rejection Reasons, Physician Rejection, Rrejection type distrubtion | Probably comes from the worksheet's own formatting, which the Extensions API does not expose | Per-worksheet alignment option in Configure, or accept. Cosmetic only; deferred by request |
| O-2 | Views with a custom sort (manual, or by a measure) export in ascending order | None confirmed yet. Rrejection type distrubtion looked like one, but it was a null alias (see F-12) | The API does not report the view's sort; the summary data order is not the view order | Per-worksheet "keep data order" option in Configure; needs testing on a measure-sorted view |
| O-3 | Number formats other than percent are not read from Tableau (currency, decimal places, custom formats) | Not seen as a mismatch yet: Tableau's export used `#,##0` for currency fields in both dashboards | The API returns a generic default for formatted values | Extend Configure with per-field formats if a dashboard needs it |
| O-4 | Multi-level column headers (two or more discrete fields on Columns) are untested | None | No sample dashboard | Test with a view that has e.g. Year + Measure Names on Columns |
| O-5 | Sheets with more than 1,048,576 rows exceed Excel's limit | None | Excel limit | Warn, or split into extra tabs |

## Accepted limitations

| # | Limitation | Detail |
|---|---|---|
| A-1 | Distinct-count grand totals can be higher than Tableau's | Totals are computed by the extension from the summary rows; distinct counts are summed. E.g. Duplicated approvals `count of Request Id` 421 vs 210; Rrejection distinct count 4,323 vs 4,027 |
| A-2 | Grand totals must be switched on per worksheet in Configure | The API neither returns totals nor says whether the view shows them |
| A-3 | Percentage fields must be ticked in Configure | The API does not expose number formats. Quick table calculations (`% of Total`) are exported as General automatically, as Tableau does |
| A-4 | Averages and calculated ratios have blank grand totals | They cannot be recomputed from the summary rows |
| A-5 | Column widths differ from Tableau's file | Cosmetic; the extension fits widths to the content |

## Fixed

| # | Issue | Fix |
|---|---|---|
| F-1 | Long format (Measure Names / Measure Values rows) instead of a crosstab | Measure Values spread over Measure Names |
| F-2 | Dimension columns in alphabetical order | Columns follow the view's Rows/Columns shelf order (visual specification) |
| F-3 | Row order differed from Tableau | Rows sorted ascending; natural order for text with numbers (`395` before `1807`); nulls first |
| F-4 | Measure order reversed | Measure Names returned reversed by the API; order restored |
| F-5 | Dates written as Excel dates; Tableau writes text | Labels written as displayed text |
| F-6 | Number formats (`#,##0.00` everywhere) | `#,##0` by default; General for whole-number columns and `pcto` table calcs; `0.00%` for author-selected fields |
| F-7 | Header captions (`YEAR(Order Date)`, blank for chart measures) | `Year of Order Date`; chart measures get no header cell |
| F-8 | Dimension on Columns exported as rows (Total Approval send, User Activity) | Text tables lay out Columns-shelf fields as column headers; Measure Names on Rows becomes a label column; every measure listed under every row group |
| F-9 | `index()` and other discrete measures moved, unheaded, and rows unsorted (Physician Rejection, Rejection Reasons, Duplicated approvals `Days Of Supply`) | Discrete fields on a shelf are label columns, in shelf position, as text |
| F-10 | Grand totals missing | Per-worksheet Total row / Total column in Configure; computed with Tableau's label merging |
| F-11 | Nulls written as `Null` | Empty cells, as in Tableau |
| F-12 | Null aliases not exported (`Uncategorized` = NULL in Rejection Reasons, Rrejection type distrubtion) | The alias (the API's formatted value for a null) is written; nulls still sort first |
| F-13 | Repeated row labels not merged | Outer row labels merged hierarchically; innermost label never merged |
| F-14 | Manifest rejected by Tableau (`permissions` after `context-menu`) | Element order fixed |
| F-15 | Cell styling | Arial 9 and alignment copied from Tableau's export (xlsx-js-style) |

## Notes for testing

- Use `ExportAll_debug.trex` to get a `_debug` tab with the raw API metadata (field names, types, sample values, the view's shelf layout).
- The `_debug` tab is **not masked**: it holds raw values. Delete it before sharing an export.
- Comparison files go in `files/` (git-ignored).
