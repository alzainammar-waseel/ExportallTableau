# Export All to Excel — Tableau Dashboard Extension

Exports the **summary data** (with active filters) of the worksheets you choose on a dashboard into **one Excel workbook**, one tab per worksheet.

- Click **Export to Excel**, then tick the worksheets you want in the popup (none are ticked by default).
- Tabs are named after the worksheets (limited to Excel's 31 characters; `[]:*?/\` become `_`; duplicate names get ` (2)`).
- Each tab mirrors Tableau's **Crosstab to Excel** export:
  - Layout follows the view: discrete fields on Rows become row labels, discrete fields on Columns become column headers (including discrete measures such as `INDEX()`), and Measure Values are spread over Measure Names. Charts export all labels as rows, except that with Measure Values on a shelf, the measures run along that shelf (e.g. Measure Values on Rows and months on Columns: measures down, months across).
  - Every other measure (on the Marks card, the Tooltip, or a shelf) gets one column of its own, after the Measure Names members, A–Z. Headers use Tableau's captions: `Sales` for SUM, `Count of X`, `Distinct count of X`, `% of Total … along <dimension>` for the quick table calculation. When Measure Names runs down the rows, these measures are extra rows instead of columns.
  - A sheet with no dimensions (a KPI tile) exports a single measure as a bare value, and several measures as `caption | value` rows.
  - Rows and columns are sorted ascending (natural order, so `395` comes before `1807`; nulls first); Measure Names keep the view's order.
  - Labels (including dates) are written as displayed text; nulls are empty cells unless they have an alias (e.g. `Uncategorized`). Repeated outer row labels are merged.
  - Values are numbers: `#,##0`, or General for whole-number fields and percent-of-total quick table calculations, or `0.00%` for author-selected percentage fields.
  - Styling: Arial 9, as in Tableau's export.
- The file is named `<Dashboard>_<YYYY-MM-DD_HHmm>.xlsx`.
- Large views are read in pages of 10,000 rows, and the extension zone shows progress.
- Requires Tableau 2022.x or newer (Extensions API 1.10+).

Libraries are bundled in `lib/` (Tableau Extensions API 1.17.0, xlsx-js-style 1.2.0, a SheetJS fork that writes cell styles), so no internet access is needed.

## Author settings (Configure…)
Open the extension zone's menu ▸ **Configure…** while editing the dashboard. Settings are saved with the dashboard and apply to everyone who exports from it.

- **Percentage fields:** Tableau's API does not expose number formats. Tick measures whose format is a percentage (e.g. *Profit Ratio*); leave quick table calculations such as *% of Total* unticked.
- **Grand totals:** the API does not return totals. Per worksheet, tick *Total row* (bottom) and/or *Total column* (right) to match the view. The extension computes them: sums and counts are added up, `% of Total` adds up to 1, and min/max combine. Distinct counts are also summed, which can be **higher than Tableau's total** when a value appears in several groups. Averages and calculated ratios are left blank.

## Known differences from Tableau's export
- Views with a custom sort (manual or by a measure) are exported in ascending order instead.
- Grand totals of distinct counts can differ (see above).
- Text alignment set in the worksheet's formatting is not available through the API.
- Measure Names aliases are not sent by the API: members are headed with the field name.
- Custom date formats are not available: labels such as `Jan-26` are written as `January 2026`.
- A sheet with a single measure keeps its header (Tableau leaves it blank).

See [ISSUES.md](ISSUES.md) for the full list of open issues, accepted limitations and fixes.

## Debug mode
Load `ExportAll_debug.trex` instead of `ExportAll.trex`. Exports then include a `_debug` tab with the raw
metadata the API returns (field names, data types, sample values, the view's shelf layout).

## Run locally (Tableau Desktop)
1. Serve this folder on port 8765:
   - `python -m http.server 8765`, or
   - `npx http-server -p 8765`
2. In Tableau Desktop, open a dashboard. Drag **Extension** onto it, choose **Access Local Extensions**, and pick `ExportAll.trex`.
3. Allow **Full Data** access when prompted.

## Deploy to Tableau Server
1. Host this folder on an **HTTPS** web server (IIS, nginx, Azure Static Web Apps, etc.).
2. In `ExportAll.trex`, change `<url>` to the hosted `index.html` URL.
3. Have a Server admin add that URL to the extension **safe list** (Settings → Extensions) with **Full Data** access allowed.
4. Authors add the extension to dashboards using the updated `.trex` file.

## Files
- `ExportAll.trex`: the manifest.
- `index.html`, `js/main.js`: the Export button and status text.
- `dialog.html`, `js/dialog.js`: the worksheet checklist.
- `config.html`, `js/config.js`: the author settings dialog (percentage fields, grand totals).
- `ExportAll_debug.trex`: the same extension in debug mode.
- `js/exporter.js`: reads the data, converts value types and builds the workbook.
