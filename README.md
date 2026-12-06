# Export All to Excel — Tableau Dashboard Extension

Exports the **summary data** (with active filters) of the worksheets you choose on a dashboard into **one Excel workbook**, one tab per worksheet.

- Click **Export to Excel**, then tick the worksheets you want in the popup (none are ticked by default).
- Tabs are named after the worksheets (limited to Excel's 31 characters; `[]:*?/\` become `_`; duplicate names get ` (2)`).
- Each tab mirrors Tableau's **Crosstab to Excel** export: `Measure Names`/`Measure Values` are pivoted into one column per measure, dimensions (including dates) are written as displayed text, measures are numbers formatted `#,##0` (counts: General; author-selected percentage fields: `0.00%`), chart measures get a blank header, and cells use Tableau's styling (Arial 9).
- The file is named `<Dashboard>_<YYYY-MM-DD_HHmm>.xlsx`.
- Large views are read in pages of 10,000 rows, and the extension zone shows progress.
- Requires Tableau 2022.x or newer (Extensions API 1.10+).

Libraries are bundled in `lib/` (Tableau Extensions API 1.17.0, xlsx-js-style 1.2.0, a SheetJS fork that writes cell styles), so no internet access is needed.

## Percentage fields (author setting)
The Extensions API does not expose Tableau's number formats, so the dashboard author marks the percentage measures once:
open the extension zone's menu ▸ **Configure…**, tick the measures (e.g. *Profit Ratio*) and click **Save**.
The choice is saved with the dashboard (extension settings) and applies to all viewers.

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
- `config.html`, `js/config.js`: the percentage-fields settings dialog.
- `ExportAll_debug.trex`: the same extension in debug mode.
- `js/exporter.js`: reads the data, converts value types and builds the workbook.
