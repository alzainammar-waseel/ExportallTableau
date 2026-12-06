'use strict';

(function () {
  let btn, statusEl;

  function setStatus(text, isError) {
    statusEl.textContent = text || '';
    statusEl.classList.toggle('error', !!isError);
  }

  const PERCENT_KEY = 'percentFields';
  const TOTALS_KEY = 'totals';

  function pageUrl(file) {
    // Resolve relative to this page so it works on localhost and on Server.
    return new URL(file, window.location.href).href;
  }

  function getPercentFields() {
    try { return JSON.parse(tableau.extensions.settings.get(PERCENT_KEY) || '[]'); } catch (e) { return []; }
  }

  function getTotals() {
    try { return JSON.parse(tableau.extensions.settings.get(TOTALS_KEY) || '{}'); } catch (e) { return {}; }
  }

  // "Configure..." (extension menu, authoring only): percentage fields and grand totals.
  async function configure() {
    const dashboard = tableau.extensions.dashboardContent.dashboard;
    setStatus('Loading measures...');
    const measures = await ExportAll.listMeasures(dashboard.worksheets);
    setStatus('');
    let payload;
    try {
      payload = await tableau.extensions.ui.displayDialogAsync(pageUrl('config.html'),
        JSON.stringify({
          measures,
          percentFields: getPercentFields(),
          worksheets: dashboard.worksheets.map(w => w.name),
          totals: getTotals()
        }), { width: 520, height: 640 });
    } catch (err) {
      if (err.errorCode !== tableau.ErrorCodes.DialogClosedByUser) setStatus('Could not open settings: ' + err.message, true);
      return;
    }
    if (!payload) return; // cancelled
    const result = JSON.parse(payload);
    tableau.extensions.settings.set(PERCENT_KEY, JSON.stringify(result.percentFields || []));
    tableau.extensions.settings.set(TOTALS_KEY, JSON.stringify(result.totals || {}));
    await tableau.extensions.settings.saveAsync();
    setStatus('Settings saved.');
  }

  async function onExportClick() {
    const dashboard = tableau.extensions.dashboardContent.dashboard;
    const names = dashboard.worksheets.map(w => w.name);

    let payload;
    try {
      payload = await tableau.extensions.ui.displayDialogAsync(
        pageUrl('dialog.html'), JSON.stringify(names), { width: 420, height: 480 });
    } catch (err) {
      if (err.errorCode === tableau.ErrorCodes.DialogClosedByUser) return;
      setStatus('Could not open dialog: ' + err.message, true);
      return;
    }

    const selected = JSON.parse(payload || '[]');
    if (!selected.length) return;

    btn.disabled = true;
    try {
      // Debug mode (index.html?debug=1, see ExportAll_debug.trex) adds a "_debug" tab with raw API metadata.
      const debug = new URLSearchParams(window.location.search).has('debug');
      const result = await ExportAll.exportSheets(dashboard, selected, msg => setStatus(msg), {
        debug,
        percentFields: getPercentFields(),
        totals: getTotals()
      });
      if (result.errors.length) {
        setStatus('Exported ' + result.exported + ' sheet(s). Failed: ' +
          result.errors.map(e => e.sheet + ' (' + e.message + ')').join('; '), true);
      } else {
        setStatus('Exported ' + result.exported + ' sheet(s) to ' + result.fileName);
      }
    } catch (err) {
      setStatus('Export failed: ' + err.message, true);
    } finally {
      btn.disabled = false;
    }
  }

  document.addEventListener('DOMContentLoaded', async () => {
    btn = document.getElementById('exportBtn');
    statusEl = document.getElementById('status');
    try {
      await tableau.extensions.initializeAsync({ configure });
      btn.disabled = false;
      btn.addEventListener('click', onExportClick);
    } catch (err) {
      setStatus('Initialization failed: ' + err.message, true);
    }
  });
})();
