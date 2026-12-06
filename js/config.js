'use strict';

// Settings dialog.
// Payload in:  { measures: [caption], percentFields: [caption], worksheets: [name], totals: {name: {row, col}} }
// Payload out: { percentFields: [caption], totals: {name: {row, col}} }, or '' when cancelled.
(function () {
  function checkbox(checked) {
    const cb = document.createElement('input');
    cb.type = 'checkbox';
    cb.checked = !!checked;
    return cb;
  }

  document.addEventListener('DOMContentLoaded', async () => {
    const payload = JSON.parse(await tableau.extensions.initializeDialogAsync() || '{}');
    const measures = payload.measures || [];
    const selected = new Set(payload.percentFields || []);
    const totals = payload.totals || {};
    // Keep previously saved fields visible even if no worksheet currently uses them.
    selected.forEach(m => { if (!measures.includes(m)) measures.push(m); });

    const list = document.getElementById('measureList');
    if (!measures.length) list.innerHTML = '<li style="padding:8px">No measures found on this dashboard.</li>';
    measures.forEach(name => {
      const li = document.createElement('li');
      const label = document.createElement('label');
      const cb = checkbox(selected.has(name));
      cb.value = name;
      label.appendChild(cb);
      label.appendChild(document.createTextNode(' ' + name));
      li.appendChild(label);
      list.appendChild(li);
    });

    const tbody = document.querySelector('#totalsTable tbody');
    (payload.worksheets || []).forEach(name => {
      const tr = document.createElement('tr');
      tr.dataset.sheet = name;
      const td = document.createElement('td');
      td.textContent = name;
      tr.appendChild(td);
      ['row', 'col'].forEach(kind => {
        const cell = document.createElement('td');
        const cb = checkbox(totals[name] && totals[name][kind]);
        cb.dataset.kind = kind;
        cell.appendChild(cb);
        tr.appendChild(cell);
      });
      tbody.appendChild(tr);
    });

    document.getElementById('cancelBtn').addEventListener('click', () => tableau.extensions.ui.closeDialog(''));
    document.getElementById('okBtn').addEventListener('click', () => {
      const percentFields = Array.from(list.querySelectorAll('input:checked')).map(c => c.value);
      const out = {};
      tbody.querySelectorAll('tr').forEach(tr => {
        const row = tr.querySelector('[data-kind=row]').checked;
        const col = tr.querySelector('[data-kind=col]').checked;
        if (row || col) out[tr.dataset.sheet] = { row, col };
      });
      tableau.extensions.ui.closeDialog(JSON.stringify({ percentFields, totals: out }));
    });
  });
})();
