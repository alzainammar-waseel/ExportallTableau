'use strict';

// Settings dialog: payload in = { measures: [caption], percentFields: [caption] },
// payload out = JSON array of captions marked as percentages.
(function () {
  document.addEventListener('DOMContentLoaded', async () => {
    const payload = JSON.parse(await tableau.extensions.initializeDialogAsync() || '{}');
    const measures = payload.measures || [];
    const selected = new Set(payload.percentFields || []);
    // Keep previously saved fields visible even if no worksheet currently uses them.
    selected.forEach(m => { if (!measures.includes(m)) measures.push(m); });

    const list = document.getElementById('measureList');
    if (!measures.length) {
      list.innerHTML = '<li style="padding:8px">No measures found on this dashboard.</li>';
    }
    measures.forEach((name, i) => {
      const li = document.createElement('li');
      const label = document.createElement('label');
      const cb = document.createElement('input');
      cb.type = 'checkbox';
      cb.value = name;
      cb.id = 'm' + i;
      cb.checked = selected.has(name);
      label.appendChild(cb);
      label.appendChild(document.createTextNode(' ' + name));
      li.appendChild(label);
      list.appendChild(li);
    });

    document.getElementById('cancelBtn').addEventListener('click', () => {
      tableau.extensions.ui.closeDialog('');
    });
    document.getElementById('okBtn').addEventListener('click', () => {
      const picked = Array.from(list.querySelectorAll('input:checked')).map(c => c.value);
      tableau.extensions.ui.closeDialog(JSON.stringify(picked));
    });
  });
})();
