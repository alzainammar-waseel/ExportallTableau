'use strict';

(function () {
  function checkboxes() {
    return Array.from(document.querySelectorAll('#sheetList input[type=checkbox]'));
  }

  function updateOk() {
    document.getElementById('okBtn').disabled = !checkboxes().some(c => c.checked);
  }

  function setAll(checked) {
    checkboxes().forEach(c => { c.checked = checked; });
    updateOk();
  }

  function render(names) {
    const list = document.getElementById('sheetList');
    list.innerHTML = '';
    names.forEach((name, i) => {
      const li = document.createElement('li');
      const label = document.createElement('label');
      const cb = document.createElement('input');
      cb.type = 'checkbox';
      cb.value = name;
      cb.id = 'ws' + i;
      cb.addEventListener('change', updateOk);
      label.appendChild(cb);
      label.appendChild(document.createTextNode(' ' + name));
      li.appendChild(label);
      list.appendChild(li);
    });
    if (!names.length) {
      list.innerHTML = '<li style="padding:8px">No worksheets on this dashboard.</li>';
    }
  }

  document.addEventListener('DOMContentLoaded', async () => {
    const payload = await tableau.extensions.initializeDialogAsync();
    render(JSON.parse(payload || '[]'));

    document.getElementById('selectAll').addEventListener('click', e => { e.preventDefault(); setAll(true); });
    document.getElementById('clearAll').addEventListener('click', e => { e.preventDefault(); setAll(false); });
    document.getElementById('cancelBtn').addEventListener('click', () => {
      tableau.extensions.ui.closeDialog(JSON.stringify([]));
    });
    document.getElementById('okBtn').addEventListener('click', () => {
      const selected = checkboxes().filter(c => c.checked).map(c => c.value);
      tableau.extensions.ui.closeDialog(JSON.stringify(selected));
    });
  });
})();
