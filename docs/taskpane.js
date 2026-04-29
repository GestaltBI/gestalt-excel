import { inferFromValues } from 'https://cdn.jsdelivr.net/gh/GestaltBI/gestalt-infer@v0.1.0/infer.js';

/** Cached inference result from the last successful loadPreview run. */
let lastSetup = null;

/** Show an error message and hide the loading indicator. */
function renderError(message) {
  const el = document.getElementById('error');
  el.textContent = message;
  el.hidden = false;
  document.getElementById('loading').hidden = true;
}

/** Populate the preview pane with structure and column metadata. */
function renderPreview(setup, sheetName) {
  document.getElementById('source-name').textContent = sheetName;

  const colCount = setup.structure.columns.length;
  document.getElementById('source-meta').textContent =
    setup.rowCount + ' row' + (setup.rowCount === 1 ? '' : 's') +
    ' · ' + colCount + ' col' + (colCount === 1 ? '' : 's');

  document.getElementById('source').hidden = false;

  const tbody = document.getElementById('rows');
  tbody.innerHTML = '';

  for (const column of setup.structure.columns) {
    const row = document.createElement('div');
    row.className = 'row';

    const main = document.createElement('div');
    main.className = 'row__main';

    const code = document.createElement('span');
    code.className = 'row__code';
    code.textContent = column.column;
    main.appendChild(code);

    const label = setup.labels && setup.labels[column.column];
    if (label && label !== column.column) {
      const labelEl = document.createElement('span');
      labelEl.className = 'row__label';
      labelEl.textContent = label;
      main.appendChild(labelEl);
    }

    if (Array.isArray(column.tags) && column.tags.length > 0) {
      const tagsEl = document.createElement('span');
      tagsEl.className = 'row__tags';
      for (const tag of column.tags) {
        const t = document.createElement('span');
        t.className = 'tag';
        t.textContent = tag;
        tagsEl.appendChild(t);
      }
      main.appendChild(tagsEl);
    }

    row.appendChild(main);

    const typeEl = document.createElement('span');
    typeEl.className = 'type type--' + (column.type || 'unknown');
    typeEl.textContent = column.type || 'unknown';
    row.appendChild(typeEl);

    tbody.appendChild(row);
  }

  document.getElementById('loading').hidden = true;
  document.getElementById('preview').hidden = false;
  document.getElementById('actions').hidden = false;
}

/** Read the active worksheet, run inference, and render the preview. */
async function loadPreview() {
  document.getElementById('loading').hidden = false;
  document.getElementById('preview').hidden = true;
  document.getElementById('actions').hidden = true;
  document.getElementById('error').hidden = true;

  try {
    await Excel.run(async (ctx) => {
      const ws = ctx.workbook.worksheets.getActiveWorksheet();
      ws.load('name');

      const usedRange = ws.getUsedRange(true);
      usedRange.load(['values', 'rowCount', 'columnCount']);

      await ctx.sync();

      const values = usedRange.values;

      if (!values || values.length < 2) {
        throw new Error(
          values && values.length === 1
            ? 'Il foglio contiene solo l\'intestazione. Aggiungi almeno una riga di dati.'
            : 'Il foglio è vuoto. Aggiungi dei dati prima di procedere.',
        );
      }

      const headers = values[0].map((v) => (v == null ? '' : String(v).trim()));

      let rows = values.slice(1);
      // Trim trailing empty rows that Excel includes in the used range.
      while (rows.length > 0 && rows[rows.length - 1].every((c) => c == null || c === '')) {
        rows.pop();
      }

      if (rows.length === 0) {
        throw new Error('Il foglio non contiene righe di dati valide dopo le intestazioni.');
      }

      const setup = await inferFromValues({ headers, rows, sheetName: ws.name });
      lastSetup = setup;

      renderPreview(setup, ws.name);
    });
  } catch (err) {
    renderError(err && err.message ? err.message : String(err));
  }
}

/** Bundle the last inference result into a zip and trigger a browser download. */
async function downloadZip() {
  if (!lastSetup) {
    await loadPreview();
    if (!lastSetup) {
      renderError('Impossibile generare il pacchetto: nessun dato disponibile.');
      return;
    }
  }

  const btn = document.getElementById('download');
  const originalText = btn.textContent;
  btn.disabled = true;
  btn.textContent = 'Building…';

  try {
    const s = lastSetup;
    const zip = new JSZip();

    zip.file('structure.json', JSON.stringify(s.structure, null, 2));
    zip.file('processing.json', JSON.stringify(s.processing, null, 2));
    zip.file('modes.json', JSON.stringify(s.modes, null, 2));
    zip.file('mapping.json', JSON.stringify(s.mapping, null, 2));
    zip.file('it.json', JSON.stringify(s.labels, null, 2));
    zip.file('data.csv', s.dataCsv);

    const blob = await zip.generateAsync({ type: 'blob' });
    const filename = (s.structure.name || 'gestalt-setup') + '.zip';

    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = filename;
    a.style.display = 'none';
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);

    setTimeout(() => URL.revokeObjectURL(a.href), 1500);
  } catch (err) {
    renderError('Errore durante la generazione del pacchetto: ' + (err && err.message ? err.message : String(err)));
  } finally {
    btn.disabled = false;
    btn.textContent = originalText;
  }
}

// Wire up Office.onReady and button handlers.
Office.onReady((info) => {
  if (info.host !== Office.HostType.Excel) {
    renderError('Questo add-in supporta solo Microsoft Excel.');
    return;
  }
  loadPreview();
  document.getElementById('download').addEventListener('click', downloadZip);
  document.getElementById('refresh').addEventListener('click', loadPreview);
});
