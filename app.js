/* QC Report Generator - browser-side workbook handler
   Requires ExcelJS loaded by index.html and templates/manifest.json. */
(() => {
  'use strict';

  const $ = (id) => document.getElementById(id);

  const state = {
    templates: [],
    selected: null,
    mode: 'demo',
    workbook: null,
    sheets: [],
    edited: new Map()
  };

  const MANIFEST_URL = 'templates/manifest.json';

  function setStatus(message, error = false) {
    const el = $('statusText');
    if (el) {
      el.textContent = message;
      el.style.color = error ? '#b42318' : '';
    }
  }

  function safeName(s) {
    return String(s || 'QC_Report')
      .replace(/[\\/:*?"<>|]+/g, '_')
      .replace(/\s+/g, '_');
  }

  function downloadBlob(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');

    a.href = url;
    a.download = filename;

    document.body.appendChild(a);
    a.click();
    a.remove();

    setTimeout(() => URL.revokeObjectURL(url), 1500);
  }

  function normalizeManifest(data) {
    const raw = Array.isArray(data)
      ? data
      : (data.templates || data.items || data.files || []);

    return raw.map((x) => ({
      category: x.category || x.folder || x.group || 'Other',
      name: x.name || x.item || x.title || x.label ||
        (x.file || x.path || '').split('/').slice(-2, -1)[0] ||
        'Excel Template',
      file: x.file || x.path || x.url || x.template || ''
    })).filter(x => x.file);
  }

  async function loadManifest() {
    try {
      const response = await fetch(MANIFEST_URL, {
        cache: 'no-store'
      });

      if (!response.ok) {
        throw new Error(`manifest.json not found (${response.status})`);
      }

      state.templates = normalizeManifest(await response.json());

      if (!state.templates.length) {
        throw new Error('manifest.json mein templates ki list nahi mili.');
      }

      fillCategories();

      const count = $('templateCount');
      if (count) {
        count.textContent = `${state.templates.length} Excel files`;
      }

      const pill = document.querySelector('.top-pill');
      if (pill) {
        pill.textContent = `${state.templates.length} templates loaded`;
      }

      setStatus('Template list loaded. Select an item to continue.');

    } catch (err) {
      setStatus(err.message, true);
    }
  }

  function fillCategories() {
    const select = $('categorySelect');
    if (!select) return;

    const categories = [
      ...new Set(state.templates.map(x => x.category))
    ].sort((a, b) => a.localeCompare(b));

    select.innerHTML =
      '<option value="">Select category</option>' +
      categories.map(c =>
        `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`
      ).join('');

    select.disabled = false;
  }

  function fillItems() {
    const category = $('categorySelect').value;

    const items = state.templates.filter(
      x => x.category === category
    );

    const select = $('itemSelect');

    select.innerHTML =
      '<option value="">Select item / template</option>' +
      items.map(x =>
        `<option value="${state.templates.indexOf(x)}">${escapeHtml(x.name)}</option>`
      ).join('');

    select.disabled = !items.length;
    state.selected = null;

    updateButtons();
  }

  function escapeHtml(s) {
    return String(s).replace(/[&<>"']/g, c => ({
      '&': '&amp;',
      '<': '&lt;',
      '>': '&gt;',
      '"': '&quot;',
      "'": '&#39;'
    }[c]));
  }

  function updateButtons() {
    const has = !!state.selected;

    $('mainAction').disabled = !has;
    $('downloadOriginal').disabled = !has;

    $('mainAction').textContent =
      state.mode === 'demo'
        ? 'Download Demo Excel'
        : state.mode === 'automatic'
          ? 'Generate Automatic Excel'
          : 'Download Manual Excel';
  }

  function setMode(mode) {
    state.mode = mode;
    state.edited.clear();

    document.querySelectorAll('.mode').forEach(b => {
      b.classList.toggle('active', b.dataset.mode === mode);
    });

    const titles = {
      demo: [
        'Demo Report',
        'Download the original Excel template exactly as supplied.'
      ],
      automatic: [
        'Automatic Report',
        'Generate synthetic test readings using values already present in the selected template.'
      ],
      manual: [
        'Manual Report',
        'Edit the inspection values in a fresh copy of the selected Excel template.'
      ]
    };

    $('modeTitle').textContent = titles[mode][0];
    $('modeDescription').textContent = titles[mode][1];

    renderModeOptions();
    updateButtons();
  }

  function renderModeOptions() {
    const box = $('modeOptions');

    if (state.mode === 'demo') {
      box.innerHTML = `
        <div class="notice">
          <strong>Original sample file:</strong>
          No cells, formulas, formatting or sheet names will be changed.
          The downloaded file is the original template.
        </div>
      `;

    } else if (state.mode === 'automatic') {
      box.innerHTML = `
        <div class="notice">
          <strong>Synthetic test data only:</strong>
          Values are generated from numeric sample values in the template.
          Do not use this report as actual QC inspection evidence.
        </div>

        <label class="field">
          <span>Reference range</span>
          <select id="autoReference">
            <option value="saved">Use saved template sample values</option>
            <option value="custom">Use custom range for numeric readings</option>
          </select>
        </label>

        <div id="customRange" class="hidden">
          <label class="field">
            <span>Minimum value</span>
            <input id="customMin" type="number" step="any" placeholder="e.g. 10">
          </label>

          <label class="field">
            <span>Maximum value</span>
            <input id="customMax" type="number" step="any" placeholder="e.g. 20">
          </label>

          <p class="help">
            Custom range applies to numeric inspection cells.
            Text, dates and formulas are kept as in the template.
          </p>
        </div>

        <label class="field">
          <span>Rows to generate per sheet</span>
          <input id="autoRows" type="number" min="1" max="500" value="20">
        </label>
      `;

      $('autoReference').addEventListener('change', () => {
        $('customRange').classList.toggle(
          'hidden',
          $('autoReference').value !== 'custom'
        );
      });

    } else {
      box.innerHTML = `
        <div class="notice">
          <strong>Manual entry:</strong>
          A fresh copy will be edited. Formula cells are kept unchanged.
          Enter actual measured readings only.
        </div>

        <label class="field">
          <span>Inspection date (optional)</span>
          <input id="manualDate" type="date">
        </label>

        <p class="help">
          After selecting an item, click “Load Manual Entry”
          to open the editable cells from its workbook.
        </p>

        <div class="actions">
          <button type="button" class="secondary" id="loadManual">
            Load Manual Entry
          </button>
        </div>

        <div id="manualEditor"></div>
      `;

      $('loadManual').addEventListener('click', loadManualEditor);
    }
  }

  async function fetchTemplate() {
    if (!state.selected) {
      throw new Error('Please select an item/template first.');
    }

    const response = await fetch(state.selected.file);

    if (!response.ok) {
      throw new Error(`Template file not found: ${state.selected.file}`);
    }

    return await response.arrayBuffer();
  }

  async function downloadOriginal() {
    try {
      setStatus('Downloading original template...');

      const bytes = await fetchTemplate();

      downloadBlob(
        new Blob([bytes], {
          type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        }),
        state.selected.file.split('/').pop()
      );

      setStatus('Original template downloaded. No changes were made.');

    } catch (e) {
      setStatus(e.message, true);
    }
  }

  async function readWorkbook() {
    if (!window.ExcelJS) {
      throw new Error(
        'ExcelJS library load nahi hui. Internet connection check karein.'
      );
    }

    const bytes = await fetchTemplate();

    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(bytes);

    return wb;
  }

  function cellValue(cell) {
    if (cell.value && typeof cell.value === 'object') {
      if (cell.value.text) return cell.value.text;

      if (cell.value.richText) {
        return cell.value.richText.map(x => x.text).join('');
      }

      if (cell.value.result !== undefined) {
        return cell.value.result;
      }
    }

    return cell.value == null ? '' : cell.value;
  }

  function usedRows(sheet) {
    const rows = [];

    sheet.eachRow({ includeEmpty: false }, (row, n) => {
      if (n > 1) rows.push(n);
    });

    return rows;
  }

  function renderEditor(wb) {
    const root = $('manualEditor');
    root.innerHTML = '';

    wb.eachSheet((sheet) => {
      const rows = usedRows(sheet);

      if (!rows.length) return;

      const wrap = document.createElement('div');
      wrap.className = 'notice';

      const heading = document.createElement('strong');
      heading.textContent = `Sheet: ${sheet.name}`;

      wrap.appendChild(heading);

      const tableWrap = document.createElement('div');
      tableWrap.style.overflowX = 'auto';

      const table = document.createElement('table');

      table.style.cssText =
        'border-collapse:collapse;width:100%;font-size:12px;background:#fff;margin-top:10px';

      const header = document.createElement('tr');

      for (let c = 1; c <= sheet.columnCount; c++) {
        const th = document.createElement('th');

        th.textContent = String(
          cellValue(sheet.getRow(1).getCell(c)) || `Column ${c}`
        );

        th.style.cssText =
          'border:1px solid #dfe7ef;padding:7px;background:#edf3f8;text-align:left';

        header.appendChild(th);
      }

      table.appendChild(header);

      rows.forEach(r => {
        const tr = document.createElement('tr');
        const row = sheet.getRow(r);

        for (let c = 1; c <= sheet.columnCount; c++) {
          const cell = row.getCell(c);
          const td = document.createElement('td');

          td.style.cssText =
            'border:1px solid #dfe7ef;padding:4px;min-width:95px';

          if (
            cell.value &&
            typeof cell.value === 'object' &&
            cell.value.formula
          ) {
            td.textContent = '[Formula]';
            td.title = cell.value.formula;
            td.style.color = '#8492a6';

          } else {
            const input = document.createElement('input');

            input.type = 'text';
            input.value = String(cellValue(cell));

            input.dataset.sheet = sheet.name;
            input.dataset.row = r;
            input.dataset.col = c;

            input.style.cssText =
              'width:100%;min-width:85px;border:1px solid #d3dde7;border-radius:5px;padding:6px;font:inherit';

            input.addEventListener('input', () => {
              state.edited.set(
                `${sheet.name}|${r}|${c}`,
                input.value
              );
            });

            td.appendChild(input);
          }

          tr.appendChild(td);
        }

        table.appendChild(tr);
      });

      tableWrap.appendChild(table);
      wrap.appendChild(tableWrap);
      root.appendChild(wrap);
    });

    if (!root.children.length) {
      root.textContent = 'Is template mein editable data rows nahi mile.';
    }
  }

  async function loadManualEditor() {
    try {
      setStatus('Opening workbook for manual entry...');

      const wb = await readWorkbook();

      state.workbook = wb;
      state.edited.clear();

      renderEditor(wb);

      setStatus(
        'Manual entry loaded. Fill actual readings, then click Download Manual Excel.'
      );

    } catch (e) {
      setStatus(e.message, true);
    }
  }

  function parseInputValue(old, value) {
    if (value === '') return null;

    if (
      typeof old === 'number' ||
      (
        typeof old === 'string' &&
        old.trim() !== '' &&
        !Number.isNaN(Number(old))
      )
    ) {
      const n = Number(value);
      return Number.isFinite(n) ? n : value;
    }

    return value;
  }

  async function makeManual() {
    try {
      if (!state.workbook) {
        await loadManualEditor();
      }

      if (!state.workbook) return;

      for (const [key, value] of state.edited) {
        const [sheetName, row, col] = key.split('|');

        const cell = state.workbook
          .getWorksheet(sheetName)
          .getRow(Number(row))
          .getCell(Number(col));

        cell.value = parseInputValue(cell.value, value);
      }

      const date = $('manualDate')?.value;

      if (date) {
        state.workbook.eachSheet(s => {
          const h = s.getRow(1);

          for (let c = 1; c <= s.columnCount; c++) {
            if (
              String(cellValue(h.getCell(c))).toLowerCase() === 'date'
            ) {
              s.getRow(2).getCell(c).value =
                new Date(date + 'T00:00:00');

              break;
            }
          }
        });
      }

      state.workbook.calcProperties.fullCalcOnLoad = true;
      state.workbook.calcProperties.forceFullCalc = true;

      const out = await state.workbook.xlsx.writeBuffer();

      downloadBlob(
        new Blob([out], {
          type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        }),
        `MANUAL_${safeName(state.selected.name)}.xlsx`
      );

      setStatus(
        'Manual report downloaded. Original template remains unchanged.'
      );

    } catch (e) {
      setStatus(e.message, true);
    }
  }

  function randomBetween(min, max) {
    return min + Math.random() * (max - min);
  }

  async function makeAutomatic() {
    try {
      setStatus('Generating synthetic test report...');

      const wb = await readWorkbook();

      const custom = $('autoReference')?.value === 'custom';

      const cmin = Number($('customMin')?.value);
      const cmax = Number($('customMax')?.value);

      if (
        custom &&
        (
          !Number.isFinite(cmin) ||
          !Number.isFinite(cmax) ||
          cmin > cmax
        )
      ) {
        throw new Error(
          'Custom minimum aur maximum range sahi enter karein.'
        );
      }

      const wanted = Math.max(
        1,
        Math.min(500, Number($('autoRows')?.value) || 20)
      );

      wb.eachSheet(sheet => {
        const sampleRows = usedRows(sheet);

        if (!sampleRows.length) return;

        const header = sheet.getRow(1);
        const first = sampleRows[0];

        const numericCols = [];

        for (let c = 1; c <= sheet.columnCount; c++) {
          const vals = sampleRows
            .map(r => sheet.getRow(r).getCell(c))
            .filter(cell => typeof cell.value === 'number')
            .map(cell => cell.value);

          if (vals.length) {
            numericCols.push({
              c,
              min: Math.min(...vals),
              max: Math.max(...vals)
            });
          }
        }

        const baseRow = sheet.getRow(first);
        const lastCol = Math.max(sheet.columnCount, 1);

        for (let i = 0; i < wanted; i++) {
          const target = sheet.getRow(first + i);

          if (i > 0 && !target.hasValues) {
            baseRow.eachCell(
              { includeEmpty: true },
              (cell, col) => {
                const t = target.getCell(col);

                if (cell.style) {
                  t.style = JSON.parse(JSON.stringify(cell.style));
                }

                if (cell.numFmt) {
                  t.numFmt = cell.numFmt;
                }
              }
            );
          }

          for (let c = 1; c <= lastCol; c++) {
            const cell = target.getCell(c);

            if (
              cell.value &&
              typeof cell.value === 'object' &&
              cell.value.formula
            ) {
              continue;
            }

            if (
              c === 1 &&
              String(cellValue(header.getCell(c)))
                .toLowerCase()
                .includes('sr')
            ) {
              cell.value = i + 1;
              continue;
            }

            if (typeof cell.value === 'number') {
              const ref = numericCols.find(x => x.c === c);

              if (!ref) continue;

              const lo = custom ? cmin : ref.min;
              const hi = custom ? cmax : ref.max;

              const value = lo === hi
                ? lo
                : randomBetween(lo, hi);

              cell.value = Number(value.toFixed(2));
            }
          }
        }
      });

      wb.calcProperties.fullCalcOnLoad = true;
      wb.calcProperties.forceFullCalc = true;

      const out = await wb.xlsx.writeBuffer();

      downloadBlob(
        new Blob([out], {
          type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        }),
        `SYNTHETIC_TEST_${safeName(state.selected.name)}.xlsx`
      );

      setStatus(
        'Synthetic test report downloaded. File name clearly marks it as SYNTHETIC TEST DATA. Do not use as actual QC record.'
      );

    } catch (e) {
      setStatus(e.message, true);
    }
  }

  function mainAction() {
    if (state.mode === 'demo') {
      downloadOriginal();
    } else if (state.mode === 'automatic') {
      makeAutomatic();
    } else {
      makeManual();
    }
  }

  document.addEventListener('DOMContentLoaded', () => {
    $('categorySelect')?.addEventListener('change', fillItems);

    $('itemSelect')?.addEventListener('change', () => {
      const i = Number($('itemSelect').value);

      state.selected =
        Number.isInteger(i) ? state.templates[i] : null;

      updateButtons();

      setStatus(
        state.selected
          ? `Selected: ${state.selected.name}`
          : 'Select an item/template.'
      );
    });

    document.querySelectorAll('.mode').forEach(b => {
      b.addEventListener('click', () => setMode(b.dataset.mode));
    });

    $('mainAction')?.addEventListener('click', mainAction);
    $('downloadOriginal')?.addEventListener('click', downloadOriginal);

    setMode('demo');
    loadManifest();
  });
})();
