(() => {
  const $ = id => document.getElementById(id);
  let workbook = null;
  let sourceName = '';
  let results = {};
  let activeSheets = [];
  let sheetCache = {};
  let installPrompt = null;
  let suggestionCounter = 0;

  const fileInput = $('fileInput');
  const filters = $('filters');
  const template = $('filterTemplate');

  const norm = v => {
    if (v === null || v === undefined) return '';
    if (v instanceof Date) return v.toISOString().split('T')[0];
    return String(v);
  };

  const cleanText = v => norm(v).trim().toLowerCase().replace(/[\s_-]+/g, ' ');

  const parseNum = v => {
    if (typeof v === 'number' && Number.isFinite(v)) return v;
    const cleaned = norm(v).replace(/[₹$,\s]/g, '');
    if (cleaned === '') return NaN;
    const n = Number(cleaned);
    return Number.isFinite(n) ? n : NaN;
  };

  function detectHeaderRow(rows) {
    let bestIdx = 0;
    let maxNonEmpty = 0;
    const limit = Math.min(rows.length, 20);
    for (let i = 0; i < limit; i++) {
      const count = rows[i].filter(cell => norm(cell).trim() !== '').length;
      if (count > maxNonEmpty) {
        maxNonEmpty = count;
        bestIdx = i;
      }
    }
    return bestIdx;
  }

  function getSheetData(name) {
    if (sheetCache[name]) return sheetCache[name];
    const sheet = workbook.Sheets[name];
    if (!sheet) return { headers: [], rows: [] };

    const rawRows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', raw: true });
    if (!rawRows.length) {
      sheetCache[name] = { headers: [], rows: [] };
      return sheetCache[name];
    }

    const headerIdx = detectHeaderRow(rawRows);
    const headerRow = rawRows[headerIdx] || [];
    const dataCandidates = rawRows.slice(headerIdx + 1).filter(r => r.some(v => norm(v).trim() !== ''));

    // Empty leading/trailing columns ko skip karna jo headers aur data dono me blank hon
    const colCount = Math.max(headerRow.length, ...dataCandidates.map(r => r.length), 0);
    const validCols = [];
    for (let c = 0; c < colCount; c++) {
      const hasHeader = norm(headerRow[c]).trim() !== '';
      const hasData = dataCandidates.some(r => norm(r[c]).trim() !== '');
      if (hasHeader || hasData) validCols.push(c);
    }

    const headers = validCols.map((c, i) => norm(headerRow[c]).trim() || `Column ${i + 1}`);
    const dataRows = dataCandidates.map(r => validCols.map(c => r[c] ?? ''));

    sheetCache[name] = { headers, rows: dataRows };
    return sheetCache[name];
  }

  function getSheetHeaders() {
    if (!workbook) return [];
    const s = $('sheetSelect').value;
    if (s === '__ALL__') {
      const all = workbook.SheetNames.map(getSheetData);
      if (!all.length) return [];
      return all[0].headers.filter(h => all.every(x => x.headers.includes(h)));
    }
    return getSheetData(s).headers;
  }

  function getUniqueValuesForColumn(colIdx) {
    if (!workbook || colIdx === '' || colIdx === null) return [];
    const idx = Number(colIdx);
    const selected = $('sheetSelect').value;
    const isAll = selected === '__ALL__';
    const commonHeaders = getSheetHeaders();
    const sheets = isAll ? workbook.SheetNames : [selected];
    const unique = new Set();

    sheets.forEach(name => {
      const data = getSheetData(name);
      const localIdx = isAll ? data.headers.indexOf(commonHeaders[idx]) : idx;
      if (localIdx < 0) return;
      for (let i = 0; i < data.rows.length; i++) {
        const val = norm(data.rows[i][localIdx]).trim();
        if (val !== '') {
          unique.add(val);
          if (unique.size >= 500) break;
        }
      }
    });

    return [...unique].sort((a, b) => a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' }));
  }

  function populateSuggestions(datalistEl, colIdx) {
    datalistEl.innerHTML = '';
    const values = getUniqueValuesForColumn(colIdx);
    const frag = document.createDocumentFragment();
    values.forEach(v => {
      const opt = document.createElement('option');
      opt.value = v;
      frag.appendChild(opt);
    });
    datalistEl.appendChild(frag);
  }

  function addRow() {
    const node = template.content.firstElementChild.cloneNode(true);
    const col = node.querySelector('.col');
    const op = node.querySelector('.op');
    const valInput = node.querySelector('.val');
    const val2Input = node.querySelector('.val2');

    // Har filter row ke liye alag datalist (auto-suggest + manual type)
    const listId = `col-suggestions-${++suggestionCounter}`;
    const datalist = document.createElement('datalist');
    datalist.id = listId;
    node.appendChild(datalist);
    valInput.setAttribute('list', listId);
    val2Input.setAttribute('list', listId);

    getSheetHeaders().forEach((h, i) => {
      const o = document.createElement('option');
      o.value = String(i);
      o.textContent = h;
      col.appendChild(o);
    });

    populateSuggestions(datalist, col.value);

    col.addEventListener('change', () => {
      populateSuggestions(datalist, col.value);
    });

    op.addEventListener('change', () => {
      const between = op.value === 'Between';
      const emptyOp = ['Is empty', 'Is not empty'].includes(op.value);
      node.querySelector('.value2').classList.toggle('hidden', !between);
      node.querySelector('.value1').classList.toggle('hidden', emptyOp);
    });

    node.querySelector('.remove').addEventListener('click', () => {
      node.remove();
      if (!filters.querySelector('.filter-row')) addRow();
    });

    filters.appendChild(node);
  }

  function updateFilterRows() {
    filters.innerHTML = '';
    addRow();
  }

  function getRules() {
    return [...filters.querySelectorAll('.filter-row')].map(r => ({
      column: r.querySelector('.col').value,
      op: r.querySelector('.op').value,
      value: r.querySelector('.val').value,
      value2: r.querySelector('.val2').value
    }));
  }

  function compare(value, rule) {
    const a = norm(value);
    const b = rule.value;
    const blank = a.trim() === '';

    if (rule.op === 'Is empty') return blank;
    if (rule.op === 'Is not empty') return !blank;
    if (b.trim() === '') return true;

    const aClean = cleanText(a);
    const bClean = cleanText(b);
    const x = parseNum(value);
    const y = parseNum(b);
    const numeric = Number.isFinite(x) && Number.isFinite(y);

    switch (rule.op) {
      case 'Contains': return aClean.includes(bClean);
      case 'Does not contain': return !aClean.includes(bClean);
      case 'Equals': return numeric ? x === y : aClean === bClean;
      case 'Does not equal': return numeric ? x !== y : aClean !== bClean;
      case 'Starts with': return aClean.startsWith(bClean);
      case 'Ends with': return aClean.endsWith(bClean);
      case 'Greater than': return numeric ? x > y : aClean > bClean;
      case 'Less than': return numeric ? x < y : aClean < bClean;
      case 'Greater than or equal': return numeric ? x >= y : aClean >= bClean;
      case 'Less than or equal': return numeric ? x <= y : aClean <= bClean;
      case 'Between': {
        const z = parseNum(rule.value2);
        return numeric && Number.isFinite(z) && x >= Math.min(y, z) && x <= Math.max(y, z);
      }
      default: return true;
    }
  }

  function filterRows(data, rules, logic) {
    return data.rows.filter(row => {
      const checks = rules.map(r => compare(row[r.colIndex], r));
      return logic === 'OR' ? checks.some(Boolean) : checks.every(Boolean);
    });
  }

  function showPreview(headers, rows) {
    const thead = $('preview').querySelector('thead');
    const tbody = $('preview').querySelector('tbody');
    thead.innerHTML = '';
    tbody.innerHTML = '';

    const trHead = document.createElement('tr');
    headers.forEach(h => {
      const th = document.createElement('th');
      th.textContent = h;
      trHead.appendChild(th);
    });
    thead.appendChild(trHead);

    rows.slice(0, 100).forEach(row => {
      const tr = document.createElement('tr');
      headers.forEach((_, i) => {
        const td = document.createElement('td');
        td.textContent = norm(row[i]);
        tr.appendChild(td);
      });
      tbody.appendChild(tr);
    });

    if (!rows.length) {
      const tr = document.createElement('tr');
      const td = document.createElement('td');
      td.colSpan = Math.max(headers.length, 1);
      td.className = 'empty';
      td.textContent = 'No rows match your filters.';
      tr.appendChild(td);
      tbody.appendChild(tr);
    }

    $('previewMeta').textContent = `${rows.length.toLocaleString()} matching rows · Showing up to 100 in preview`;
  }

  function runFilter() {
    if (!workbook) return;
    const rawRules = getRules().filter(r => r.column !== '');
    const logic = document.querySelector('input[name="logic"]:checked').value;
    const selected = $('sheetSelect').value;
    const isAll = selected === '__ALL__';
    const commonHeaders = getSheetHeaders();

    activeSheets = isAll ? workbook.SheetNames : [selected];
    results = {};
    let total = 0;

    activeSheets.forEach(name => {
      const data = getSheetData(name);
      const localRules = rawRules
        .map(r => {
          const idx = isAll ? data.headers.indexOf(commonHeaders[Number(r.column)]) : Number(r.column);
          return { ...r, colIndex: idx };
        })
        .filter(r => r.colIndex >= 0);

      const filtered = localRules.length ? filterRows(data, localRules, logic) : data.rows;
      results[name] = { headers: data.headers, rows: filtered };
      total += filtered.length;
    });

    const first = results[activeSheets[0]];
    showPreview(first.headers, first.rows);
    $('status').textContent = `Done. ${total.toLocaleString()} matching rows across ${activeSheets.length} sheet(s).`;
    $('downloadBtn').disabled = false;
    $('settingsBtn').disabled = false;
  }

  fileInput.addEventListener('change', async e => {
    const file = e.target.files[0];
    if (!file) return;
    try {
      if (!window.XLSX) throw new Error('Excel reader is still loading. Please wait a moment and try again.');
      const bytes = await file.arrayBuffer();
      workbook = XLSX.read(bytes, { type: 'array', cellDates: true });
      sheetCache = {};
      sourceName = file.name;

      $('fileInfo').textContent = `Selected: ${file.name}`;
      $('sheetSelect').innerHTML = '';

      const all = document.createElement('option');
      all.value = '__ALL__';
      all.textContent = 'All sheets';
      $('sheetSelect').appendChild(all);

      workbook.SheetNames.forEach(n => {
        const o = document.createElement('option');
        o.value = n;
        o.textContent = n;
        $('sheetSelect').appendChild(o);
      });

      $('sheetSelect').value = workbook.SheetNames[0];
      $('sheetWrap').classList.remove('hidden');
      $('addFilter').disabled = false;
      $('applyBtn').disabled = false;
      $('clearBtn').disabled = false;

      updateFilterRows();
      const d = getSheetData(workbook.SheetNames[0]);
      showPreview(d.headers, d.rows);
      $('previewMeta').textContent = `${d.rows.length.toLocaleString()} rows loaded from ${workbook.SheetNames[0]}`;
      $('status').textContent = 'File loaded. Add your filters.';
      $('downloadBtn').disabled = true;
      $('settingsBtn').disabled = true;
    } catch (err) {
      $('status').textContent = 'Could not open file: ' + err.message;
    }
  });

  $('sheetSelect').addEventListener('change', () => {
    updateFilterRows();
    const s = $('sheetSelect').value === '__ALL__' ? workbook.SheetNames[0] : $('sheetSelect').value;
    const d = getSheetData(s);
    showPreview(d.headers, d.rows);
    $('status').textContent = 'Worksheet changed. Review your filters.';
    $('downloadBtn').disabled = true;
    $('settingsBtn').disabled = true;
  });

  $('addFilter').addEventListener('click', addRow);
  $('applyBtn').addEventListener('click', runFilter);

  $('clearBtn').addEventListener('click', () => {
    updateFilterRows();
    const s = $('sheetSelect').value === '__ALL__' ? workbook.SheetNames[0] : $('sheetSelect').value;
    const d = getSheetData(s);
    showPreview(d.headers, d.rows);
    $('status').textContent = 'Filters cleared.';
    $('downloadBtn').disabled = true;
    $('settingsBtn').disabled = true;
  });

  $('downloadBtn').addEventListener('click', () => {
    if (!Object.keys(results).length) return;
    const out = XLSX.utils.book_new();
    Object.entries(results).forEach(([name, data]) => {
      const ws = XLSX.utils.aoa_to_sheet([data.headers, ...data.rows]);
      XLSX.utils.book_append_sheet(out, ws, name.slice(0, 31) || 'Sheet');
    });
    const base = sourceName.replace(/\.(xlsx|xls|xlsm|xlsb)$/i, '');
    XLSX.writeFile(out, `${base}_filtered.xlsx`);
  });

  $('settingsBtn').addEventListener('click', () => {
    const settings = {
      app: 'Excel Easy Filter',
      sourceFile: sourceName,
      worksheet: $('sheetSelect').value,
      logic: document.querySelector('input[name="logic"]:checked').value,
      filters: getRules()
    };
    const blob = new Blob([JSON.stringify(settings, null, 2)], { type: 'application/json' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = 'excel-filter-settings.json';
    a.click();
    URL.revokeObjectURL(a.href);
  });

  window.addEventListener('beforeinstallprompt', e => {
    e.preventDefault();
    installPrompt = e;
    $('installBtn').classList.remove('hidden');
  });

  $('installBtn').addEventListener('click', async () => {
    if (!installPrompt) return;
    installPrompt.prompt();
    await installPrompt.userChoice;
    installPrompt = null;
    $('installBtn').classList.add('hidden');
  });

  if ('serviceWorker' in navigator) {
    window.addEventListener('load', () => navigator.serviceWorker.register('./sw.js').catch(() => {}));
  }
})();
