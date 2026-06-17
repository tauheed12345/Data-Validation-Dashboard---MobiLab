/**
 * LabLens · script.js  (merged v2)
 * ─────────────────────────────────────────────────────
 * Merges the original JS frontend logic with the Python
 * lab_validator.py logic:
 *
 *   ✔ Flexible column alias detection (COL_ALIASES)
 *   ✔ Substring-based test-name factor matching
 *   ✔ Derived parameter computation per Booking ID group
 *       — Globulin, A/G ratio
 *       — VLDL, HDL, LDL/HDL, Chol/HDL
 *       — Urea(BUN), BUN/Creatinine
 *       — SGOT/SGPT
 *   ✔ Two-tab output: Main Results + Derived Parameters
 *   ✔ Export to Excel with two sheets
 *
 * All processing is fully client-side (no backend).
 * ─────────────────────────────────────────────────────
 */

/* ══════════════════════════════════════════════════════
   1. FACTOR TABLE
   Keys are substrings to match against normalised test
   names (mirrors Python's "if key in name" logic).
   Order matters for overlapping keys (more specific first).
══════════════════════════════════════════════════════ */
const FACTORS = {
  "albumin":       [10.69,    0],
  "bilirubin total":[13.25,   0.17],
  "haemoglobin":   [44.49,   0],
  "triglyceride":  [852.68,  0],
  "ldl":           [320.97, -13.27],  // ← move UP before cholesterol
  "cholesterol":   [734.83,  0],
  "uric acid":     [79.75,   0],
  "creatinine":    [15.70,  -0.24],
  "total protein": [16.44,   0.9],
  "glucose":       [345.91,  0],
  "urea":          [678,     0],
  "sgpt":          [5084,   -9.04],
  "sgot":          [4715,   -6.08],
};

/* ══════════════════════════════════════════════════════
   2. COLUMN ALIASES  (normalised header → canonical name)
   Mirrors COL_ALIASES from the Python script.
   Allows flexible / misspelled / abbreviated column names.
══════════════════════════════════════════════════════ */
const COL_ALIASES = {
  // identity
  "device id":        "Device ID",
  "deviceid":         "Device ID",
  "device":           "Device ID",
  "performed by":     "Performed By",
  "performedby":      "Performed By",
  "operator":         "Performed By",
  "business name":    "Business Name",
  "businessname":     "Business Name",
  "business":         "Business Name",
  "clinic name":      "Clinic Name",
  "clinicname":       "Clinic Name",
  "clinic":           "Clinic Name",
  // date / booking
  "test date/time":   "Test Date/Time",
  "test date":        "Test Date/Time",
  "testdatetime":     "Test Date/Time",
  "datetime":         "Test Date/Time",
  "date/time":        "Test Date/Time",
  "date":             "Test Date/Time",
  "booking id":       "Booking ID",
  "bookingid":        "Booking ID",
  "booking":          "Booking ID",
  "sample id":        "Sample ID",
  "sampleid":         "Sample ID",
  "sample":           "Sample ID",
  // test
  "test name":        "Test Name",
  "testname":         "Test Name",
  "test":             "Test Name",
  "test method":      "Test Method",
  "testmethod":       "Test Method",
  // readings
  "blank readings":   "Blank Readings",
  "blank reading":    "Blank Readings",
  "blankreadings":    "Blank Readings",
  "blank":            "Blank Readings",
  "blank modal":      "Blank Modal",
  "blankmodal":       "Blank Modal",
  "sample reading":   "Sample Reading",
  "sample readings":  "Sample Reading",
  "samplereading":    "Sample Reading",
  "test modal":       "Sample Modal",   // Python's "Test modal" → our "Sample Modal"
  "testmodal":        "Sample Modal",
  "sample modal":     "Sample Modal",
  // absorbance / result
  "absorbance":       "Absorbance",
  "abs":              "Absorbance",
  "result":           "Result",
  "calc. abs.":       "Calc Abs",
  "calc abs":         "Calc Abs",
  "calc.abs.":        "Calc Abs",
  "calc. result":     "Calc Result",
  "calc result":      "Calc Result",
  "calc.result":      "Calc Result",
  // limits
  "normal range":     "Normal Range",
  "normalrange":      "Normal Range",
  "critical limit":   "Critical Limit",
  "criticallimit":    "Critical Limit",
  "flag critical":    "Flag Critical",
  "detection limit":  "Detection Limit",
  "detectionlimit":   "Detection Limit",
  "flag detection":   "Flag Detection",
};

/* ══════════════════════════════════════════════════════
   3. OUTPUT COLUMN DEFINITIONS
══════════════════════════════════════════════════════ */

/** Columns displayed and exported in Main Results sheet */
const OUTPUT_COLS = [
  "Device ID", "Performed By", "Business Name", "Clinic Name",
  "Test Date/Time", "Booking ID", "Sample ID", "Test Name",
  "Blank Readings", "Blank Modal", "Sample Reading", "Sample Modal",
  "Absorbance", "Calc Abs", "Result", "Calc Result",
  "Normal Range", "Critical Limit", "Detection Limit",
];

/** Computed columns (highlighted blue in table) */
const COMPUTED_COLS = new Set(["Blank Modal", "Sample Modal", "Calc Abs", "Calc Result"]);

/** Derived parameters sheet columns (identity + all computed derivations) */
const DERIVED_ID_COLS = ["Booking ID", "Sample ID"];
const DERIVED_PARAM_KEYS = [
  "globulin", "a/g", "vldl", "hdl", "ldl/hdl", "chol/hdl",
  "urea(bun)", "bun/creatinine", "sgot/sgpt",
];

/* ══════════════════════════════════════════════════════
   4. APPLICATION STATE
══════════════════════════════════════════════════════ */
let rawRows       = [];   // raw parsed rows (after alias mapping)
let processedRows = [];   // main result rows
let derivedRows   = [];   // one entry per Booking ID group

/* ══════════════════════════════════════════════════════
   5. DOM REFERENCES
══════════════════════════════════════════════════════ */
const dropZone           = document.getElementById('dropZone');
const fileInput          = document.getElementById('fileInput');
const fileNameEl         = document.getElementById('fileName');
const colMapInfo         = document.getElementById('colMapInfo');
const rawSection         = document.getElementById('rawSection');
const rawTableWrap       = document.getElementById('rawTableWrap');
const processBtn         = document.getElementById('processBtn');
const errorSection       = document.getElementById('errorSection');
const errorList          = document.getElementById('errorList');
const processedSection   = document.getElementById('processedSection');
const processedTableWrap = document.getElementById('processedTableWrap');
const processedCount     = document.getElementById('processedCount');
const derivedTableWrap   = document.getElementById('derivedTableWrap');
const derivedCount       = document.getElementById('derivedCount');
const exportBtn          = document.getElementById('exportBtn');

/* ══════════════════════════════════════════════════════
   6. TAB SWITCHING
══════════════════════════════════════════════════════ */
document.querySelectorAll('.tab-btn').forEach(btn => {
  btn.addEventListener('click', () => {
    document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
    document.querySelectorAll('.tab-panel').forEach(p => p.classList.remove('active'));
    btn.classList.add('active');
    document.getElementById(btn.dataset.tab).classList.add('active');
  });
});

/* ══════════════════════════════════════════════════════
   7. FILE UPLOAD & DRAG-DROP
══════════════════════════════════════════════════════ */
dropZone.addEventListener('click', () => fileInput.click());

dropZone.addEventListener('dragover', (e) => {
  e.preventDefault();
  dropZone.classList.add('dragover');
});
dropZone.addEventListener('dragleave', () => dropZone.classList.remove('dragover'));

dropZone.addEventListener('drop', (e) => {
  e.preventDefault();
  dropZone.classList.remove('dragover');
  const file = e.dataTransfer.files[0];
  if (file) handleFile(file);
});

fileInput.addEventListener('change', () => {
  if (fileInput.files[0]) handleFile(fileInput.files[0]);
});

/**
 * Entry point: read file with SheetJS, apply column alias mapping.
 * @param {File} file
 */
function handleFile(file) {
  console.log(`[Mobilab Clinical Validator V5] File selected: ${file.name} (${file.size} bytes)`);
  fileNameEl.textContent = file.name;

  const reader = new FileReader();
  reader.onload = (e) => {
    try {
      const data     = new Uint8Array(e.target.result);
      const workbook = XLSX.read(data, { type: 'array', cellDates: true });
      const sheet    = workbook.Sheets[workbook.SheetNames[0]];

      // Parse to array of objects (first row = headers)
      const parsed = XLSX.utils.sheet_to_json(sheet, { defval: '', raw: false });
      console.log(`[LabLens] Parsed ${parsed.length} rows from sheet "${workbook.SheetNames[0]}"`);

      // ── Apply column alias mapping ──
      const { mappedRows, mappingReport, unmappedCols } = applyColumnAliases(parsed);
      rawRows = mappedRows;

      console.log('[LabLens] Column mapping:', mappingReport);
      if (unmappedCols.length) console.warn('[LabLens] Unmapped columns:', unmappedCols);

      // Show mapping info in UI
      const mapped = Object.keys(mappingReport).length;
      colMapInfo.textContent = `${mapped} column(s) auto-detected` +
        (unmappedCols.length ? ` · ${unmappedCols.length} unrecognised` : '');

      renderRawTable(rawRows);
      rawSection.style.display     = 'block';
      errorSection.style.display   = 'none';
      processedSection.style.display = 'none';
      rawSection.scrollIntoView({ behavior: 'smooth', block: 'start' });
    } catch (err) {
      console.error('[LabLens] File parse error:', err);
      alert('Could not parse file. Please ensure it is a valid .xlsx or .csv.');
    }
  };
  reader.readAsArrayBuffer(file);
}

/* ══════════════════════════════════════════════════════
   8. COLUMN ALIAS DETECTION  (mirrors Python detect_columns)
══════════════════════════════════════════════════════ */

/**
 * Normalise a column header: lowercase, trim, collapse spaces.
 * @param {string} col
 * @returns {string}
 */
function normaliseCol(col) {
  return String(col).toLowerCase().replace(/\s+/g, ' ').trim();
}

/**
 * Map raw column names to canonical names via COL_ALIASES.
 * Columns not in the alias table are kept as-is.
 * @param {Object[]} rows
 * @returns {{ mappedRows: Object[], mappingReport: Object, unmappedCols: string[] }}
 */
function applyColumnAliases(rows) {
  if (!rows.length) return { mappedRows: [], mappingReport: {}, unmappedCols: [] };

  const rawCols     = Object.keys(rows[0]);
  const mappingReport = {};   // rawCol → canonicalCol
  const unmappedCols  = [];

  rawCols.forEach(rc => {
    const key = normaliseCol(rc);
    if (COL_ALIASES[key]) {
      mappingReport[rc] = COL_ALIASES[key];
    } else {
      unmappedCols.push(rc);
    }
  });

  const mappedRows = rows.map(row => {
    const out = {};
    Object.keys(row).forEach(k => {
      const canonical = mappingReport[k] || k;
      // Trim string values
      out[canonical] = typeof row[k] === 'string' ? row[k].trim() : row[k];
    });
    return out;
  });

  return { mappedRows, mappingReport, unmappedCols };
}

/* ══════════════════════════════════════════════════════
   9. RAW TABLE PREVIEW
══════════════════════════════════════════════════════ */

function renderRawTable(rows) {
  if (!rows.length) {
    rawTableWrap.innerHTML = '<p style="padding:16px;color:var(--text-muted)">No data found.</p>';
    return;
  }
  const preview = rows.slice(0, 10);
  const headers = Object.keys(preview[0]);
  rawTableWrap.innerHTML = buildTable(headers, preview.map(r => headers.map(h => r[h] ?? '')));
}

/* ══════════════════════════════════════════════════════
   10. PROCESS BUTTON
══════════════════════════════════════════════════════ */
processBtn.addEventListener('click', () => {
  const { errors, results, derived } = validateAndProcess(rawRows);

  // ── Errors / warnings ──
  errorList.innerHTML = '';
  if (errors.length) {
    errors.forEach(msg => {
      const li = document.createElement('li');
      li.textContent = msg;
      errorList.appendChild(li);
    });
    errorSection.style.display = 'block';
  } else {
    errorSection.style.display = 'none';
  }

  // ── Main results table ──
  processedRows = results;
  derivedRows   = derived;

  renderProcessedTable(processedRows);
  renderDerivedTable(derivedRows);

  processedSection.style.display = 'block';
  processedSection.scrollIntoView({ behavior: 'smooth', block: 'start' });

  console.log(`[LabLens] Done. ${results.length} rows · ${derived.length} booking groups · ${errors.length} warnings.`);
});

/* ══════════════════════════════════════════════════════
   11. VALIDATION & MAIN CALCULATION
══════════════════════════════════════════════════════ */

/**
 * Two-pass processing:
 *   Pass 1 – group blank/sample readings by (Sample ID × Test Name)
 *             for modal/median computation.
 *   Pass 2 – compute Calc Abs, Calc Result per row;
 *             accumulate calc results per Booking ID for derived params.
 *
 * @param {Object[]} rows
 * @returns {{ errors: string[], results: Object[], derived: Object[] }}
 */
function validateAndProcess(rows) {
  const errors  = [];
  const results = [];

  /* ── Pass 1: collect readings per (SampleID × TestName) group ── */
  const readingGroups = {}; // key → { blanks[], samples[] }

  rows.forEach((row, idx) => {
    const testName = normaliseTestName(row['Test Name'] || '');
    const key = `${String(row['Sample ID'] || '').trim()}__${testName}`;
    if (!readingGroups[key]) readingGroups[key] = { blanks: [], samples: [] };

    readingGroups[key].blanks.push(...parseReadings(row['Blank Readings']));
    readingGroups[key].samples.push(...parseReadings(row['Sample Reading']));
  });

  /* ── Booking ID groups for derived parameters ── */
  // bookingCalcResults: bookingId → { normTestName: calcResultValue }
  const bookingCalcResults = {};
  // bookingMeta: bookingId → { 'Sample ID': ..., 'Test Name': first seen }
  const bookingMeta        = {};

  /* ── Pass 2: per-row calculations ── */
  rows.forEach((row, idx) => {
    const rowNum   = idx + 2; // 1-indexed + header offset
    const testName = normaliseTestName(row['Test Name'] || '');
    const key      = `${String(row['Sample ID'] || '').trim()}__${testName}`;

    const blanks  = parseReadings(row['Blank Readings']);
    const samples = parseReadings(row['Sample Reading']);

    // ── Validation ──
    if (!row['Test Name'] || String(row['Test Name']).trim() === '') {
      errors.push(`Row ${rowNum}: Missing "Test Name".`);
    } else if (!getFactor(testName)) {
      errors.push(`Row ${rowNum}: Unknown test name "${row['Test Name']}" — no matching factor.`);
    }
    if (blanks.length  === 0) errors.push(`Row ${rowNum}: Missing / unparseable "Blank Readings".`);
    if (samples.length === 0) errors.push(`Row ${rowNum}: Missing / unparseable "Sample Reading".`);
    samples.forEach((s, i) => {
      if (s === 0) errors.push(`Row ${rowNum}: Sample Reading[${i}] = 0 → division by zero.`);
    });

    // ── Modal / median for group ──
    const g = readingGroups[key];
    const blankModal  = g.blanks.length  ? getModalOrMedian(g.blanks)  : null;
    const sampleModal = g.samples.length ? getModalOrMedian(g.samples) : null;

    // ── Per-row representative reading (first value) ──
    const blankVal  = blanks.length  ? blanks[0]  : NaN;
    const sampleVal = samples.length ? samples[0] : NaN;

    // ── Calc Abs = log10(blank / sample) ──
    let calcAbs    = null;
    let calcResult = null;

    if (!isNaN(blankVal) && !isNaN(sampleVal) && blankVal > 0 && sampleVal > 0) {
      calcAbs = Math.log10(blankVal / sampleVal);

      const factorEntry = getFactor(testName);
      if (factorEntry) {
        const [factor, offset] = factorEntry;
        calcResult = calcAbs * factor + offset;
      }
    }

    // ── Accumulate calc results per Booking ID ──
    const bookingId = String(row['Booking ID'] || '').trim();
    if (bookingId) {
      if (!bookingCalcResults[bookingId]) bookingCalcResults[bookingId] = {};
      if (!bookingMeta[bookingId]) {
        bookingMeta[bookingId] = {
          'Booking ID': bookingId,
          'Sample ID':  String(row['Sample ID'] || '').trim(),
        };
      }
      if (calcResult !== null && testName) {
        bookingCalcResults[bookingId][testName] = calcResult;
      }
    }

    // ── Build output row ──
    results.push({
      'Device ID':       row['Device ID']      || '',
      'Performed By':    row['Performed By']   || '',
      'Business Name':   row['Business Name']  || '',
      'Clinic Name':     row['Clinic Name']    || '',
      'Test Date/Time':  row['Test Date/Time'] || '',
      'Booking ID':      row['Booking ID']     || '',
      'Sample ID':       row['Sample ID']      || '',
      'Test Name':       row['Test Name']      || '',
      'Blank Readings':  row['Blank Readings'] || '',
      'Blank Modal':     blankModal  !== null ? blankModal  : '',
      'Sample Reading':  row['Sample Reading'] || '',
      'Sample Modal':    sampleModal !== null ? sampleModal : '',
      'Absorbance':      safeRound4(row['Absorbance']),
      'Calc Abs':        calcAbs    !== null ? round4(calcAbs)    : 'ERROR',
      'Result':          fmtNum(row['Result']),
      'Calc Result':     calcResult !== null ? fmtNum(calcResult) : 'ERROR',
      'Normal Range':    row['Normal Range']    || '',
      'Critical Limit':  row['Critical Limit']  || '',
      'Detection Limit': row['Detection Limit'] || '',
      // internal flag
      _hasError: calcAbs === null || calcResult === null,
    });
  });

  /* ── Compute derived parameters per Booking ID ── */
  const derived = [];
  Object.keys(bookingCalcResults).forEach(bookingId => {
    const calcMap = bookingCalcResults[bookingId]; // normTestName → value
    const meta    = bookingMeta[bookingId];
    const params  = computeDerived(calcMap);
    derived.push({ ...meta, ...params });
  });

  return { errors, results, derived };
}

/* ══════════════════════════════════════════════════════
   12. FACTOR LOOKUP  (substring match — mirrors Python)
   Returns [factor, offset] or null if no match found.
══════════════════════════════════════════════════════ */

/**
 * Find a factor entry whose key appears as a substring of testName.
 * Iterates FACTORS in definition order (more specific keys first).
 * @param {string} testName  Already normalised (lowercase, trimmed)
 * @returns {[number, number] | null}
 */
function getFactor(testName) {
  for (const key of Object.keys(FACTORS)) {
    if (testName.includes(key)) return FACTORS[key];
  }
  return null;
}

/* ══════════════════════════════════════════════════════
   13. DERIVED PARAMETER COMPUTATION  (mirrors Python compute_derived)
   Input: map of { normTestName → calcResultValue }
   Output: { paramName → value | null }
══════════════════════════════════════════════════════ */

/**
 * Helper: find the first value in calcMap whose key contains `substring`.
 * @param {Object} calcMap
 * @param {string} substring
 * @returns {number | null}
 */
function getFromMap(calcMap, substring) {
  for (const key of Object.keys(calcMap)) {
    if (key.includes(substring)) return calcMap[key];
  }
  return null;
}

/**
 * Compute all derived lab parameters for one Booking ID group.
 * @param {Object} calcMap  { normTestName → calcResultValue }
 * @returns {Object}  { paramName → rounded_value | null }
 */
function computeDerived(calcMap) {
  const albumin    = getFromMap(calcMap, 'albumin');
  const totalProt  = getFromMap(calcMap, 'total protein');
  const trigly     = getFromMap(calcMap, 'triglyceride');
  const chol       = getFromMap(calcMap, 'cholesterol');
  const ldl        = getFromMap(calcMap, 'ldl');
  const urea       = getFromMap(calcMap, 'urea');
  const creatinine = getFromMap(calcMap, 'creatinine');
  const sgpt       = getFromMap(calcMap, 'sgpt');
  const sgot       = getFromMap(calcMap, 'sgot');

  const d = {};

  // ── Protein fractions ──
  if (albumin !== null && totalProt !== null) {
    const globulin = totalProt - albumin;
    d['globulin'] = round4(globulin);
    if (globulin !== 0) {
      d['a/g'] = round4(albumin / globulin);
    }
  }

  // ── Lipid panel ──
  if (trigly !== null) {
    const vldl = trigly / 5;
    d['vldl'] = round4(vldl);

    if (chol !== null && ldl !== null) {
      const hdl = chol - ldl - vldl;
      d['hdl'] = round4(hdl);
      if (hdl !== 0) {
        d['ldl/hdl']  = round4(ldl / hdl);
        d['chol/hdl'] = round4(chol / hdl);
      }
    }
  }

  // ── Renal function ──
  if (urea !== null) {
    const bun = urea * (28 / 60);
    d['urea(bun)'] = round4(bun);
    if (creatinine !== null && creatinine !== 0) {
      d['bun/creatinine'] = round4(bun / creatinine);
    }
  }

  // ── Liver function ratio ──
  if (sgot !== null && sgpt !== null && sgpt !== 0) {
    d['sgot/sgpt'] = round4(sgot / sgpt);
  }

  return d;
}

/* ══════════════════════════════════════════════════════
   14. TABLE RENDERERS
══════════════════════════════════════════════════════ */

/** Render main processed results table */
function renderProcessedTable(rows) {
  const total = rows.length;
  const errors = rows.filter(r => r._hasError).length;
  processedCount.textContent =
    `${total} row(s) processed · ${total - errors} successful · ${errors} with errors`;

  if (!total) {
    processedTableWrap.innerHTML = '<p style="padding:16px;color:var(--text-muted)">No results to display.</p>';
    return;
  }

  let html = '<table><thead><tr>';
  OUTPUT_COLS.forEach(col => { html += `<th>${escHtml(col)}</th>`; });
  html += '</tr></thead><tbody>';

  rows.forEach(row => {
    html += row._hasError ? '<tr class="row-error">' : '<tr>';
    OUTPUT_COLS.forEach(col => {
      const val   = row[col] ?? '';
      const isNum = typeof val === 'number' || (val !== '' && !isNaN(parseFloat(val)));
      const cls   = [
        isNum           ? 'num'      : '',
        COMPUTED_COLS.has(col) ? 'computed' : '',
      ].filter(Boolean).join(' ');
      html += `<td${cls ? ` class="${cls}"` : ''}>${escHtml(String(val))}</td>`;
    });
    html += '</tr>';
  });

  html += '</tbody></table>';
  processedTableWrap.innerHTML = html;
}

/** Render derived parameters table */
function renderDerivedTable(rows) {
  if (!rows.length) {
    derivedCount.textContent  = 'No derived parameters computed (requires Booking ID grouping).';
    derivedTableWrap.innerHTML = '';
    return;
  }

  // Collect all param keys present across all groups
  const presentKeys = DERIVED_PARAM_KEYS.filter(k =>
    rows.some(r => r[k] !== undefined && r[k] !== null)
  );

  derivedCount.textContent = `${rows.length} booking group(s) · ${presentKeys.length} parameter(s) computed`;

  const headers = [...DERIVED_ID_COLS, ...presentKeys];

  let html = '<table><thead><tr>';
  headers.forEach(h => { html += `<th>${escHtml(h.toUpperCase())}</th>`; });
  html += '</tr></thead><tbody>';

  rows.forEach(row => {
    html += '<tr>';
    DERIVED_ID_COLS.forEach(col => {
      html += `<td>${escHtml(String(row[col] ?? ''))}</td>`;
    });
    presentKeys.forEach(key => {
      const val = row[key];
      const display = val !== undefined && val !== null ? fmtNum(val) : '—';
      const cls = val !== undefined && val !== null ? 'derived-val num' : '';
      html += `<td${cls ? ` class="${cls}"` : ''}>${escHtml(String(display))}</td>`;
    });
    html += '</tr>';
  });

  html += '</tbody></table>';
  derivedTableWrap.innerHTML = html;
}

/* ══════════════════════════════════════════════════════
   15. EXPORT TO EXCEL  (two sheets)
══════════════════════════════════════════════════════ */

exportBtn.addEventListener('click', () => {
  if (!processedRows.length) { alert('No processed data to export.'); return; }

  const wb = XLSX.utils.book_new();

  // ── Sheet 1: Main Results ──
  const mainData = processedRows.map(r => {
    const out = {};
    OUTPUT_COLS.forEach(col => { out[col] = r[col] ?? ''; });
    return out;
  });
  const ws1 = XLSX.utils.json_to_sheet(mainData, { header: OUTPUT_COLS });
  styleHeaderRow(ws1, OUTPUT_COLS.length);
  ws1['!cols'] = OUTPUT_COLS.map(col => ({ wch: Math.max(col.length + 2, 14) }));
  XLSX.utils.book_append_sheet(wb, ws1, 'Processed Results');

  // ── Sheet 2: Derived Parameters ──
  if (derivedRows.length) {
    const presentKeys = DERIVED_PARAM_KEYS.filter(k =>
      derivedRows.some(r => r[k] !== undefined && r[k] !== null)
    );
    const derHeaders = [...DERIVED_ID_COLS, ...presentKeys];

    const derData = derivedRows.map(r => {
      const out = {};
      derHeaders.forEach(h => { out[h] = r[h] !== undefined ? r[h] : ''; });
      return out;
    });

    const ws2 = XLSX.utils.json_to_sheet(derData, { header: derHeaders });
    styleHeaderRow(ws2, derHeaders.length);
    ws2['!cols'] = derHeaders.map(h => ({ wch: Math.max(h.length + 2, 14) }));
    XLSX.utils.book_append_sheet(wb, ws2, 'Derived Parameters');
  }

  const timestamp = new Date().toISOString().replace(/[:.]/g, '-').slice(0, 19);
  XLSX.writeFile(wb, `LabLens_${timestamp}.xlsx`);
  console.log('[LabLens] Export complete.');
});

/**
 * Apply bold styling to the header row of a SheetJS worksheet.
 * @param {Object} ws   SheetJS worksheet
 * @param {number} cols Number of columns
 */
function styleHeaderRow(ws, cols) {
  for (let C = 0; C < cols; C++) {
    const addr = XLSX.utils.encode_cell({ r: 0, c: C });
    if (ws[addr]) ws[addr].s = { font: { bold: true } };
  }
}

/* ══════════════════════════════════════════════════════
   16. UTILITY FUNCTIONS
══════════════════════════════════════════════════════ */

/**
 * Normalise a test name: lowercase, collapse whitespace, trim.
 * @param {string} name
 * @returns {string}
 */
function normaliseTestName(name) {
  return String(name).toLowerCase().replace(/\s+/g, ' ').trim();
}

/**
 * Parse a readings cell which may be a number, a single numeric string,
 * or a comma/semicolon-delimited list of numbers.
 * @param {string|number} raw
 * @returns {number[]}  Array of valid finite numbers
 */
function parseReadings(raw) {
  if (raw === '' || raw === null || raw === undefined) return [];
  if (typeof raw === 'number') return isFinite(raw) ? [raw] : [];
  return String(raw)
    .split(/[,;\s]+/)
    .map(s => parseFloat(s.trim()))
    .filter(n => isFinite(n));
}

/**
 * Return the MODE of arr if any value appears > 1 time;
 * otherwise return the MEDIAN. Result is rounded to nearest integer.
 * @param {number[]} arr
 * @returns {number}
 */
function getModalOrMedian(arr) {
  if (!arr.length) return 0;

  const freq = {};
  let maxCount = 0, mode = null;

  arr.forEach(num => {
    freq[num] = (freq[num] || 0) + 1;
    if (freq[num] > maxCount) { maxCount = freq[num]; mode = num; }
  });

  if (maxCount > 1) return Math.round(mode);

  const sorted = [...arr].sort((a, b) => a - b);
  const mid    = Math.floor(sorted.length / 2);
  const median = sorted.length % 2 !== 0
    ? sorted[mid]
    : (sorted[mid - 1] + sorted[mid]) / 2;
  return Math.round(median);
}

/**
 * Round to 2 decimal places (for display / export).
 * Passes through non-numeric strings unchanged.
 * @param {*} val
 * @returns {number|string}
 */
function fmtNum(val) {
  if (val === '' || val === null || val === undefined) return '';
  const n = parseFloat(val);
  if (!isFinite(n)) return val;
  return Math.round(n * 100) / 100;
}

/**
 * Round to 4 decimal places (for derived parameters, mirrors Python).
 * @param {number} val
 * @returns {number}
 */
function round4(val) {
  return Math.round(val * 10000) / 10000;
}

/**
 * Parse and round a value to 4 decimal places.
 * Returns '' for empty / non-numeric inputs.
 * @param {*} val
 * @returns {number|string}
 */
function safeRound4(val) {
  if (val === '' || val === null || val === undefined) return '';
  const n = parseFloat(val);
  if (!isFinite(n)) return val;
  return round4(n);
}

/**
 * Escape HTML special characters to prevent XSS.
 * @param {string} str
 * @returns {string}
 */
function escHtml(str) {
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

/**
 * Build a plain HTML table from headers and a 2D array of cell values.
 * @param {string[]} headers
 * @param {Array[]}  rows
 * @returns {string}
 */
function buildTable(headers, rows) {
  let html = '<table><thead><tr>';
  headers.forEach(h => { html += `<th>${escHtml(String(h))}</th>`; });
  html += '</tr></thead><tbody>';
  rows.forEach(row => {
    html += '<tr>';
    row.forEach(cell => { html += `<td>${escHtml(String(cell ?? ''))}</td>`; });
    html += '</tr>';
  });
  html += '</tbody></table>';
  return html;
}
