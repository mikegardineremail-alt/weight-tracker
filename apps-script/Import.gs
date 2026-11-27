/**
 * Weight Tracker (Renpho) — Drive import of RENPHO Health-*.csv
 *
 * Finds the newest-modified Drive file whose title contains "RENPHO Health"
 * and whose MIME type is text/csv (Drive may keep several files with the
 * same name when the Renpho app re-saves the export — we pick the latest).
 * Optionally restrict the search to a folder named RENPHO_FOLDER_NAME
 * ('Renpho' is suggested in the README; leave blank to search all Drive).
 *
 * Rules:
 *  - Full-history exports are fine. New dates are appended. For a date
 *    already on the Data tab, only blank cells in that row are filled
 *    from the export's earliest reading; non-blank cells are never
 *    overwritten (so a Health Shortcut weight/BMI/fat row can pick up
 *    the rest later).
 *  - Earliest time on a calendar day (Australia/Perth) is the morning reading.
 *  - Append / fill only within A:V. Never write X:Y (summary block) or the chart.
 *  - Column D is written as an open-ended AVERAGEIFS (not $C$2:$C$200)
 *    and is never overwritten by a merge.
 *  - After append, A:V is sorted by date and every D formula is rewritten
 *    so row references stay correct.
 *  - Dates are written as date-only (UTC midnight) so they stay integer
 *    serials and compare equal to existing date-only cells.
 *
 * Map: export columns Date..Metabolic Age (skip No.) → sheet A:V, with
 * the 7-day formula inserted at D. Trailing 8 "target/optimal/remarks"
 * columns (often "--") are dropped.
 */
var TZ_IMP = 'Australia/Perth';
var DATA_TAB_IMP = 'Data';
var DATA_COLS_IMP = 22;
var RENPHO_TITLE_CONTAINS = 'RENPHO Health';
/** Optional folder name, e.g. 'Renpho'. Empty = search everywhere in Drive. */
var RENPHO_FOLDER_NAME = '';

var COMPOSITION_FIELDS_ = [
  'bmi', 'body_fat_pct', 'body_fat_mass',
  'muscle_pct', 'muscle_mass',
  'skeletal_muscle_pct', 'skeletal_muscle_mass',
  'bone_pct', 'bone_mass',
  'protein_pct', 'protein_mass',
  'body_water_pct', 'body_water_mass',
  'fat_free_mass', 'subcutaneous_fat_pct', 'visceral_fat',
  'bmr', 'metabolic_age'
];

/* ---------- triggers ---------- */

/** Install (or replace) a daily 7:30 Australia/Perth trigger. Run once by hand. */
function installImportTrigger() {
  var fn = 'importRenphoExports';
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === fn) ScriptApp.deleteTrigger(triggers[i]);
  }
  ScriptApp.newTrigger(fn)
    .timeBased()
    .atHour(7)
    .nearMinute(30)
    .everyDays(1)
    .inTimezone(TZ_IMP)
    .create();
  Logger.log('Installed daily 07:30 %s trigger for %s', TZ_IMP, fn);
}

/** Manual run — same entry point as the trigger. */
function importRenphoExports() {
  var file = findNewestRenphoCsv_();
  if (!file) {
    Logger.log('No RENPHO Health*.csv found in Drive');
    return { ok: false, error: 'no file' };
  }
  Logger.log('Using "%s" id=%s modified=%s', file.getName(), file.getId(), file.getLastUpdated());
  var csv = file.getBlob().getDataAsString('UTF-8');
  var sheet = SpreadsheetApp.getActive().getSheetByName(DATA_TAB_IMP);
  if (!sheet) throw new Error('Missing tab "' + DATA_TAB_IMP + '"');
  var result = importCsvIntoSheet_(csv, sheet);
  Logger.log(JSON.stringify(result));
  return result;
}

/* ---------- Drive ---------- */

function findNewestRenphoCsv_() {
  var q = "title contains '" + RENPHO_TITLE_CONTAINS + "' and mimeType = 'text/csv' and trashed = false";
  var folder = RENPHO_FOLDER_NAME ? findFolderByName_(RENPHO_FOLDER_NAME) : null;
  var it = folder ? folder.searchFiles(q) : DriveApp.searchFiles(q);
  var best = null, bestTime = 0, counted = 0;
  while (it.hasNext()) {
    var f = it.next();
    counted++;
    var t = f.getLastUpdated().getTime();
    if (t > bestTime) { best = f; bestTime = t; }
  }
  Logger.log('CSV candidates matching "%s": %s (folder=%s)', RENPHO_TITLE_CONTAINS, counted, folder ? folder.getName() : 'all Drive');
  return best;
}

function findFolderByName_(name) {
  var it = DriveApp.getFoldersByName(name);
  if (it.hasNext()) return it.next();
  Logger.log('Folder "%s" not found; falling back to all Drive', name);
  return null;
}

/* ---------- sheet write ---------- */

function importCsvIntoSheet_(csv, sheet) {
  var parsed = parseRenphoCsv_(csv);
  if (parsed.error) return { ok: false, error: parsed.error };
  var result = applyReadings_(sheet, parsed.readings);
  result.file_rows = parsed.readings.length;
  result.skipped_bad = parsed.skipped;
  result.source = 'csv';
  return result;
}

/**
 * Merge/append readings onto the Data tab. One row per day. Existing
 * days: fill blank cells only. New days: append as date-only serials,
 * then sort and rewrite column D. Never writes X:Y.
 */
function applyReadings_(sheet, readings) {
  var existing = existingRows_(sheet);
  var valuesMap = {};
  var keys = Object.keys(existing.byDate);
  for (var k = 0; k < keys.length; k++) {
    valuesMap[keys[k]] = existing.byDate[keys[k]].values;
  }
  var plan = planImport_(readings, valuesMap);
  // Fill blanks on existing rows first, while row numbers are stable.
  // Write only the filled cells so column D (formula) is never overwritten
  // with a computed number from getValues.
  for (var i = 0; i < plan.fills.length; i++) {
    var f = plan.fills[i];
    var rowNum = existing.byDate[f.date].row;
    for (var c = 0; c < f.filledCols.length; c++) {
      var col0 = f.filledCols[c];
      var val = f.values[col0];
      // Times as strings ("07:12:01") are accepted; dates for new rows
      // are written as date-only serials in toSheetValues_.
      sheet.getRange(rowNum, col0 + 1).setValue(val);
    }
  }
  var last = existing.last;
  if (plan.added.length) {
    var startRow = Math.max(last, 1) + 1;
    var values = [];
    for (var j = 0; j < plan.added.length; j++) {
      values.push(toSheetValues_(plan.added[j], startRow + j));
    }
    sheet.getRange(startRow, 1, values.length, DATA_COLS_IMP).setValues(values);
    last = startRow + values.length - 1;
    if (last >= 2) {
      sheet.getRange(2, 1, last - 1, DATA_COLS_IMP).sort({ column: 1, ascending: true });
    }
  }
  if (last >= 2) rewriteAvgFormulas_(sheet, last);
  return {
    ok: true,
    appended: plan.appended,
    filled_rows: plan.filled_rows,
    unchanged: plan.unchanged,
    added_dates: plan.added.map(function (r) { return r.date; }),
    filled_dates: plan.fills.map(function (f) { return f.date; }),
    last_row: last
  };
}

function existingRows_(sheet) {
  var last = lastRowInCol_(sheet, 1);
  var byDate = {};
  if (last < 2) return { last: last, byDate: byDate };
  var vals = sheet.getRange(2, 1, last - 1, DATA_COLS_IMP).getValues();
  for (var i = 0; i < vals.length; i++) {
    var key = dateKeyImp_(vals[i][0]);
    if (key && !byDate[key]) byDate[key] = { row: i + 2, values: vals[i] };
  }
  return { last: last, byDate: byDate };
}

function lastRowInCol_(sheet, col) {
  var vals = sheet.getRange(1, col, sheet.getMaxRows(), 1).getValues();
  var last = 1;
  for (var i = 0; i < vals.length; i++) {
    if (vals[i][0] !== '' && vals[i][0] != null) last = i + 1;
  }
  return last;
}

function rewriteAvgFormulas_(sheet, lastRow) {
  var formulas = [];
  for (var r = 2; r <= lastRow; r++) formulas.push([avg7Formula_(r)]);
  sheet.getRange(2, 4, lastRow - 1, 1).setFormulas(formulas);
}

function avg7Formula_(row) {
  return '=IF(OR(A' + row + '="",C' + row + '=""),"",AVERAGEIFS($C$2:$C,$A$2:$A,">="&A' + row + '-6,$A$2:$A,"<="&A' + row + '))';
}

function toSheetValues_(reading, sheetRow) {
  var row = new Array(DATA_COLS_IMP);
  // UTC midnight keeps an integer Sheets serial (date-only). parseDate in
  // Australia/Perth wrote 16:00 UTC the previous day (serial .666) and
  // failed to match existing date-only cells after a sort.
  row[0] = dateOnlyUtc_(reading.date);
  row[1] = reading.time || '';
  row[2] = reading.kg;
  row[3] = avg7Formula_(sheetRow); // rewritten after sort
  for (var i = 0; i < COMPOSITION_FIELDS_.length; i++) {
    var v = reading[COMPOSITION_FIELDS_[i]];
    row[4 + i] = v == null ? '' : v;
  }
  return row;
}

function dateOnlyUtc_(iso) {
  var p = String(iso || '').split('-');
  if (p.length < 3) return iso;
  return new Date(Date.UTC(+p[0], +p[1] - 1, +p[2]));
}

function isoFromUtcMsInPerth_(ms) {
  if (ms == null || !isFinite(ms)) return null;
  var perth = new Date(ms + 8 * 3600 * 1000);
  return perth.getUTCFullYear() + '-' + pad2imp_(perth.getUTCMonth() + 1) + '-' + pad2imp_(perth.getUTCDate());
}

function sheetsSerialToIso_(n) {
  if (typeof n !== 'number' || !isFinite(n)) return null;
  return isoFromUtcMsInPerth_(Math.round((n - 25569) * 86400000));
}

function isBlankCell_(v) {
  if (v == null || v === '') return true;
  if (typeof v === 'string' && v.trim() === '') return true;
  return false;
}

/**
 * Normalise a Date, Sheets serial, or date string to YYYY-MM-DD in
 * Australia/Perth. Display strings like "20 Nov 2026" and integer or
 * fractional serials must all match the CSV's 2026-11-20 key.
 */
function dateKeyImp_(v) {
  if (v == null || v === '') return null;
  if (Object.prototype.toString.call(v) === '[object Date]' || v instanceof Date) {
    if (isNaN(v.getTime())) return null;
    return Utilities.formatDate(v, TZ_IMP, 'yyyy-MM-dd');
  }
  if (typeof v === 'number' && isFinite(v)) return sheetsSerialToIso_(v);
  var t = String(v).replace(/^\uFEFF/, '').trim();
  if (!t) return null;
  if (/^\d+(\.\d+)?$/.test(t)) {
    var serial = parseFloat(t);
    if (serial > 20000 && serial < 80000) return sheetsSerialToIso_(serial);
  }
  return parseDateImp_(t);
}

var MONTHS_IMP_ = {
  jan: 1, january: 1, feb: 2, february: 2, mar: 3, march: 3,
  apr: 4, april: 4, may: 5, jun: 6, june: 6, jul: 7, july: 7,
  aug: 8, august: 8, sep: 9, sept: 9, september: 9,
  oct: 10, october: 10, nov: 11, november: 11, dec: 12, december: 12
};

function planImport_(readings, existingByDate) {
  existingByDate = existingByDate || {};
  var added = [];
  var fills = [];
  var unchanged = 0;
  for (var i = 0; i < readings.length; i++) {
    var rec = readings[i];
    var have = existingByDate[rec.date];
    if (have) {
      var merged = mergeReadingIntoRow_(have, rec);
      if (merged.filled) fills.push({ date: rec.date, values: merged.row, filledCols: merged.filledCols });
      else unchanged++;
    } else {
      added.push(rec);
    }
  }
  added.sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; });
  return {
    added: added,
    fills: fills,
    appended: added.length,
    filled_rows: fills.length,
    unchanged: unchanged
  };
}

function mergeReadingIntoRow_(existingRow, reading) {
  var row = (existingRow || []).slice();
  while (row.length < DATA_COLS_IMP) row.push('');
  var filledCols = [];
  function fill(idx, value) {
    if (value == null || value === '') return;
    if (!isBlankCell_(row[idx])) return;
    row[idx] = value;
    filledCols.push(idx);
  }
  fill(1, reading.time || '');
  fill(2, reading.kg);
  for (var i = 0; i < COMPOSITION_FIELDS_.length; i++) {
    var v = reading[COMPOSITION_FIELDS_[i]];
    fill(4 + i, v == null ? '' : v);
  }
  return { row: row, filled: filledCols.length > 0, filledCols: filledCols };
}

/* ---------- CSV parse (keep in sync with shared/import-logic.js) ---------- */

function parseRenphoCsv_(text) {
  var rows = parseCsv_(text);
  if (!rows.length) return { readings: [], skipped: 0, error: 'Empty file' };
  var map = detectColumns_(rows[0]);
  if (map.error) return { readings: [], skipped: 0, error: map.error };
  var byDay = {};
  var skipped = 0;
  for (var i = 1; i < rows.length; i++) {
    var rec = rowToReading_(rows[i], map);
    if (!rec) { skipped++; continue; }
    var prev = byDay[rec.date];
    if (!prev) byDay[rec.date] = rec;
    else if (rec.timeSeconds != null && (prev.timeSeconds == null || rec.timeSeconds < prev.timeSeconds)) {
      byDay[rec.date] = rec;
    }
  }
  var keys = Object.keys(byDay).sort();
  var readings = keys.map(function (d) { return byDay[d]; });
  return { readings: readings, skipped: skipped };
}

function detectColumns_(headers) {
  var norm = headers.map(function (h) {
    return String(h || '').replace(/^\uFEFF/, '').trim().toLowerCase().replace(/\s+/g, ' ');
  });
  var idx = {};
  function setIf(logical, aliases) {
    for (var i = 0; i < norm.length; i++) {
      if (aliases.indexOf(norm[i]) !== -1) { idx[logical] = i; return; }
    }
  }
  setIf('date', ['date']);
  setIf('time', ['time']);
  setIf('weight', ['weight(kg)', 'weight (kg)', 'weight kg', 'weight']);
  setIf('bmi', ['bmi']);
  setIf('body_fat_pct', ['body fat percentage(%)', 'body fat percentage (%)', 'body fat %', 'body fat percentage']);
  setIf('body_fat_mass', ['body fat mass(kg)', 'body fat mass (kg)', 'body fat mass kg']);
  setIf('muscle_pct', ['muscle percentage(%)', 'muscle percentage (%)', 'muscle %', 'muscle percentage']);
  setIf('muscle_mass', ['muscle mass(kg)', 'muscle mass (kg)', 'muscle mass kg']);
  setIf('skeletal_muscle_pct', ['skeletal muscle percentage(%)', 'skeletal muscle percentage (%)', 'skeletal muscle %']);
  setIf('skeletal_muscle_mass', ['skeletal muscle mass(kg)', 'skeletal muscle mass (kg)', 'skeletal muscle mass kg']);
  setIf('bone_pct', ['bone percentage(%)', 'bone percentage (%)', 'bone %']);
  setIf('bone_mass', ['bone mass(kg)', 'bone mass (kg)', 'bone mass kg']);
  setIf('protein_pct', ['protein percentage(%)', 'protein percentage (%)', 'protein %']);
  setIf('protein_mass', ['protein mass(kg)', 'protein mass (kg)', 'protein mass kg']);
  setIf('body_water_pct', ['body water percentage(%)', 'body water percentage (%)', 'body water %']);
  setIf('body_water_mass', ['body water mass(kg)', 'body water mass (kg)', 'body water mass kg']);
  setIf('fat_free_mass', ['fat-free mass(kg)', 'fat-free mass (kg)', 'fat-free mass kg', 'fat free mass(kg)', 'fat-free mass']);
  setIf('subcutaneous_fat_pct', ['subcutaneous fat(%)', 'subcutaneous fat (%)', 'subcutaneous fat %']);
  setIf('visceral_fat', ['visceral fat']);
  setIf('bmr', ['bmr(kcal)', 'bmr (kcal)', 'bmr']);
  setIf('metabolic_age', ['metabolic age']);

  if (idx.date == null) {
    for (var i = 0; i < norm.length; i++) {
      if (norm[i] === 'date' || (/(^| )date($| )/.test(norm[i]) && !/update|birth/.test(norm[i]))) { idx.date = i; break; }
    }
  }
  if (idx.weight == null) {
    for (var j = 0; j < norm.length; j++) {
      if (/weight/.test(norm[j]) && !/optimal|target|level|goal/.test(norm[j])) { idx.weight = j; break; }
    }
  }
  if (idx.date == null || idx.weight == null) {
    return { error: 'Could not detect Date / Weight columns in header: ' + headers.join(' | ') };
  }
  var wh = norm[idx.weight] || '';
  idx.weightIsLb = (/\(lb\)|\blb\b/.test(wh) && !/\(kg\)|\bkg\b/.test(wh));
  return idx;
}

function parseCsv_(text) {
  text = String(text || '').replace(/^\uFEFF/, '');
  var rows = [], row = [], field = '', inQuotes = false;
  for (var i = 0; i < text.length; i++) {
    var c = text[i];
    if (inQuotes) {
      if (c === '"') {
        if (text[i + 1] === '"') { field += '"'; i++; }
        else inQuotes = false;
      } else field += c;
    } else if (c === '"') inQuotes = true;
    else if (c === ',') { row.push(field); field = ''; }
    else if (c === '\n') {
      if (field.charAt(field.length - 1) === '\r') field = field.slice(0, -1);
      row.push(field); field = '';
      rows.push(row); row = [];
    } else field += c;
  }
  if (field.length || row.length) { row.push(field); rows.push(row); }
  while (rows.length && rows[rows.length - 1].every(function (x) { return String(x).trim() === ''; })) rows.pop();
  return rows;
}

function isBlank_(s) {
  var t = String(s == null ? '' : s).trim();
  return t === '' || t === '--' || t === '-' || t.toLowerCase() === 'n/a' || t.toLowerCase() === 'na';
}

function parseNumberImp_(s) {
  if (isBlank_(s)) return null;
  var n = parseFloat(String(s).trim().replace(/,/g, ''));
  return isFinite(n) ? n : null;
}

function parseDateImp_(s) {
  if (s == null || s === '') return null;
  if (typeof s !== 'string' && typeof s !== 'number' &&
      !(s instanceof Date) && Object.prototype.toString.call(s) !== '[object Date]') {
    s = String(s);
  }
  // If the caller already handed us a Date/serial, dateKeyImp_ handles it.
  // This function also accepts the display/CSV string forms.
  var t = String(s).replace(/^\uFEFF/, '').trim();
  if (!t) return null;
  var m;
  m = t.match(/^(\d{4})[.\-\/](\d{1,2})[.\-\/](\d{1,2})/);
  if (m) return m[1] + '-' + pad2imp_(+m[2]) + '-' + pad2imp_(+m[3]);
  m = t.match(/^(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})/);
  if (m && MONTHS_IMP_[m[2].toLowerCase()]) {
    return m[3] + '-' + pad2imp_(MONTHS_IMP_[m[2].toLowerCase()]) + '-' + pad2imp_(+m[1]);
  }
  m = t.match(/^([A-Za-z]+)\s+(\d{1,2}),?\s+(\d{4})/);
  if (m && MONTHS_IMP_[m[1].toLowerCase()]) {
    return m[3] + '-' + pad2imp_(MONTHS_IMP_[m[1].toLowerCase()]) + '-' + pad2imp_(+m[2]);
  }
  m = t.match(/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{4})/);
  if (m) {
    var a = +m[1], b = +m[2], y = m[3], day, mon;
    if (a > 12) { day = a; mon = b; }
    else if (b > 12) { day = b; mon = a; }
    else { day = a; mon = b; }
    return y + '-' + pad2imp_(mon) + '-' + pad2imp_(day);
  }
  return null;
}

function parseTimeSeconds_(s) {
  if (isBlank_(s)) return null;
  var m = String(s).trim().match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?/);
  if (!m) return null;
  return (+m[1]) * 3600 + (+m[2]) * 60 + (+(m[3] || 0));
}

function formatTimeImp_(s) {
  if (isBlank_(s)) return '';
  var m = String(s).trim().match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?/);
  if (!m) return String(s).trim();
  return pad2imp_(+m[1]) + ':' + m[2] + ':' + pad2imp_(+(m[3] || 0));
}

function pad2imp_(n) { return (n < 10 ? '0' : '') + n; }

function rowToReading_(cols, map) {
  var date = parseDateImp_(cols[map.date]);
  var kg = parseNumberImp_(cols[map.weight]);
  if (!date || kg == null) return null;
  if (map.weightIsLb) kg = kg * 0.45359237;
  var rec = {
    date: date,
    time: formatTimeImp_(map.time != null ? cols[map.time] : ''),
    timeSeconds: parseTimeSeconds_(map.time != null ? cols[map.time] : ''),
    kg: Math.round(kg * 100) / 100
  };
  for (var i = 0; i < COMPOSITION_FIELDS_.length; i++) {
    var f = COMPOSITION_FIELDS_[i];
    rec[f] = map[f] != null ? parseNumberImp_(cols[map[f]]) : null;
  }
  return rec;
}
