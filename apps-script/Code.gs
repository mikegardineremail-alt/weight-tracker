/**
 * Weight Tracker (Renpho) — API (doGet).
 *
 * Bind this script to the private Weight Tracker spreadsheet
 * (Extensions → Apps Script from the sheet). Tabs: "Data" and "Goals".
 *
 * Reads columns A (Date) and C (Weight kg) to compute the summary itself.
 * Goal weight is read from the X:Y summary block ("Goal weight" label in X,
 * value in Y) and falls back to 85 if missing. Other Y formulas are not trusted.
 * Never writes X:Y. The Goals tab is read-only (header names, any column order).
 *
 * Deploy: Deploy → New deployment → Web app
 *   Execute as: Me
 *   Who has access: Anyone  (the keys in Script Properties are the gate)
 *
 * Script Properties:
 *   WEIGHT_API_KEY  — read history (default doGet) and action=import
 *   IMPORT_API_KEY  — action=import only (Drive CSV pull; cannot read data)
 *   PUSH_API_KEY    — action=push only (Health Shortcut; cannot read data)
 *
 * doGet  ?action=import  — run importRenphoExports (WEIGHT or IMPORT key)
 * doGet  ?action=push    — upsert a Health weigh-in via query params (PUSH key)
 * doPost action=push     — same, JSON body (object or array). GET is the
 *                          reliable path for iOS Shortcuts through the 302.
 *
 * CORS: Apps Script redirects script.google.com → script.googleusercontent.com.
 * A plain GET (no custom headers, credentials omitted) is a simple request;
 * the final response sends Access-Control-Allow-Origin: *. That is the
 * supported browser path. JSONP (?callback=fn) is implemented as a fallback
 * only, if a client cannot follow the redirect.
 */
var TZ = 'Australia/Perth';
var DATA_TAB = 'Data';
var GOALS_TAB = 'Goals';
var GOAL_KG_FALLBACK = 85;
var KEY_PROP = 'WEIGHT_API_KEY';
var IMPORT_KEY_PROP = 'IMPORT_API_KEY';
var PUSH_KEY_PROP = 'PUSH_API_KEY';
var AVG_WINDOW_DAYS = 7;
var PACE_WINDOW_DAYS = 28;

// Sheet A:V layout (0-based indices into a row of getValues).
var COL_DATE = 0;          // A
var COL_TIME = 1;          // B
var COL_KG = 2;            // C
// D is the 7-day average formula — ignored; we recompute.
var COL_BMI = 4;           // E
var COL_BODY_FAT_PCT = 5;  // F
var COL_BODY_FAT_MASS = 6; // G
var COL_MUSCLE_PCT = 7;    // H
var COL_MUSCLE_MASS = 8;   // I
var COL_SKEL_PCT = 9;      // J
var COL_SKEL_MASS = 10;    // K
var COL_BODY_WATER_PCT = 15; // P
var COL_FFM = 17;          // R
var COL_SUBQ = 18;         // S
var COL_VISCERAL = 19;     // T
var COL_BMR = 20;          // U
var COL_METABOLIC_AGE = 21; // V
var DATA_COLS = 22;        // A:V inclusive

/* ---------- setup ---------- */

/**
 * Generate a random 48+ character API key, store it in Script Properties,
 * and log it once. Re-running will not rotate an existing key (use
 * rotateApiKey() for that). Copy the key from the Execution log at the
 * bottom of the editor, or from Project Settings → Script properties.
 */
function setupApiKey() {
  var props = PropertiesService.getScriptProperties();
  var existing = props.getProperty(KEY_PROP);
  if (existing) {
    Logger.log('WEIGHT_API_KEY already set (%s chars). Not rotated. Run rotateApiKey() to replace it.', existing.length);
    return existing;
  }
  var key = generateKey_();
  props.setProperty(KEY_PROP, key);
  Logger.log('WEIGHT_API_KEY (copy this now; it will not be shown again):\n%s', key);
  return key;
}

/** Replace the API key. Any phone that already has the old key must be updated. */
function rotateApiKey() {
  var key = generateKey_();
  PropertiesService.getScriptProperties().setProperty(KEY_PROP, key);
  Logger.log('New WEIGHT_API_KEY (copy this now):\n%s', key);
  return key;
}

function generateKey_() {
  var raw = Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid();
  var key = Utilities.base64EncodeWebSafe(raw).replace(/[^A-Za-z0-9]/g, '');
  while (key.length < 48) key += Utilities.base64EncodeWebSafe(Utilities.getUuid()).replace(/[^A-Za-z0-9]/g, '');
  return key.slice(0, 64);
}

/* ---------- web app ---------- */

function doGet(e) {
  e = e || { parameter: {} };
  var params = e.parameter || {};
  var action = String(params.action || params.a || '').toLowerCase();
  var auth = authorizeAction_(action, providedKey_(params, null));
  if (!auth.ok) return respond_({ error: 'unauthorised' }, params);
  try {
    if (action === 'import') return respond_(runImportAction_(), params);
    if (action === 'push') return respond_(runPushAction_(parsePushInput_(params, null)), params);
    return respond_(buildPayload_(), params);
  } catch (err) {
    return respond_({ error: 'server', message: String(err && err.message ? err.message : err) }, params);
  }
}

/**
 * POST is accepted for action=push (JSON object or array) and action=import.
 * iOS Shortcuts should prefer GET: Apps Script 302-redirects the /exec URL
 * and some clients drop a POST body on the follow. Default POST action is push.
 */
function doPost(e) {
  e = e || { parameter: {} };
  var params = e.parameter || {};
  var body = null;
  if (e.postData && e.postData.contents) {
    try { body = JSON.parse(e.postData.contents); }
    catch (err) { body = null; }
  }
  var action = String(params.action || (body && body.action) || 'push').toLowerCase();
  var auth = authorizeAction_(action, providedKey_(params, body));
  if (!auth.ok) return respond_({ error: 'unauthorised' }, params);
  try {
    if (action === 'import') return respond_(runImportAction_(), params);
    if (action === 'push') return respond_(runPushAction_(parsePushInput_(params, body)), params);
    return respond_({ error: 'unauthorised' }, params);
  } catch (err) {
    return respond_({ error: 'server', message: String(err && err.message ? err.message : err) }, params);
  }
}

function providedKey_(params, body) {
  if (params && params.key) return String(params.key);
  if (body && body.key) return String(body.key);
  return '';
}

function keysFromProps_() {
  var p = PropertiesService.getScriptProperties();
  return {
    weight: p.getProperty(KEY_PROP) || '',
    import: p.getProperty(IMPORT_KEY_PROP) || '',
    push: p.getProperty(PUSH_KEY_PROP) || ''
  };
}

function keyMatches_(provided, expected) {
  return !!(expected && provided && String(provided) === String(expected));
}

/** Keep in sync with shared/api-auth.js. */
function authorizeAction_(action, provided) {
  var keys = keysFromProps_();
  action = String(action || '').toLowerCase();
  var isWeight = keyMatches_(provided, keys.weight);
  var isImport = keyMatches_(provided, keys.import);
  var isPush = keyMatches_(provided, keys.push);
  if (action === 'import') {
    if (isWeight || isImport) return { ok: true, role: isWeight ? 'weight' : 'import' };
    return { ok: false, error: 'unauthorised' };
  }
  if (action === 'push') {
    if (isPush) return { ok: true, role: 'push' };
    return { ok: false, error: 'unauthorised' };
  }
  if (isWeight) return { ok: true, role: 'weight' };
  return { ok: false, error: 'unauthorised' };
}

function runImportAction_() {
  return importRenphoExports();
}

function runPushAction_(parsed) {
  if (!parsed || parsed.error) {
    return { ok: false, error: (parsed && parsed.error) || 'no readings' };
  }
  var sheet = SpreadsheetApp.getActive().getSheetByName(DATA_TAB);
  if (!sheet) throw new Error('Missing tab "' + DATA_TAB + '"');
  var result = applyReadings_(sheet, parsed.readings);
  result.source = 'push';
  result.skipped_bad = parsed.skipped || 0;
  return result;
}

/** Keep in sync with shared/api-auth.js parsePushPayload. */
function parsePushInput_(params, body) {
  var items = [];
  if (body != null) {
    if (Object.prototype.toString.call(body) === '[object Array]') items = body;
    else if (body.readings && Object.prototype.toString.call(body.readings) === '[object Array]') items = body.readings;
    else if (typeof body === 'object' && (body.date || body.weight_kg != null || body.weight != null)) {
      items = [body];
    }
  }
  if (!items.length && params && (params.date || params.weight_kg != null || params.weight != null)) {
    items = [params];
  }
  var readings = [];
  var skipped = 0;
  for (var i = 0; i < items.length; i++) {
    var rec = readingFromPush_(items[i]);
    if (rec) readings.push(rec);
    else skipped++;
  }
  if (!readings.length) return { error: 'no readings', readings: [], skipped: skipped };
  var byDay = {};
  for (var j = 0; j < readings.length; j++) {
    var r = readings[j];
    var prev = byDay[r.date];
    if (!prev) byDay[r.date] = r;
    else if (r.timeSeconds != null && (prev.timeSeconds == null || r.timeSeconds < prev.timeSeconds)) {
      byDay[r.date] = r;
    }
  }
  var dates = Object.keys(byDay).sort();
  return { readings: dates.map(function (d) { return byDay[d]; }), skipped: skipped };
}

function readingFromPush_(obj) {
  if (!obj || typeof obj !== 'object') return null;
  var date = dateKeyImp_(obj.date);
  var kg = num_(obj.weight_kg != null ? obj.weight_kg : obj.weight);
  if (!date || kg == null) return null;
  var rec = {
    date: date,
    time: formatTimeImp_(obj.time || '') || '',
    timeSeconds: parseTimeSeconds_(obj.time || ''),
    kg: Math.round(kg * 100) / 100
  };
  var bmi = num_(obj.bmi);
  if (bmi != null) rec.bmi = bmi;
  var fat = num_(obj.body_fat_pct);
  if (fat != null) rec.body_fat_pct = fat;
  var lean = num_(obj.lean_mass_kg != null ? obj.lean_mass_kg : obj.fat_free_mass_kg);
  if (lean != null) rec.fat_free_mass = lean;
  return rec;
}

function respond_(obj, params) {
  var json = JSON.stringify(obj);
  var cb = params && params.callback;
  if (cb && /^[A-Za-z_][A-Za-z0-9_]*$/.test(cb)) {
    return ContentService
      .createTextOutput(cb + '(' + json + ')')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService
    .createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}

function buildPayload_() {
  var history = readHistory_();
  var goalKg = readGoalWeight_();
  var summary = buildSummary_(history, goalKg);
  return {
    updated: Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd'T'HH:mm:ssXXX"),
    goal_kg: goalKg,
    history: history,
    summary: summary,
    goals: readGoals_()
  };
}

/**
 * Read A:V only. Skip blank / unparseable rows. Optional composition fields
 * are included when present (17 and 19 Nov are weight-only and will omit them).
 * Never writes X:Y. Goal weight is read separately from the X label / Y input.
 */
function readHistory_() {
  var ss = SpreadsheetApp.getActive();
  var sheet = ss.getSheetByName(DATA_TAB);
  if (!sheet) throw new Error('Missing tab "' + DATA_TAB + '"');
  var last = lastRowInColumn_(sheet, 1);
  if (last < 2) return [];
  var values = sheet.getRange(2, 1, last - 1, DATA_COLS).getValues();
  var out = [];
  for (var i = 0; i < values.length; i++) {
    var rec = rowToHistory_(values[i]);
    if (rec) out.push(rec);
  }
  out.sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; });
  return out;
}

function rowToHistory_(row) {
  var date = dateKey_(row[COL_DATE]);
  var kg = num_(row[COL_KG]);
  if (!date || kg == null) return null;
  var rec = { date: date, kg: kg };
  var t = row[COL_TIME];
  if (t instanceof Date) rec.time = Utilities.formatDate(t, TZ, 'HH:mm:ss');
  else if (t) rec.time = String(t);

  function add(name, col) {
    var v = num_(row[col]);
    if (v != null) rec[name] = v;
  }
  add('bmi', COL_BMI);
  add('body_fat_pct', COL_BODY_FAT_PCT);
  add('body_fat_mass_kg', COL_BODY_FAT_MASS);
  add('muscle_pct', COL_MUSCLE_PCT);
  add('muscle_mass_kg', COL_MUSCLE_MASS);
  add('skeletal_muscle_pct', COL_SKEL_PCT);
  add('skeletal_muscle_mass_kg', COL_SKEL_MASS);
  add('body_water_pct', COL_BODY_WATER_PCT);
  add('fat_free_mass_kg', COL_FFM);
  add('subcutaneous_fat_pct', COL_SUBQ);
  add('visceral_fat', COL_VISCERAL);
  add('bmr_kcal', COL_BMR);
  add('metabolic_age', COL_METABOLIC_AGE);
  return rec;
}

function lastRowInColumn_(sheet, col) {
  var vals = sheet.getRange(1, col, sheet.getMaxRows(), 1).getValues();
  var last = 1;
  for (var i = 0; i < vals.length; i++) {
    if (vals[i][0] !== '' && vals[i][0] != null) last = i + 1;
  }
  return last;
}

function dateKey_(v) {
  return dateKeyImp_(v);
}

function num_(v) {
  if (v === '' || v == null) return null;
  if (typeof v === 'number' && isFinite(v)) return v;
  var n = parseFloat(String(v).replace(/,/g, ''));
  return isFinite(n) ? n : null;
}

function pad2_(n) { return (n < 10 ? '0' : '') + n; }

/* ---------- goal weight (X:Y) + Goals tab (keep in sync with shared/goals.js) ---------- */

/**
 * Read the "Goal weight" input from the Data tab summary block (label in X, value in Y).
 * Falls back to 85. Does not trust other Y formulas.
 */
function readGoalWeight_() {
  var sheet = SpreadsheetApp.getActive().getSheetByName(DATA_TAB);
  if (!sheet) return GOAL_KG_FALLBACK;
  var last = Math.max(sheet.getLastRow(), 1);
  var labels = sheet.getRange(1, 24, last, 1).getDisplayValues(); // X
  var values = sheet.getRange(1, 25, last, 1).getValues();       // Y
  for (var i = 0; i < labels.length; i++) {
    var lab = String(labels[i][0] || '').replace(/^\uFEFF/, '').trim().toLowerCase().replace(/\s+/g, ' ');
    if (/^goal\s*weight/.test(lab)) {
      var n = num_(values[i][0]);
      if (n != null && n > 0 && n < 400) return n;
    }
  }
  return GOAL_KG_FALLBACK;
}

/**
 * Read the Goals tab by header name (any column order). Header is row 1.
 * Numbers come from getValues; healthy-range text from getDisplayValues.
 */
function readGoals_() {
  var sheet = SpreadsheetApp.getActive().getSheetByName(GOALS_TAB);
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return [];
  var displays = sheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  var values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  var idx = detectGoalColumns_(displays[0]);
  if (idx.error) {
    Logger.log(idx.error);
    return [];
  }
  var out = [];
  for (var r = 1; r < displays.length; r++) {
    var drow = displays[r];
    var vrow = values[r];
    var measure = String(drow[idx.measure] != null ? drow[idx.measure] : '').trim();
    if (!measure) continue;
    var healthy = '';
    if (idx.healthy != null) {
      healthy = String(drow[idx.healthy] != null ? drow[idx.healthy] : '').trim();
      if (healthy === '--' || healthy === '-') healthy = '';
    }
    out.push({
      measure: measure,
      current: idx.current != null ? num_(vrow[idx.current]) : null,
      goal: idx.goal != null ? num_(vrow[idx.goal]) : null,
      conservative: idx.conservative != null ? num_(vrow[idx.conservative]) : null,
      to_go: idx.to_go != null ? num_(vrow[idx.to_go]) : null,
      healthy_range: healthy
    });
  }
  return out;
}

function detectGoalColumns_(headers) {
  var idx = {};
  for (var i = 0; i < headers.length; i++) {
    var h = String(headers[i] || '').replace(/^\uFEFF/, '').trim().toLowerCase().replace(/\s+/g, ' ');
    if (idx.measure == null && (h === 'measure' || h === 'metric' || h === 'item')) idx.measure = i;
    else if (idx.current == null && (h === 'current' || h === 'now' || h.indexOf('current') === 0)) idx.current = i;
    else if (idx.conservative == null && /conservative/.test(h)) idx.conservative = i;
    else if (idx.to_go == null && (h === 'to go' || h === 'togo' || h === 'to-go' || h === 'remaining')) idx.to_go = i;
    else if (idx.healthy == null && /healthy/.test(h)) idx.healthy = i;
    else if (idx.goal == null && (/^goal\b/.test(h) || h.indexOf('goal at') === 0) && !/conservative/.test(h)) idx.goal = i;
  }
  if (idx.measure == null) return { error: 'No Measure column in Goals header: ' + headers.join(' | ') };
  return idx;
}

/* ---------- summary maths (keep in sync with shared/summary.js) ---------- */

function addDays_(iso, n) {
  var p = iso.split('-').map(Number);
  var d = new Date(Date.UTC(p[0], p[1] - 1, p[2]));
  d.setUTCDate(d.getUTCDate() + n);
  return Utilities.formatDate(d, 'UTC', 'yyyy-MM-dd');
}

function daysBetween_(a, b) {
  var pa = a.split('-').map(Number);
  var pb = b.split('-').map(Number);
  return Math.round((Date.UTC(pb[0], pb[1] - 1, pb[2]) - Date.UTC(pa[0], pa[1] - 1, pa[2])) / 86400000);
}

function mean_(xs) {
  if (!xs.length) return null;
  var s = 0;
  for (var i = 0; i < xs.length; i++) s += xs[i];
  return s / xs.length;
}

function round2_(n) {
  if (n == null || !isFinite(n)) return null;
  return Math.round(n * 100) / 100;
}

function avg7_(history, endDate) {
  if (!endDate) return null;
  var start = addDays_(endDate, -(AVG_WINDOW_DAYS - 1));
  var kg = [];
  for (var i = 0; i < history.length; i++) {
    var p = history[i];
    if (p.date >= start && p.date <= endDate && typeof p.kg === 'number') kg.push(p.kg);
  }
  return kg.length ? mean_(kg) : null;
}

function paceKgPerWeek_(history, endDate, windowDays) {
  windowDays = windowDays || PACE_WINDOW_DAYS;
  if (!endDate) return null;
  var start = addDays_(endDate, -(windowDays - 1));
  var pts = [];
  for (var i = 0; i < history.length; i++) {
    var p = history[i];
    if (p.date >= start && p.date <= endDate && typeof p.kg === 'number') {
      pts.push({ x: daysBetween_(start, p.date), y: p.kg });
    }
  }
  if (pts.length < 2) return null;
  var mx = mean_(pts.map(function (p) { return p.x; }));
  var my = mean_(pts.map(function (p) { return p.y; }));
  var num = 0, den = 0;
  for (var j = 0; j < pts.length; j++) {
    var dx = pts[j].x - mx;
    num += dx * (pts[j].y - my);
    den += dx * dx;
  }
  if (den === 0) return null;
  return (num / den) * 7;
}

function changeVsLastWeek_(history, endDate) {
  var now = avg7_(history, endDate);
  var prev = avg7_(history, addDays_(endDate, -7));
  if (now == null || prev == null) return null;
  return now - prev;
}

function projectedGoalDate_(endDate, currentAvg, pacePerWeek, goalKg) {
  if (currentAvg == null || endDate == null) return null;
  if (currentAvg <= goalKg) return endDate;
  if (pacePerWeek == null || pacePerWeek >= 0) return null;
  var weeks = (currentAvg - goalKg) / (-pacePerWeek);
  return addDays_(endDate, Math.round(weeks * 7));
}

function buildSummary_(history, goalKg) {
  if (!history.length) {
    return {
      latest_kg: null, latest_date: null, avg7: null,
      change_vs_last_week: null, pace_kg_per_week: null,
      kg_to_goal: null, projected_goal_date: null
    };
  }
  var latest = history[history.length - 1];
  var a7 = avg7_(history, latest.date);
  var pace = paceKgPerWeek_(history, latest.date, PACE_WINDOW_DAYS);
  var basis = a7 != null ? a7 : latest.kg;
  return {
    latest_kg: round2_(latest.kg),
    latest_date: latest.date,
    avg7: round2_(a7),
    change_vs_last_week: round2_(changeVsLastWeek_(history, latest.date)),
    pace_kg_per_week: round2_(pace),
    kg_to_goal: round2_(basis - goalKg),
    projected_goal_date: projectedGoalDate_(latest.date, basis, pace, goalKg)
  };
}
