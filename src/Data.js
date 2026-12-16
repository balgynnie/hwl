// hwl - shared data helpers (sheets, settings, dates)

const SS_ID = 'PUT_YOUR_SPREADSHEET_ID_HERE';

const SETTINGS_DEFAULTS = {
  timezone: 'Etc/UTC',
  userName: 'Friend',
  readingGoalHoursPerMonth: 20,
  readingMinutesForHabit: 5,
  lockMinutes: 5,
  currency: 'KZT',
  moodleIcalUrl: '',
  rateUSD: '=GOOGLEFINANCE("CURRENCY:USDKZT")',
  rateEUR: '=GOOGLEFINANCE("CURRENCY:EURKZT")'
};

// Per-request memory: each sheet is read once per server call. Cleared after every write.
var MEMO = {};
function memo_(key, fn) { if (!(key in MEMO)) MEMO[key] = fn(); return MEMO[key]; }
function clearMemo_() { MEMO = {}; }

var SS_ = null;
function ss_() {
  if (!SS_) SS_ = SpreadsheetApp.getActive() || SpreadsheetApp.openById(SS_ID);
  return SS_;
}

// Settings tab: created once with defaults; missing keys fall back to defaults.
function settings_() { return memo_('settings', settingsRead_); }

function settingsRead_() {
  const ss = ss_();
  let sh = ss.getSheetByName('Settings');
  if (!sh) {
    const lock = LockService.getDocumentLock(); lock.waitLock(20000);
    try {
      sh = ss.getSheetByName('Settings');
      if (!sh) {
        sh = ss.insertSheet('Settings');
        const rows = [['Key', 'Value']].concat(Object.keys(SETTINGS_DEFAULTS).map(k => [k, SETTINGS_DEFAULTS[k]]));
        sh.getRange(1, 1, rows.length, 2).setValues(rows.map(r => [r[0], typeof r[1] === 'string' && r[1].charAt(0) === '=' ? '' : r[1]]));
        rows.forEach((r, i) => { if (typeof r[1] === 'string' && r[1].charAt(0) === '=') sh.getRange(i + 1, 2).setFormula(r[1]); });
        sh.getRange('A1:B1').setFontWeight('bold');
        sh.setFrozenRows(1);
      }
    } finally { lock.releaseLock(); }
  }
  const out = {};
  Object.keys(SETTINGS_DEFAULTS).forEach(k => { const v = SETTINGS_DEFAULTS[k]; out[k] = typeof v === 'string' && v.charAt(0) === '=' ? '' : v; });
  const last = sh.getLastRow();
  if (last > 1) {
    sh.getRange(2, 1, last - 1, 2).getValues().forEach(r => {
      const k = String(r[0]).trim();
      if (k && r[1] !== '' && r[1] !== null) out[k] = r[1];
    });
  }
  return out;
}

// Data rows (row 2 down) as arrays. Empty or missing tab -> [].
function rows_(name, ncols) { return memo_('rows:' + name + ':' + (ncols || ''), () => rowsRead_(name, ncols)); }

function rowsRead_(name, ncols) {
  const sh = ss_().getSheetByName(name);
  if (!sh) return [];
  const last = sh.getLastRow();
  const cols = ncols || sh.getLastColumn();
  if (last < 2 || cols < 1) return [];
  return sh.getRange(2, 1, last - 1, cols).getValues();
}

// Data rows as objects keyed by the header names in row 1.
function objects_(name) { return memo_('obj:' + name, () => objectsRead_(name)); }

function objectsRead_(name) {
  const sh = ss_().getSheetByName(name);
  if (!sh) return [];
  const last = sh.getLastRow(), cols = sh.getLastColumn();
  if (last < 2 || cols < 1) return [];
  const vals = sh.getRange(1, 1, last, cols).getValues();
  const head = vals[0].map(h => String(h).trim());
  const out = [];
  for (let i = 1; i < vals.length; i++) {
    const o = { _row: i + 1 };
    let any = false;
    head.forEach((h, j) => { if (h) { o[h] = vals[i][j]; if (vals[i][j] !== '') any = true; } });
    if (any) out.push(o);
  }
  return out;
}

// Date cell or 'yyyy-mm-dd' text -> 'yyyy-mm-dd' ('' if not a date).
function ymdOf_(v, tz) {
  if (v instanceof Date && !isNaN(v)) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  const m = String(v || '').trim().match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? m[0] : '';
}

// Time cell (Date) or 'HH:mm' text -> 'HH:mm'.
function hmOf_(v, tz) {
  if (v instanceof Date && !isNaN(v)) return Utilities.formatDate(v, tz, 'HH:mm');
  const m = String(v || '').trim().match(/^(\d{1,2}):(\d{2})/);
  return m ? ('0' + m[1]).slice(-2) + ':' + m[2] : '';
}

function parts_(ymd) { return ymd.split('-').map(Number); }

function dayDiff_(a, b) { // days from a to b
  const x = parts_(a), y = parts_(b);
  return Math.round((Date.UTC(y[0], y[1] - 1, y[2]) - Date.UTC(x[0], x[1] - 1, x[2])) / 864e5);
}

function addDays_(ymd, n) {
  const p = parts_(ymd);
  const d = new Date(Date.UTC(p[0], p[1] - 1, p[2] + n));
  return d.getUTCFullYear() + '-' + ('0' + (d.getUTCMonth() + 1)).slice(-2) + '-' + ('0' + d.getUTCDate()).slice(-2);
}

// 'yyyy-mm-dd' -> real Date for writing into a cell (midnight in the spreadsheet zone).
function dateCell_(ymd) {
  return Utilities.parseDate(ymd, ss_().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
}

function isTrue_(v) { return v === true || String(v).toUpperCase() === 'TRUE'; }

function words_(text) {
  const t = String(text || '').trim();
  return t ? t.split(/\s+/).length : 0;
}

// ---------- generic table helpers ----------

function sheet_(name) {
  const sh = ss_().getSheetByName(name);
  if (!sh) throw new Error('No tab ' + name);
  return sh;
}

function headers_(sh) {
  const c = sh.getLastColumn();
  return c ? sh.getRange(1, 1, 1, c).getValues()[0].map(h => String(h).trim()) : [];
}

// Append missing header columns at the right (never reorder existing ones).
function ensureColumns_(name, cols) {
  const sh = sheet_(name);
  const head = headers_(sh);
  const missing = cols.filter(c => head.indexOf(c) < 0);
  if (missing.length) {
    sh.getRange(1, head.length + 1, 1, missing.length).setValues([missing]).setFontWeight('bold');
  }
  return sh;
}

// Create a tab with headers if it does not exist.
function ensureTab_(name, cols) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name, ss.getSheets().length);
    sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

// Write an object as a new row (keys = header names). Dates given as 'yyyy-mm-dd' become real dates.
function appendObj_(name, obj, dateCols) {
  const sh = sheet_(name);
  const head = headers_(sh);
  const row = head.map(h => cellValue_(obj[h], dateCols && dateCols.indexOf(h) >= 0));
  sh.appendRow(row);
  const r = sh.getLastRow();
  formatDates_(sh, head, r, dateCols);
  return r;
}

function updateObj_(name, rowNum, obj, dateCols) {
  const sh = sheet_(name);
  const head = headers_(sh);
  Object.keys(obj).forEach(k => {
    const j = head.indexOf(k);
    if (j < 0) return;
    sh.getRange(rowNum, j + 1).setValue(cellValue_(obj[k], dateCols && dateCols.indexOf(k) >= 0));
  });
  formatDates_(sh, head, rowNum, dateCols);
}

function cellValue_(v, isDate) {
  if (v === undefined || v === null) return '';
  if (isDate && typeof v === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(v)) return dateCell_(v);
  if (isDate && typeof v === 'string' && /^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$/.test(v)) {
    return Utilities.parseDate(v, ss_().getSpreadsheetTimeZone(), 'yyyy-MM-dd HH:mm');
  }
  return v;
}

function formatDates_(sh, head, r, dateCols) {
  (dateCols || []).forEach(c => {
    const j = head.indexOf(c);
    if (j < 0) return;
    const cell = sh.getRange(r, j + 1);
    const v = cell.getValue();
    if (v instanceof Date) cell.setNumberFormat(Utilities.formatDate(v, ss_().getSpreadsheetTimeZone(), 'HH:mm') === '00:00' ? 'yyyy-mm-dd' : 'yyyy-mm-dd hh:mm');
  });
}

// Find a row by ID column. Returns { row, obj } or null.
function findById_(name, id) {
  if (!id) return null;
  const list = objects_(name);
  for (let i = 0; i < list.length; i++) if (String(list[i].ID) === String(id)) return { row: list[i]._row, obj: list[i] };
  return null;
}

function newId_(prefix) {
  const chars = 'abcdefghijkmnpqrstuvwxyz23456789';
  let s = '';
  for (let i = 0; i < 8; i++) s += chars.charAt(Math.floor(Math.random() * chars.length));
  return prefix + '_' + s;
}

function withLock_(fn) {
  const lock = LockService.getDocumentLock(); lock.waitLock(25000);
  clearMemo_();
  try { return fn(); } finally { clearMemo_(); if (CACHING_) WROTE_ = true; else bumpData_(); lock.releaseLock(); }
}

// ---------- ready answers ----------
// Screen data is computed from many tabs, which takes seconds. The answer is kept in the script cache and given at once
// until anything changes: every write goes through withLock_ (bumps DATA_V), edits by hand in the sheet bump it in onEdit.
// It also expires after 30 minutes and with every new hour (the day and "today" stay right).
// DATA_BUILD is part of the key: raise it when the sheet was changed from outside (then onEdit does not run), so old answers are dropped on deploy.
const DATA_BUILD = '2026-12-10e';
let CACHING_ = false, WROTE_ = false;
function dataV_() { return PropertiesService.getScriptProperties().getProperty('DATA_V') || '0'; }
function bumpData_() { try { PropertiesService.getScriptProperties().setProperty('DATA_V', String(Date.now())); } catch (e) {} }
function cached_(name, args, fn) {
  if (CACHING_) return fn();
  const c = CacheService.getScriptCache();
  const raw = name + '|' + JSON.stringify(args) + '|' + dataV_() + '|' + SCHEMA_VERSION + '|' + DATA_BUILD + '|' + Math.floor(Date.now() / 3600000);
  const key = 'ans:' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, raw));
  try {
    const n = Number(c.get(key) || 0);
    if (n > 0) {
      const ks = []; for (let i = 0; i < n; i++) ks.push(key + ':' + i);
      const got = c.getAll(ks);
      if (ks.every(k => k in got)) return JSON.parse(ks.map(k => got[k]).join(''));
    }
  } catch (e) {}
  CACHING_ = true; WROTE_ = false;
  let out;
  try { out = fn(); } finally { CACHING_ = false; }
  if (WROTE_) { WROTE_ = false; bumpData_(); return out; } // the answer itself changed the sheet: other answers are old now
  try {
    const s = JSON.stringify(out), size = 30000, parts = {};
    let n = 0;
    for (let i = 0; i < s.length; i += size) parts[key + ':' + (n++)] = s.slice(i, i + size);
    if (n <= 40) { c.putAll(parts, 1800); c.put(key, String(n), 1800); }
  } catch (e) {}
  return out;
}
// Simple trigger: an edit made by hand in the sheet makes the ready answers old.
function onEdit(e) { bumpData_(); }
// Refresh button: rows written to the sheet by other programs (no onEdit for them) show up at once.
function refreshData() { bumpData_(); return true; }

// Copy a tab before a bulk change (once per day per tab).
function backupTab_(name) {
  const ss = ss_();
  const tz = ss.getSpreadsheetTimeZone();
  const bname = name + '_backup_' + Utilities.formatDate(new Date(), tz, 'yyyyMMdd');
  if (ss.getSheetByName(bname)) return bname;
  const copy = ss.getSheetByName(name).copyTo(ss).setName(bname);
  copy.hideSheet();
  return bname;
}

function tz_() { return String(settings_().timezone || SETTINGS_DEFAULTS.timezone); }

function today_() { return Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd'); }

function str_(v) { return v === null || v === undefined ? '' : String(v); }

function num_(v) { const n = Number(v); return isNaN(n) ? 0 : n; }

// Row identity check for tabs without an ID column: row number + a field that must still match.
function checkRow_(name, row, field, expected) {
  const sh = sheet_(name);
  if (row < 2 || row > sh.getLastRow()) throw new Error('Row not found. Reload and try again.');
  const head = headers_(sh);
  const j = head.indexOf(field);
  const v = sh.getRange(row, j + 1).getValue();
  const a = v instanceof Date ? ymdOf_(v, ss_().getSpreadsheetTimeZone()) : String(v);
  if (a !== String(expected)) throw new Error('This row changed. Reload and try again.');
  return sh;
}

// Diary / Dreams summary without text, cached for 6 hours. A new row (count change) refreshes it at once.
function journalStats_(tz) {
  return memo_('jstats', () => {
    const ss = ss_();
    const dl = ss.getSheetByName('Diary') ? ss.getSheetByName('Diary').getLastRow() : 0;
    const rl = ss.getSheetByName('Dreams') ? ss.getSheetByName('Dreams').getLastRow() : 0;
    const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
    const key = 'jstats:' + dl + ':' + rl + ':' + today;
    const cache = CacheService.getScriptCache();
    const hit = cache.get(key);
    if (hit) return JSON.parse(hit);
    const mmdd = today.slice(5);
    const diaryDates = {}, otd = {}, dreamYears = {}, dreamDates = [];
    // only the date column is read; the text is read just for the few rows of this day in past years
    const hits = [];
    rows_('Diary', 1).forEach((r, i) => {
      const d = ymdOf_(r[0], tz); if (!d) return;
      diaryDates[d] = 1;
      if (d.slice(5) === mmdd && d < today) hits.push({ row: i + 2, y: d.slice(0, 4) });
    });
    if (hits.length) {
      const sh = ss.getSheetByName('Diary');
      sh.getRangeList(hits.map(h => 'B' + h.row)).getRanges().forEach((rg, k) => {
        const y = hits[k].y; otd[y] = (otd[y] || 0) + words_(rg.getValue());
      });
    }
    rows_('Dreams', 1).forEach(r => {
      const d = ymdOf_(r[0], tz); if (!d) return;
      dreamDates.push(d);
      if (d.slice(5) === mmdd && d < today) dreamYears[d.slice(0, 4)] = (dreamYears[d.slice(0, 4)] || 0) + 1;
    });
    const out = { diaryDates: Object.keys(diaryDates).sort(), diaryCount: Math.max(0, dl - 1), otd, dreamYears, dreamDates: dreamDates.sort(), dreamCount: dreamDates.length };
    try { cache.put(key, JSON.stringify(out), 21600); } catch (e) { /* too big: just not cached */ }
    return out;
  });
}
