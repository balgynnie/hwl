// hwl - Inner (section 7.10): journal, gratitude, prayers, manifestations, letters, notes, people.
// Reading private tabs needs a token from unlockApp(). Writing does not.

// Overview without private text: counts, last dates, letters metadata.
function getInner() { return cached_('getInner', [], () => getInner_()); }
function getInner_() {
  ensureSchema_();
  const tz = tz_(), t = now_(tz), today = t.today;
  const js = journalStats_(tz);
  const diaryDates = js.diaryDates.slice(), dreamDates = js.dreamDates.slice();
  const notes = rows_('Notes', 3);
  return {
    today,
    diary: { count: js.diaryCount, last: diaryDates.sort().slice(-1)[0] || '', today: diaryDates.indexOf(today) >= 0 },
    dreams: { count: dreamDates.length, last: dreamDates.sort().slice(-1)[0] || '' },
    gratitude: { count: rows_('Gratitude', 1).filter(r => str_(r[0]) !== '').length },
    notes: { count: notes.filter(r => str_(r[1]).trim()).length, waiting: notes.filter(r => str_(r[1]).trim() && !ymdOf_(r[2], tz)).length },
    prayers: rows_('Prayers', 1).filter(r => str_(r[0])).length,
    manifestations: rows_('Manifestations', 2).filter(r => str_(r[1]).trim()).length,
    letters: lettersMeta_(tz, t),
    people: peopleList_(today)
  };
}

// ---------- journal (Diary / Dreams) ----------

function journalTab_(kind) {
  if (kind === 'diary') return 'Diary';
  if (kind === 'dreams') return 'Dreams';
  throw new Error('Unknown journal.');
}

// Years and months with counts (no text, needs the token anyway because it is part of browsing).
function getJournalIndex(token, kind) {
  requireToken_(token);
  const tz = tz_();
  const idx = {};
  rows_(journalTab_(kind), 1).forEach(r => {
    const d = ymdOf_(r[0], tz); if (!d) return;
    const y = d.slice(0, 4), m = d.slice(5, 7);
    idx[y] = idx[y] || {}; idx[y][m] = (idx[y][m] || 0) + 1;
  });
  return idx;
}

function getJournalMonth(token, kind, ym) {
  requireToken_(token);
  const tz = tz_();
  return rows_(journalTab_(kind), 2).map((r, i) => ({ row: i + 2, date: ymdOf_(r[0], tz), text: str_(r[1]) }))
    .filter(e => e.date && e.date.slice(0, 7) === ym);
}

function searchJournal(token, kind, q) {
  requireToken_(token);
  q = String(q || '').trim().toLowerCase();
  if (q.length < 2) return [];
  const tz = tz_();
  const out = [];
  rows_(journalTab_(kind), 2).forEach((r, i) => {
    const text = str_(r[1]); const k = text.toLowerCase().indexOf(q);
    if (k < 0) return;
    out.push({ row: i + 2, date: ymdOf_(r[0], tz), text });
  });
  return out.reverse().slice(0, 100);
}

// Edit one diary entry or dream (needs the code). The text must still match what was shown.
function saveJournalEntry(token, kind, row, origText, date, text) {
  requireToken_(token);
  if (!String(text || '').trim()) throw new Error('Text is empty.');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(date || ''))) throw new Error('Choose a date.');
  const tab = journalTab_(kind);
  return withLock_(() => {
    checkRow_(tab, Number(row), 'Text', origText);
    updateObj_(tab, Number(row), { Date: date, Text: String(text) }, ['Date']);
    return true;
  });
}

// Write a diary entry or a dream (no code needed). Uses the same saver as the spreadsheet dialog.
function writeJournal(kind, date, text) {
  if (kind !== 'diary' && kind !== 'dream') throw new Error('Choose a type.');
  return saveEntry(kind, date || today_(), String(text || ''));
}

// ---------- gratitude ----------

function getGratitude(token) {
  requireToken_(token);
  return rows_('Gratitude', 2).map((r, i) => ({ row: i + 2, no: r[0], text: str_(r[1]) })).filter(g => g.text.trim()).reverse();
}

function addGratitude(text) {
  saveEntry('gratitude', today_(), String(text || ''));
  const sh = sheet_('Gratitude'), last = sh.getLastRow();
  const r = sh.getRange(last, 1, 1, 2).getValues()[0];
  return { row: last, no: r[0], text: str_(r[1]) };
}

// Edit or delete one line of Gratitude. The text must still match what was shown.
function gratitudeRow_(row, origText) {
  const sh = sheet_('Gratitude');
  row = Number(row);
  if (row < 2 || row > sh.getLastRow()) throw new Error('Row not found. Reload and try again.');
  if (str_(sh.getRange(row, 2).getValue()) !== String(origText)) throw new Error('This row changed. Reload and try again.');
  return sh;
}

function saveGratitude(row, origText, text) {
  if (!String(text || '').trim()) throw new Error('Text is empty.');
  return withLock_(() => { gratitudeRow_(row, origText).getRange(Number(row), 2).setValue(String(text)); return true; });
}

function deleteGratitude(row, origText) {
  return withLock_(() => { gratitudeRow_(row, origText).deleteRow(Number(row)); return true; });
}

// ---------- prayers (open, marks the Prayer habit) ----------

function getPrayers() { return cached_('getPrayers', [], () => getPrayers_()); }
function getPrayers_() {
  const list = objects_('Prayers').map(r => ({ title: str_(r.Title), arabic: str_(r.Arabic), reading: str_(r.Reading), text: str_(r.Text), note: str_(r.Note) }))
    .filter(p => p.title || p.arabic || p.text);
  try { markPrayer_(); } catch (e) { console.error(e); }
  return list;
}

// ---------- manifestations (open) ----------

function getManifestations() { return cached_('getManifestations', [], () => getManifestations_()); }
function getManifestations_() {
  const tz = tz_();
  return rows_('Manifestations', 2).map((r, i) => ({ row: i + 2, written: ymdOf_(r[0], tz), text: str_(r[1]) })).filter(m => m.text.trim()).reverse();
}

function addManifestation(date, text) {
  if (!String(text || '').trim()) throw new Error('Text is empty.');
  return withLock_(() => appendObj_('Manifestations', { Written: date || today_(), Text: String(text) }, ['Written']));
}

// ---------- notes from past you (full list needs the code) ----------

function getNotes(token) {
  requireToken_(token);
  const tz = tz_();
  return rows_('Notes', 3).filter(r => str_(r[1]).trim()).map(r => ({ written: ymdOf_(r[0], tz), text: str_(r[1]), shown: ymdOf_(r[2], tz) })).reverse();
}

// ---------- letters to future (7.6) ----------

const LETTER_PREFIX = 'enc:';

function encodeLetter_(text) {
  return LETTER_PREFIX + Utilities.base64Encode(String(text), Utilities.Charset.UTF_8);
}

function decodeLetter_(v) {
  const s = str_(v);
  if (s.indexOf(LETTER_PREFIX) !== 0) return s;
  return Utilities.newBlob(Utilities.base64Decode(s.slice(LETTER_PREFIX.length), Utilities.Charset.UTF_8)).getDataAsString('UTF-8');
}

// A letter opens at 06:00 (Settings.timezone) of its Arrives date.
function letterOpen_(arrives, t) {
  return !!arrives && (arrives < t.today || (arrives === t.today && t.hour >= 6));
}

function lettersMeta_(tz, t) {
  const list = rows_('Letters', 2).map((r, i) => ({ row: i + 2, written: ymdOf_(r[0], tz), arrives: ymdOf_(r[1], tz) })).filter(l => l.arrives);
  const sealed = [], arrived = [];
  list.forEach(l => {
    if (letterOpen_(l.arrives, t)) arrived.push(l);
    else sealed.push(Object.assign(l, { days: dayDiff_(t.today, l.arrives) }));
  });
  sealed.sort((a, b) => a.arrives < b.arrives ? -1 : 1);
  arrived.sort((a, b) => a.arrives < b.arrives ? 1 : -1);
  return { sealed, arrived };
}

function writeLetter(written, arrives, text) {
  if (!String(text || '').trim()) throw new Error('Text is empty.');
  const today = today_();
  written = written || today;
  if (!/^\d{4}-\d{2}-\d{2}$/.test(arrives || '')) throw new Error('Choose when it arrives.');
  if (arrives <= today) throw new Error('The letter must arrive after today.');
  return withLock_(() => {
    const sh = sheet_('Letters');
    sh.appendRow([dateCell_(written), dateCell_(arrives), encodeLetter_(text)]);
    sh.getRange(sh.getLastRow(), 1, 1, 2).setNumberFormat('yyyy-mm-dd');
    return true;
  });
}

// Text of an arrived letter. Sealed letters are refused even with the code.
function readLetter(token, row) {
  requireToken_(token);
  const tz = tz_(), t = now_(tz);
  const sh = sheet_('Letters');
  row = Number(row);
  if (row < 2 || row > sh.getLastRow()) throw new Error('Letter not found.');
  const r = sh.getRange(row, 1, 1, 3).getValues()[0];
  const arrives = ymdOf_(r[1], tz);
  if (!letterOpen_(arrives, t)) throw new Error('This letter is sealed until ' + arrives + '.');
  return { written: ymdOf_(r[0], tz), arrives, text: decodeLetter_(r[2]) };
}

// ---------- people / birthdays ----------

function peopleList_(today) {
  const p = parts_(today);
  return rows_('Birthdays', 3).map((r, i) => {
    const name = str_(r[0]).trim(), d = num_(r[1]), m = num_(r[2]);
    if (!name || !d || !m) return null;
    let next = ymd_(p[0], m, Math.min(d, daysInMonth_(p[0], m)));
    if (next < today) next = ymd_(p[0] + 1, m, Math.min(d, daysInMonth_(p[0] + 1, m)));
    return { row: i + 2, name, day: d, month: m, next, days: dayDiff_(today, next) };
  }).filter(Boolean).sort((a, b) => a.days - b.days);
}

function savePerson(o) {
  const name = String(o && o.name || '').trim(), d = Number(o.day), m = Number(o.month);
  if (!name) throw new Error('Name is empty.');
  if (!(m >= 1 && m <= 12 && d >= 1 && d <= 31)) throw new Error('Check the date.');
  return withLock_(() => {
    if (o.row) { checkRow_('Birthdays', Number(o.row), 'Name', o.origName); updateObj_('Birthdays', Number(o.row), { Name: name, Day: d, Month: m }); return o.row; }
    return appendObj_('Birthdays', { Name: name, Day: d, Month: m });
  });
}
