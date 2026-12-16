// hwl - Library: excerpts from books (section 7.9.1). One row = one excerpt. Excerpts of one book share the Book name.
// Text is plain text (column format @). In the app: copy, edit, delete, search.

const EXCERPT_COLS = ['ID', 'Book', 'Author', 'Text', 'Added', 'Order'];
const EXCERPT_MAX = 49000; // a Sheets cell holds 50 000 characters

function excerptsSheet_() {
  const sh = ensureTab_('Excerpts', EXCERPT_COLS);
  ensureColumns_('Excerpts', EXCERPT_COLS);
  const jt = headers_(sh).indexOf('Text');
  sh.getRange(1, jt + 1, sh.getMaxRows(), 1).setNumberFormat('@');
  return sh;
}

// Schema step (v10): drop the old Telegraph version of the tab, then write the first excerpts once.
function migrateExcerpts_() {
  const ss = ss_();
  const old = ss.getSheetByName('Excerpts');
  if (old && headers_(old).indexOf('Source') >= 0) {
    const keep = objects_('Excerpts').filter(r => String(r.Text || '').trim());
    if (!keep.length) ss.deleteSheet(old);
    else {
      const sh = old, head = headers_(sh);
      for (let i = sh.getLastRow(); i >= 2; i--) if (!String(sh.getRange(i, head.indexOf('Text') + 1).getValue()).trim()) sh.deleteRow(i);
      ['Source', 'Title'].forEach(c => { const j = headers_(sh).indexOf(c); if (j >= 0) sh.deleteColumn(j + 1); });
    }
    clearMemo_();
  }
  const sh = excerptsSheet_();
  clearMemo_();
  if (objects_('Excerpts').length || typeof EXCERPT_SEED === 'undefined') return;
  const head = headers_(sh), today = dateCell_(today_());
  const rows = EXCERPT_SEED.map((s, i) => head.map(h => ({
    ID: newId_('x'), Book: s.book, Author: s.author || '', Text: (s.title ? s.title + '\n\n' : '') + String(s.text).slice(0, EXCERPT_MAX), Added: today, Order: i + 1
  })[h]).map(v => v === undefined ? '' : v));
  sh.getRange(2, 1, rows.length, head.length).setValues(rows);
  sh.getRange(2, head.indexOf('Added') + 1, rows.length, 1).setNumberFormat('yyyy-mm-dd');
  clearMemo_();
}

function excerptsAll_() {
  const tz = tz_();
  return objects_('Excerpts').map(r => ({
    row: r._row, id: str_(r.ID), book: str_(r.Book).trim(), author: str_(r.Author).trim(),
    text: String(r.Text || ''), added: ymdOf_(r.Added, tz), order: num_(r.Order)
  })).filter(x => x.text.trim() || x.book);
}

function getExcerpts() { return cached_('getExcerpts', [], () => getExcerpts_()); }
function getExcerpts_() {
  ensureSchema_();
  if (!ss_().getSheetByName('Excerpts')) withLock_(() => excerptsSheet_());
  return { today: today_(), excerpts: excerptsAll_() };
}

function writeExcerptRow_(row, obj) {
  const sh = sheet_('Excerpts'), head = headers_(sh);
  Object.keys(obj).forEach(k => {
    const j = head.indexOf(k); if (j < 0) return;
    const cell = sh.getRange(row, j + 1);
    if (k === 'Added') { cell.setValue(dateCell_(obj[k])).setNumberFormat('yyyy-mm-dd'); return; }
    if (k === 'Text' || k === 'Book' || k === 'Author') cell.setNumberFormat('@');
    cell.setValue(obj[k] === undefined || obj[k] === null ? '' : obj[k]);
  });
}

// New or edited excerpt: { row, id, book, author, text }
function saveExcerpt(o) {
  o = o || {};
  const text = String(o.text || '').replace(/\r\n?/g, '\n').trim();
  if (!text) throw new Error('Text is empty.');
  if (text.length > EXCERPT_MAX) throw new Error('Too long for one cell. Split it into two excerpts.');
  const obj = { Book: String(o.book || '').trim(), Author: String(o.author || '').trim(), Text: text };
  return withLock_(() => {
    const sh = excerptsSheet_();
    if (o.row) { checkRow_('Excerpts', Number(o.row), 'ID', o.id); writeExcerptRow_(Number(o.row), obj); return { row: Number(o.row), id: o.id }; }
    const r = sh.getLastRow() + 1, id = newId_('x');
    writeExcerptRow_(r, Object.assign({ ID: id, Added: today_(), Order: r - 1 }, obj));
    return { row: r, id: id };
  });
}

function deleteExcerpt(row, id) {
  return withLock_(() => { checkRow_('Excerpts', Number(row), 'ID', id); sheet_('Excerpts').deleteRow(Number(row)); return true; });
}
