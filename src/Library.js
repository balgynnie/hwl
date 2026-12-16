// hwl - Library (section 7.9): books and materials with a reader, movies (with watchlist), recipes, workouts, countries, bookmarks.

const BOOK_DATES = ['Finished', 'Added'];

function booksAll_() {
  const tz = tz_();
  return objects_('Books').map(r => ({
    row: r._row, title: str_(r.Title), status: str_(r.Status), author: str_(r.Author), rating: r.Rating === '' ? null : num_(r.Rating),
    finished: ymdOf_(r.Finished, tz), kind: str_(r.Kind) || 'Book', fileId: str_(r.FileId), format: str_(r.Format),
    progress: str_(r.Progress), added: ymdOf_(r.Added, tz)
  })).filter(b => b.title);
}

function getLibrary() { return cached_('getLibrary', [], () => getLibrary_()); }
function getLibrary_() {
  ensureSchema_();
  const tz = tz_(), today = today_();
  const movies = objects_('Movies').map(r => ({ row: r._row, title: str_(r.Title), year: str_(r['Year watched']), rating: r.Rating === '' ? null : num_(r.Rating), kind: str_(r.Kind), added: ymdOf_(r.Added, tz) })).filter(m => m.title);
  const watch = objects_('Watchlist').map(r => ({ row: r._row, title: str_(r.Title), watched: isTrue_(r.Watched), added: ymdOf_(r.Added, tz) })).filter(w => w.title);
  const byOrder = (a, b) => (a.order || 1e9 + a.row) - (b.order || 1e9 + b.row);
  const recipes = objects_('Recipes').map(r => ({ row: r._row, name: str_(r.Name), link: str_(r.Link), extra: str_(r['Extra link']), ingredients: str_(r.Ingredients), order: num_(r.Order) })).filter(x => x.name).sort(byOrder);
  const workouts = objects_('Workouts').map(r => ({ row: r._row, name: str_(r.Name), link: str_(r.Link), order: num_(r.Order) })).filter(x => x.name).sort(byOrder);
  const bookmarks = ss_().getSheetByName('Bookmarks') ? objects_('Bookmarks').map(r => ({ row: r._row, name: str_(r.Name), link: str_(r.Link), order: num_(r.Order) })).filter(x => x.name).sort(byOrder) : [];
  const countries = objects_('Countries').map(r => ({ row: r._row, country: str_(r.Country), iso: str_(r['ISO code']), first: str_(r['First visit']), note: str_(r.Note) })).filter(c => c.country);
  const reading = {};
  rows_('ReadingLog', 3).forEach(r => { const k = str_(r[1]); reading[k] = (reading[k] || 0) + num_(r[2]); });
  const books = booksAll_().map(b => Object.assign(b, { minutes: reading[String(b.row)] || 0 }));
  const excerpts = {};
  if (ss_().getSheetByName('Excerpts')) objects_('Excerpts').forEach(r => { const k = str_(r.Book).trim().toLowerCase(); if (k) excerpts[k] = (excerpts[k] || 0) + 1; });
  return { today, books, movies, watch, recipes, workouts, countries, bookmarks, excerpts };
}

// ---------- books ----------

function saveBook(o) {
  if (!o || !String(o.title || '').trim()) throw new Error('Title is empty.');
  const obj = { Title: String(o.title).trim(), Author: o.author || '', Kind: o.kind || 'Book', Status: o.status || 'Want to read' };
  if (o.rating !== undefined && o.rating !== '' && o.rating !== null) obj.Rating = Number(o.rating);
  if (o.finished) obj.Finished = o.finished;
  return withLock_(() => {
    if (o.row) { checkRow_('Books', Number(o.row), 'Title', o.origTitle); updateObj_('Books', Number(o.row), obj, BOOK_DATES); return Number(o.row); }
    return appendObj_('Books', Object.assign({ Added: today_() }, obj), BOOK_DATES);
  });
}

function libraryFolder_() {
  const roots = DriveApp.getFoldersByName('hwl');
  const root = roots.hasNext() ? roots.next() : DriveApp.createFolder('hwl');
  const subs = root.getFoldersByName('Library');
  return subs.hasNext() ? subs.next() : root.createFolder('Library');
}

// Upload a file (base64) for the reader. Returns the Books row.
// row: attach the file to a book that is already in the list (it then becomes Reading).
function uploadBook(name, mime, b64, kind, title, author, row, origTitle) {
  const ext = String(name || '').split('.').pop().toLowerCase();
  const ok = ['epub', 'pdf', 'fb2', 'txt', 'docx'];
  if (ok.indexOf(ext) < 0) throw new Error('Format not supported. Convert to EPUB or PDF.');
  const blob = Utilities.newBlob(Utilities.base64Decode(b64), mime || 'application/octet-stream', name);
  const file = libraryFolder_().createFile(blob);
  if (row) return withLock_(() => {
    checkRow_('Books', Number(row), 'Title', origTitle);
    updateObj_('Books', Number(row), { Title: String(title || origTitle).trim(), Author: author || '', Kind: kind || 'Book', Status: 'Reading', FileId: file.getId(), Format: ext, Progress: '' }, BOOK_DATES);
    return Number(row);
  });
  return withLock_(() => appendObj_('Books', {
    Title: String(title || name.replace(/\.[^.]+$/, '')).trim(), Status: 'Reading', Author: author || '', Kind: kind || 'Book',
    FileId: file.getId(), Format: ext, Progress: '', Added: today_()
  }, BOOK_DATES));
}

// File content for the reader (base64).
function getBookFile(row) {
  const b = booksAll_().filter(x => x.row === Number(row))[0];
  if (!b || !b.fileId) throw new Error('File not found.');
  const file = DriveApp.getFileById(b.fileId);
  return { row: b.row, fileId: b.fileId, title: b.title, author: b.author, format: b.format, progress: b.progress, b64: Utilities.base64Encode(file.getBlob().getBytes()) };
}

// Progress of one book (JSON text), for syncing between devices.
function getProgress(row) {
  const b = booksAll_().filter(x => x.row === Number(row))[0];
  return b ? b.progress : '';
}

// Save reading progress. Several devices: a save older than the stored one (field t, ms) is ignored,
// chapters marked as read are added up (a manual tick/untick sends exact: true and replaces the list).
// Returns the progress that is stored now.
function saveProgress(row, progress, title) {
  return withLock_(() => {
    checkRow_('Books', Number(row), 'Title', title);
    const b = booksAll_().filter(x => x.row === Number(row))[0];
    let cur = {};
    try { cur = JSON.parse((b && b.progress) || '{}') || {}; } catch (e) { cur = {}; }
    const p = Object.assign({}, progress || {});
    // older than the stored one, or sent by an old app version still open somewhere (no t)
    if (cur.t && (!p.t || Number(p.t) < Number(cur.t))) return JSON.stringify(cur);
    const exact = !!p.exact; delete p.exact;
    if (!exact && Array.isArray(cur.done)) p.done = Array.from(new Set((p.done || []).concat(cur.done))).sort((a, c) => a - c);
    if (p.n && Array.isArray(p.done)) {
      const part = p.done.indexOf(p.ch) >= 0 ? 0 : (Number(p.pos) || 0);
      p.pct = Math.round(Math.min(1, (p.done.length + part) / p.n) * 1000) / 1000;
    }
    const s = JSON.stringify(p);
    updateObj_('Books', Number(row), { Progress: s, Status: 'Reading' });
    return s;
  });
}

// Add active reading minutes for today.
function logReading(row, minutes) {
  minutes = Math.max(0, Math.min(30, Number(minutes) || 0));
  if (!minutes) return true;
  const tz = tz_(), today = today_();
  return withLock_(() => {
    const sh = ensureTab_('ReadingLog', ['Date', 'BookRowId', 'Minutes']);
    const last = sh.getLastRow();
    const vals = last > 1 ? sh.getRange(2, 1, last - 1, 3).getValues() : [];
    for (let i = vals.length - 1; i >= 0; i--) {
      if (ymdOf_(vals[i][0], tz) === today && str_(vals[i][1]) === String(row)) {
        sh.getRange(i + 2, 3).setValue(num_(vals[i][2]) + minutes);
        return true;
      }
    }
    sh.appendRow([dateCell_(today), String(row), minutes]);
    sh.getRange(sh.getLastRow(), 1).setNumberFormat('yyyy-mm-dd');
    return true;
  });
}

// Finish: save as read (title, author, rating) or drop the row. The file goes to Drive trash either way.
function finishBook(row, origTitle, save, title, author) {
  return withLock_(() => {
    checkRow_('Books', Number(row), 'Title', origTitle);
    const b = booksAll_().filter(x => x.row === Number(row))[0];
    if (b.fileId) { try { DriveApp.getFileById(b.fileId).setTrashed(true); } catch (e) { console.error(e); } }
    if (save) {
      updateObj_('Books', Number(row), { Title: title || b.title, Author: author || '',
        Status: 'Read', Finished: today_(), FileId: '', Progress: '' }, BOOK_DATES);
    } else {
      sheet_('Books').deleteRow(Number(row));
    }
    return true;
  });
}

// ---------- movies and watchlist ----------

function saveMovie(o) {
  if (!o || !String(o.title || '').trim()) throw new Error('Title is empty.');
  const obj = { Title: String(o.title).trim(), 'Year watched': Number(o.year) || Number(today_().slice(0, 4)), Rating: o.rating === '' || o.rating == null ? '' : Number(o.rating), Kind: o.kind || '' };
  return withLock_(() => {
    if (o.row) { checkRow_('Movies', Number(o.row), 'Title', o.origTitle); updateObj_('Movies', Number(o.row), obj); return Number(o.row); }
    return appendObj_('Movies', Object.assign({ Added: today_() }, obj), ['Added']);
  });
}

function addWatch(title) {
  if (!String(title || '').trim()) throw new Error('Title is empty.');
  return withLock_(() => appendObj_('Watchlist', { Title: String(title).trim(), Watched: false, Added: today_() }, ['Added']));
}

function renameWatch(row, origTitle, title) {
  if (!String(title || '').trim()) throw new Error('Title is empty.');
  return withLock_(() => {
    checkRow_('Watchlist', Number(row), 'Title', origTitle);
    updateObj_('Watchlist', Number(row), { Title: String(title).trim() });
    return true;
  });
}

// "Watched": rating asked, the title moves to Movies with this year.
function watchedFromList(row, title, rating, kind) {
  return withLock_(() => {
    checkRow_('Watchlist', Number(row), 'Title', title);
    updateObj_('Watchlist', Number(row), { Watched: true });
    appendObj_('Movies', { Title: title, 'Year watched': Number(today_().slice(0, 4)), Rating: rating === '' || rating == null ? '' : Number(rating), Kind: kind || '', Added: today_() }, ['Added']);
    return true;
  });
}

// ---------- recipes, workouts, countries ----------

function saveRecipe(o) {
  if (!o || !String(o.name || '').trim()) throw new Error('Name is empty.');
  const obj = { Name: String(o.name).trim(), Link: o.link || '', 'Extra link': o.extra || '', Ingredients: o.ingredients || '' };
  return withLock_(() => {
    if (o.row) { checkRow_('Recipes', Number(o.row), 'Name', o.origName); updateObj_('Recipes', Number(o.row), obj); return Number(o.row); }
    return appendObj_('Recipes', obj);
  });
}

function saveWorkout(o) {
  if (!o || !String(o.name || '').trim()) throw new Error('Name is empty.');
  const obj = { Name: String(o.name).trim(), Link: o.link || '' };
  return withLock_(() => {
    if (o.row) { checkRow_('Workouts', Number(o.row), 'Name', o.origName); updateObj_('Workouts', Number(o.row), obj); return Number(o.row); }
    return appendObj_('Workouts', obj);
  });
}

function saveBookmark(o) {
  if (!o || !String(o.name || '').trim()) throw new Error('Name is empty.');
  const obj = { Name: String(o.name).trim(), Link: o.link || '' };
  return withLock_(() => {
    ensureTab_('Bookmarks', ['Name', 'Link', 'Order']);
    if (o.row) { checkRow_('Bookmarks', Number(o.row), 'Name', o.origName); updateObj_('Bookmarks', Number(o.row), obj); return Number(o.row); }
    return appendObj_('Bookmarks', obj);
  });
}

function saveCountry(o) {
  if (!o || !String(o.country || '').trim()) throw new Error('Choose a country.');
  const obj = { Country: String(o.country).trim(), 'ISO code': o.iso || '', 'First visit': o.first || '', Note: o.note || '' };
  return withLock_(() => {
    if (o.row) { checkRow_('Countries', Number(o.row), 'Country', o.origCountry); updateObj_('Countries', Number(o.row), obj); return Number(o.row); }
    if (objects_('Countries').some(c => str_(c.Country) === obj.Country)) throw new Error('Already in the list.');
    return appendObj_('Countries', obj);
  });
}

// ---------- delete (Library, Inner lists) ----------
const DELETABLE = { Movies: 'Title', Watchlist: 'Title', Recipes: 'Name', Workouts: 'Name', Bookmarks: 'Name', Countries: 'Country', Books: 'Title', Birthdays: 'Name', Manifestations: 'Text' };

function deleteRow(tab, row, expected) {
  const field = DELETABLE[tab];
  if (!field) throw new Error('This cannot be deleted here.');
  return withLock_(() => {
    checkRow_(tab, Number(row), field, expected);
    if (tab === 'Books') {
      const b = booksAll_().filter(x => x.row === Number(row))[0];
      if (b && b.fileId) { try { DriveApp.getFileById(b.fileId).setTrashed(true); } catch (e) { console.error(e); } }
    }
    sheet_(tab).deleteRow(Number(row));
    return true;
  });
}

function saveManifestation(o) {
  if (!String(o.text || '').trim()) throw new Error('Text is empty.');
  return withLock_(() => {
    checkRow_('Manifestations', Number(o.row), 'Text', o.origText);
    updateObj_('Manifestations', Number(o.row), { Written: o.date, Text: String(o.text) }, ['Written']);
    return true;
  });
}

// New order for Recipes, Workouts or Bookmarks: list of { row, name } top to bottom.
function reorderRows(tab, list) {
  if (['Recipes', 'Workouts', 'Bookmarks'].indexOf(tab) < 0) throw new Error('Cannot reorder this list.');
  return withLock_(() => {
    const sh = sheet_(tab), head = headers_(sh);
    const jn = head.indexOf('Name'), jo = head.indexOf('Order');
    if (jo < 0) throw new Error('No Order column.');
    const last = sh.getLastRow();
    if (last < 2) return true;
    const names = sh.getRange(2, jn + 1, last - 1, 1).getValues().map(r => String(r[0]));
    const order = sh.getRange(2, jo + 1, last - 1, 1).getValues();
    (list || []).forEach((x, i) => { const k = Number(x.row) - 2; if (k >= 0 && k < names.length && names[k] === String(x.name)) order[k][0] = i + 1; });
    sh.getRange(2, jo + 1, last - 1, 1).setValues(order);
    return true;
  });
}
