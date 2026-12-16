// hwl - Settings (section 7.11)

const EDITABLE_SETTINGS = ['timezone', 'readingGoalHoursPerMonth', 'readingMinutesForHabit', 'lockMinutes', 'moodleIcalUrl', 'rateUSD', 'rateEUR'];

function getSettings() { return cached_('getSettings', [], () => getSettings_()); }
function getSettings_() {
  ensureSchema_();
  const st = settings_();
  const accounts = accountsAll_();
  const bal = balances_(financeAll_(), accounts);
  return {
    settings: st,
    accounts: accounts.map(a => ({ name: a.name, currency: a.currency, active: a.active, order: a.order, row: a.row, balance: bal[a.name] || 0 })),
    categories: categoriesAll_(),
    exportUrl: 'https://docs.google.com/spreadsheets/d/' + ss_().getId() + '/export?format=xlsx'
  };
}

function saveSetting(key, value) {
  if (EDITABLE_SETTINGS.indexOf(key) < 0) throw new Error('This setting cannot be changed here.');
  if (key === 'timezone') { try { Utilities.formatDate(new Date(), String(value), 'yyyy'); } catch (e) { throw new Error('Unknown time zone.'); } }
  return withLock_(() => {
    const sh = settings_() && sheet_('Settings');
    const last = sh.getLastRow();
    const keys = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0]).trim()) : [];
    const i = keys.indexOf(key);
    const r = i >= 0 ? i + 2 : last + 1;
    if (i < 0) sh.getRange(r, 1).setValue(key);
    sh.getRange(r, 2).setValue(value);
    return true;
  });
}

// Rename / reorder / archive an account. Renaming updates Finance rows too (a backup copy is made first).
function saveAccount(o) {
  const accounts = accountsAll_();
  const a = accounts.filter(x => x.name === o.origName)[0];
  return withLock_(() => {
    if (!a) {
      const name = String(o.name || '').trim();
      if (!name) throw new Error('Name is empty.');
      if (accounts.some(x => x.name === name)) throw new Error('This account already exists.');
      appendObj_('Accounts', { Name: name, Currency: o.currency || 'KZT', 'Starting balance': Number(o.start) || 0, Active: true, Order: accounts.length + 1 });
      return true;
    }
    const obj = {};
    if (o.currency) obj.Currency = o.currency;
    if (o.active !== undefined) obj.Active = !!o.active;
    if (o.order !== undefined) obj.Order = Number(o.order);
    const name = String(o.name || '').trim();
    const into = name && name !== a.name ? accounts.filter(x => x.name === name)[0] : null;
    if (into) { // the same account under two names: move everything into the existing one
      if (into.currency !== (o.currency || a.currency)) throw new Error('This name is used by an account in another currency.');
      mergeAccount_(a, into);
      return true;
    }
    if (name && name !== a.name) {
      backupTab_('Finance');
      const sh = sheet_('Finance');
      const last = sh.getLastRow();
      if (last > 1) {
        const rng = sh.getRange(2, 4, last - 1, 2);
        const vals = rng.getValues().map(r => [r[0] === a.name ? name : r[0], r[1] === a.name ? name : r[1]]);
        rng.setValues(vals);
      }
      obj.Name = name;
    }
    updateObj_('Accounts', a.row, obj);
    return true;
  });
}

// Moves the operations and the starting balance of one account into another, then removes the first one.
function mergeAccount_(from, into) {
  backupTab_('Finance');
  const sh = sheet_('Finance'), last = sh.getLastRow();
  if (last > 1) {
    const rng = sh.getRange(2, 4, last - 1, 2);
    rng.setValues(rng.getValues().map(r => [r[0] === from.name ? into.name : r[0], r[1] === from.name ? into.name : r[1]]));
  }
  if (from.start) updateObj_('Accounts', into.row, { 'Starting balance': Math.round((into.start + from.start) * 100) / 100 });
  sheet_('Accounts').deleteRow(from.row);
}

function reorderAccounts(names) {
  return withLock_(() => {
    const acc = accountsAll_();
    (names || []).forEach((n, i) => { const a = acc.filter(x => x.name === n)[0]; if (a) updateObj_('Accounts', a.row, { Order: i + 1 }); });
    return true;
  });
}

function saveCategory(o) {
  return withLock_(() => {
    if (o.row) { checkRow_('Categories', Number(o.row), 'Category', o.origCat); updateObj_('Categories', Number(o.row), { Color: o.color || '' }); return true; }
    if (!String(o.cat || '').trim()) throw new Error('Name is empty.');
    appendObj_('Categories', { Type: o.type || 'Expense', Category: String(o.cat).trim(), Subcategory: o.sub || '', Color: o.color || newColor_(o.type || 'Expense', o.cat) });
    return true;
  });
}

// Edit a category: name, color, rename subcategories, add new ones.
// Renames also update the matching Finance rows (a backup copy of Finance is made first).
// o = { type, origCat, cat, color, subs: [{ orig, name }], newSubs: [name] }
function saveCategoryFull(o) {
  const type = o.type === 'Income' ? 'Income' : 'Expense';
  const cat = String(o.cat || '').trim();
  if (!cat) throw new Error('Name is empty.');
  return withLock_(() => {
    const sh = sheet_('Categories');
    const last = sh.getLastRow();
    const vals = last > 1 ? sh.getRange(2, 1, last - 1, 4).getValues() : [];
    const isNew = !o.origCat;
    if (isNew && vals.some(r => r[0] === type && r[1] === cat && !r[2])) throw new Error('This category already exists.');
    if (!isNew && cat !== o.origCat && vals.some(r => r[0] === type && r[1] === cat)) throw new Error('Another category already has this name.');
    const subRen = {};
    (o.subs || []).forEach(s => { const n = String(s.name || '').trim(); if (n && n !== s.orig) subRen[s.orig] = n; });
    const catRen = !isNew && cat !== o.origCat;
    // Categories tab
    let found = false;
    vals.forEach((r, i) => {
      if (r[0] !== type || r[1] !== (o.origCat || cat)) return;
      found = found || !r[2];
      r[1] = cat;
      if (o.color) r[3] = o.color;
      if (r[2] && subRen[r[2]]) r[2] = subRen[r[2]];
    });
    if (vals.length) sh.getRange(2, 1, vals.length, 4).setValues(vals);
    const own = vals.filter(r => r[0] === type && r[1] === cat)[0], color = o.color || (own ? own[3] : newColor_(type, cat, vals.map(r => ({ type: r[0], color: r[3] }))));
    if (!found) sh.appendRow([type, cat, '', color]);
    const have = vals.filter(r => r[0] === type && r[1] === cat && r[2]).map(r => String(r[2]));
    (o.newSubs || []).map(s => String(s || '').trim()).filter(s => s && have.indexOf(s) < 0).forEach(s => sh.appendRow([type, cat, s, color]));
    // Finance rows
    if (catRen || Object.keys(subRen).length) {
      backupTab_('Finance');
      const fin = sheet_('Finance');
      const fl = fin.getLastRow();
      if (fl > 1) {
        const rng = fin.getRange(2, 3, fl - 1, 5); // Type .. Subcategory
        const fv = rng.getValues();
        let changed = false;
        fv.forEach(r => {
          if (r[0] !== type || r[3] !== o.origCat) return;
          if (catRen) { r[3] = cat; changed = true; }
          if (r[4] && subRen[r[4]]) { r[4] = subRen[r[4]]; changed = true; }
        });
        if (changed) fin.getRange(2, 6, fl - 1, 2).setValues(fv.map(r => [r[3], r[4]]));
      }
    }
    return true;
  });
}
