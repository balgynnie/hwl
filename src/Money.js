// hwl - Money (section 7.4). Transfers and adjustments never count as spending or income.

function financeAll_() {
  const sh = ss_().getSheetByName('Finance');
  if (!sh || sh.getLastRow() < 2) return [];
  const tz = tz_();
  const vals = sh.getRange(2, 1, sh.getLastRow() - 1, 10).getValues();
  const out = [];
  for (let i = 0; i < vals.length; i++) {
    const r = vals[i];
    const date = ymdOf_(r[0], tz);
    if (!date) continue;
    out.push({ row: i + 2, date, time: hmOf_(r[1], tz), type: str_(r[2]), account: str_(r[3]), to: str_(r[4]),
      cat: str_(r[5]), sub: str_(r[6]), amount: num_(r[7]), note: str_(r[8]), toAmount: r[9] === '' ? null : num_(r[9]) });
  }
  return out;
}

function accountsAll_() {
  return objects_('Accounts').map(r => ({
    name: str_(r.Name), currency: str_(r.Currency) || 'KZT', start: num_(r['Starting balance']),
    active: r.Active === '' ? true : isTrue_(r.Active), order: num_(r.Order), row: r._row
  })).filter(a => a.name).sort((a, b) => a.order - b.order);
}

function categoriesAll_() {
  return objects_('Categories').map(r => ({ type: str_(r.Type), cat: str_(r.Category), sub: str_(r.Subcategory), color: str_(r.Color) || '#8E8E93', row: r._row }))
    .filter(c => c.cat);
}

function balances_(fin, accounts) {
  const b = {};
  accounts.forEach(a => b[a.name] = a.start);
  fin.forEach(f => {
    if (f.type === 'Income') b[f.account] = (b[f.account] || 0) + f.amount;
    else if (f.type === 'Expense') b[f.account] = (b[f.account] || 0) - f.amount;
    else if (f.type === 'Transfer') { b[f.account] = (b[f.account] || 0) - f.amount; b[f.to] = (b[f.to] || 0) + (f.toAmount === null ? f.amount : f.toAmount); }
    else if (f.type === 'Adjustment') b[f.account] = (b[f.account] || 0) + f.amount;
  });
  Object.keys(b).forEach(k => b[k] = Math.round(b[k] * 100) / 100);
  return b;
}

function fmtShort_(ymd) { const p = parts_(ymd); return p[2] + ' ' + MONTHS[p[1] - 1].slice(0, 3); }

// ---------- currencies (KZT, USD, EUR) ----------

function rates_() {
  const st = settings_();
  return { KZT: 1, USD: num_(st.rateUSD) || 0, EUR: num_(st.rateEUR) || 0 };
}

function currencyOf_() {
  const m = {};
  accountsAll_().forEach(a => m[a.name] = (a.currency || 'KZT').toUpperCase());
  return m;
}

// Everything the Money screen needs, in one answer: all operations, accounts, categories, rates, subscriptions.
// The app counts periods, filters and search on the device, so switching and searching need no server call.
// ops rows: [row, date, time, type, account, to, category, subcategory, amount, note, toAmount]; type and names are indexes into `names`.
function getFinance() { return cached_('getFinance', [], () => getFinance_()); }
function getFinance_() {
  ensureSchema_();
  const names = [''], at = { '': 0 };
  const ix = v => { if (!(v in at)) { at[v] = names.length; names.push(v); } return at[v]; };
  const ops = financeAll_().map(f => {
    const r = [f.row, f.date, f.time || '', ix(f.type), ix(f.account), ix(f.to), ix(f.cat), ix(f.sub), f.amount, f.note];
    if (f.toAmount !== null) r.push(f.toAmount);
    return r;
  });
  return {
    today: today_(), names, ops, rates: rates_(), subs: subsSummary_().list,
    accounts: accountsAll_().map(a => ({ name: a.name, currency: (a.currency || 'KZT').toUpperCase(), active: a.active, start: a.start })),
    cats: categoriesAll_().map(c => ({ type: c.type, cat: c.cat, sub: c.sub, color: c.color }))
  };
}

// Bills of one month (missing ones are created from the monthly series).
function getBills(ym) { return cached_('getBills', [ym], () => { ensureSchema_(); return billsFor_(/^\d{4}-\d{2}$/.test(ym || '') ? ym : today_().slice(0, 7)); }); }

// Texts used before, for suggestions while typing: the most used first, then the most recent (at most 500).
function titles_(list) {
  const m = {};
  list.forEach((t, i) => {
    const n = String(t || '').replace(/\s+/g, ' ').trim(); if (!n || n.length > 120) return;
    const k = n.toLowerCase(), o = m[k] || (m[k] = { c: 0 });
    o.c++; o.i = i; o.n = n;
  });
  return Object.keys(m).map(k => m[k]).sort((a, b) => b.c - a.c || b.i - a.i).slice(0, 500).map(o => o.n);
}

function saveOp(o) {
  const type = String(o.type || '');
  if (['Expense', 'Income', 'Transfer'].indexOf(type) < 0) throw new Error('Choose a type.');
  const amount = Number(String(o.amount).replace(',', '.'));
  if (!(amount > 0)) throw new Error('Enter an amount.');
  if (!o.account) throw new Error('Choose an account.');
  if (type !== 'Transfer' && !String(o.cat || '').trim()) throw new Error('Choose a category.');
  if (type === 'Transfer' && (!o.to || o.to === o.account)) throw new Error('Choose another account to transfer to.');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(o.date || '')) throw new Error('Choose a date.');
  const cur = currencyOf_();
  let toAmount = '';
  if (type === 'Transfer' && cur[o.account] !== cur[o.to]) {
    toAmount = Number(String(o.toAmount).replace(',', '.'));
    if (!(toAmount > 0)) throw new Error('Enter how much arrived in ' + cur[o.to] + '.');
  }
  if (!o.time) o.time = o.row ? '' : Utilities.formatDate(new Date(), tz_(), 'HH:mm');
  const row = [dateCell_(o.date), String(o.time || ''), type, o.account, type === 'Transfer' ? o.to : '',
    type === 'Transfer' ? '' : (o.cat || ''), type === 'Transfer' ? '' : (o.sub || ''), amount, String(o.note || ''), toAmount];
  return withLock_(() => {
    const sh = sheet_('Finance');
    let r;
    if (o.row) {
      checkOp_(Number(o.row), o.origDate, o.origAmount);
      r = Number(o.row);
      sh.getRange(r, 1, 1, 10).setValues([row]);
    } else {
      sh.appendRow(row);
      r = sh.getLastRow();
    }
    sh.getRange(r, 1).setNumberFormat('yyyy-mm-dd');
    sh.getRange(r, 2).setNumberFormat('@').setValue(String(o.time || ''));
    if (type !== 'Transfer' && o.cat) ensureCategory_(type, String(o.cat), String(o.sub || ''));
    return r;
  });
}

// A category or subcategory typed in a form becomes a real one (visible in lists, filters and Settings).
function ensureCategory_(type, cat, sub) {
  const sh = sheet_('Categories');
  const last = sh.getLastRow();
  const vals = last > 1 ? sh.getRange(2, 1, last - 1, 4).getValues() : [];
  const same = vals.filter(r => r[0] === type && r[1] === cat);
  const color = same.length ? same[0][3] : newColor_(type, cat, vals.map(r => ({ type: r[0], color: r[3] })));
  if (!same.some(r => !r[2])) sh.appendRow([type, cat, '', color]);
  if (sub && !same.some(r => r[2] === sub)) sh.appendRow([type, cat, sub, color]);
}
// ---------- category colours ----------
// Rule: categories used often get the MAIN colours (as different from each other as possible),
// rare ones get SHADES (a deeper, lighter or neighbouring tone, still not equal to any other).
// 'Другое' is always grey. Colours already chosen never change by themselves.
// The same lists are in app.js.html (H.COLORS).
const H_MAIN_ = ['#FF9500', '#007AFF', '#34C759', '#FF2D55', '#AF52DE', '#FFCC00', '#30B0C7', '#9A6233'];
const H_SHADES_ = ['#0F9272', '#AEBE1C', '#7FD3FF', '#D0409C', '#5856D6', '#CDB2FF', '#F2AE8C', '#9FE5B5', '#F99FCB', '#3E6FA8', '#FF3B30'];
const H_GREY_ = '#8E8E93';

// First free colour of one type of categories. often = take it from MAIN first.
function pickColor_(used, often) {
  const up = used.map(c => String(c || '').toUpperCase()), list = often ? H_MAIN_.concat(H_SHADES_) : H_SHADES_.concat(H_MAIN_);
  const n = c => up.filter(u => u === c).length;
  return list.find(c => !n(c)) || list.slice().sort((a, b) => n(a) - n(b))[0];
}
// A new category has no history yet, so it is a rare one: a shade.
function newColor_(type, cat, cats) {
  if (String(cat).trim() === 'Другое') return H_GREY_;
  return pickColor_((cats || categoriesAll_()).filter(c => c.type === type).map(c => c.color), false);
}

// All colours again by the rule, only when asked: { 'Expense|Еда': '#FF9500', ... }
// Often = the first 8 of the type by the number of transactions in the last 12 months.
function planColors_() {
  const from = addDays_(today_(), -365), count = {}, out = {};
  financeAll_().forEach(f => { if (f.date >= from) count[f.type + '|' + f.cat] = (count[f.type + '|' + f.cat] || 0) + 1; });
  const cats = categoriesAll_();
  ['Expense', 'Income'].forEach(type => {
    const now = {};
    cats.filter(c => c.type === type).forEach(c => { if (!c.sub || !now[c.cat]) now[c.cat] = String(c.color).toUpperCase(); });
    const names = Object.keys(now).filter(n => n !== 'Другое').sort((a, b) => (count[type + '|' + b] || 0) - (count[type + '|' + a] || 0));
    const used = [];
    if (now['Другое']) out[type + '|Другое'] = H_GREY_;
    [[names.slice(0, H_MAIN_.length), H_MAIN_, true], [names.slice(H_MAIN_.length), H_SHADES_, false]].forEach(g => {
      // a category that already has a right colour keeps it
      g[0].forEach(n => { if (g[1].indexOf(now[n]) >= 0 && used.indexOf(now[n]) < 0) { out[type + '|' + n] = now[n]; used.push(now[n]); } });
      g[0].forEach(n => { if (!out[type + '|' + n]) { const c = pickColor_(used, g[2]); out[type + '|' + n] = c; used.push(c); } });
    });
  });
  return out;
}
// Run by hand from the Apps Script editor. Makes a copy of the Categories tab first.
function recolorCategories() {
  return withLock_(() => {
    const sh = sheet_('Categories'), last = sh.getLastRow(), plan = planColors_();
    if (last < 2) return plan;
    backupTab_('Categories');
    const r = sh.getRange(2, 1, last - 1, 4);
    r.setValues(r.getValues().map(v => [v[0], v[1], v[2], plan[v[0] + '|' + v[1]] || v[3]]));
    return plan;
  });
}

// The row must still hold the same operation: date and amount.
function checkOp_(row, date, amount) {
  const sh = checkRow_('Finance', row, 'Date', date);
  if (amount !== undefined && amount !== null && num_(sh.getRange(row, 8).getValue()) !== Number(amount)) throw new Error('This row changed. Reload and try again.');
  return sh;
}

function deleteOp(row, origDate, origAmount) {
  return withLock_(() => {
    const sh = checkOp_(Number(row), origDate, origAmount);
    const vals = sh.getRange(Number(row), 1, 1, 10).getValues()[0];
    sh.deleteRow(Number(row));
    return vals.map(v => v instanceof Date ? ymdOf_(v, tz_()) : v);
  });
}

function restoreOp(vals) {
  return withLock_(() => {
    const sh = sheet_('Finance');
    vals[0] = dateCell_(vals[0]);
    sh.appendRow(vals);
    sh.getRange(sh.getLastRow(), 1).setNumberFormat('yyyy-mm-dd');
    return sh.getLastRow();
  });
}

// "Edit balances": the user types the real balance, the difference becomes an Adjustment row.
function editBalances(actual) {
  const today = today_();
  const tz = tz_();
  return withLock_(() => {
    const bal = balances_(financeAll_(), accountsAll_());
    const sh = sheet_('Finance');
    let n = 0;
    Object.keys(actual || {}).forEach(name => {
      const want = Number(String(actual[name]).replace(/\s/g, '').replace(',', '.'));
      if (isNaN(want)) return;
      const diff = Math.round((want - (bal[name] || 0)) * 100) / 100;
      if (!diff) return;
      sh.appendRow([dateCell_(today), Utilities.formatDate(new Date(), tz, 'HH:mm'), 'Adjustment', name, '', '', '', diff, 'Balance correction', '']);
      sh.getRange(sh.getLastRow(), 1).setNumberFormat('yyyy-mm-dd');
      n++;
    });
    return n;
  });
}

// ---------- Subscriptions and bills ----------

function subsAll_() {
  const tz = tz_();
  return objects_('Subscriptions').map(r => ({
    name: str_(r.Name), amount: num_(r.Amount), period: str_(r.Period) || 'Monthly', next: ymdOf_(r['Next date'], tz),
    payment: str_(r.Payment) || 'Auto', card: str_(r['Account or card']), recipient: str_(r.Recipient), phone: str_(r.Phone),
    active: r.Active === '' ? true : isTrue_(r.Active), note: str_(r.Note), started: ymdOf_(r.Started, tz), ends: ymdOf_(r.Ends, tz), kind: str_(r.Kind), row: r._row
  })).filter(s => s.name).map(s => {
    const today = today_();
    let n = s.next, g = 0;
    while (n && n < today && g++ < 60) n = advance_(n, s.period);
    return Object.assign(s, { next: n });
  });
}

function monthlyOf_(s) {
  const p = s.period.toLowerCase();
  return p.indexOf('year') === 0 ? s.amount / 12 : (p.indexOf('week') === 0 ? s.amount * 52 / 12 : s.amount);
}

function subsSummary_() {
  const today = today_();
  const real = subsAll_().filter(s => s.kind !== 'Bill');
  const subs = real.filter(s => s.active && !(s.ends && s.ends < today));
  const monthly = subs.reduce((t, s) => t + monthlyOf_(s), 0);
  const next = subs.filter(s => s.next).sort((a, b) => a.next < b.next ? -1 : 1)[0] || null;
  return { count: subs.length, monthly: Math.round(monthly), yearly: Math.round(monthly * 12), next, list: real };
}

function advance_(ymd, period) {
  const p = String(period || 'Monthly').toLowerCase();
  if (p.indexOf('year') === 0) return nextDate_('yearly:' + ymd.slice(5), ymd);
  if (p.indexOf('week') === 0) return addDays_(ymd, 7);
  return nextDate_('monthly:' + Number(ymd.slice(8)), ymd);
}

function subsCategory_() {
  const cats = categoriesAll_().filter(c => c.type === 'Expense').map(c => c.cat);
  return cats.indexOf('Подписки') >= 0 ? 'Подписки' : 'Subscriptions';
}

// Subscriptions never write transactions (payments are entered by hand). Only the next date moves forward.
function runAutoSubscriptions_() {
  const today = today_();
  withLock_(() => {
    subsAll_().forEach(s => {
      if (!s.active || !s.next || s.next >= today) return;
      let next = s.next, guard = 0;
      while (next < today && guard++ < 60) next = advance_(next, s.period);
      updateObj_('Subscriptions', s.row, { 'Next date': next }, ['Next date']);
    });
  });
}

function billMonth_(period, r, today) {
  if (period === 'year') return r.from.slice(0, 4) === today.slice(0, 4) ? today.slice(0, 7) : r.from.slice(0, 4) + '-12';
  return r.from.slice(0, 7);
}

function ensureMonthBills_(ym) {
  ym = ym || today_().slice(0, 7);
  withLock_(() => {
    const have = {};
    objects_('Bills').forEach(b => { if (monthKey_(b.Month) === ym) have[str_(b.Name)] = 1; });
    subsAll_().forEach(s => {
      if (!s.active || have[s.name]) return;
      if (s.started ? s.started.slice(0, 7) > ym : ym < today_().slice(0, 7)) return;
      if (s.ends && s.ends.slice(0, 7) < ym) return;
      const p = ym.split('-').map(Number);
      const due = s.next ? ymd_(p[0], p[1], Math.min(Number(s.next.slice(8)), daysInMonth_(p[0], p[1]))) : '';
      appendObj_('Bills', { Month: ym, Name: s.name, Amount: s.amount, Due: due, Recipient: s.recipient, Phone: s.phone, Paid: false, 'Paid date': '', Note: s.note }, ['Due', 'Paid date']);
    });
  });
}

function monthKey_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, tz_(), 'yyyy-MM');
  const m = String(v || '').match(/^(\d{4})-(\d{2})/);
  return m ? m[1] + '-' + m[2] : '';
}

function billsFor_(ym) {
  const tz = tz_();
  try {
    const have = {}; objects_('Bills').forEach(b => { if (monthKey_(b.Month) === ym) have[str_(b.Name)] = 1; });
    const cur = today_().slice(0, 7);
    if (ym <= addMonths_(cur, 12) && subsAll_().some(x => x.active && !have[x.name] && (x.started ? x.started.slice(0, 7) <= ym : ym >= cur) && !(x.ends && x.ends.slice(0, 7) < ym))) ensureMonthBills_(ym);
  } catch (e) { console.error(e); }
  // order of adding: a name keeps the place of its first bill; new ones go to the bottom
  const first = {};
  objects_('Bills').forEach(b => { const n = str_(b.Name); if (!(n in first) || b._row < first[n]) first[n] = b._row; });
  return objects_('Bills').filter(b => monthKey_(b.Month) === ym).map(b => ({
    row: b._row, name: str_(b.Name), amount: num_(b.Amount), due: ymdOf_(b.Due, tz), recipient: str_(b.Recipient),
    phone: str_(b.Phone), paid: isTrue_(b.Paid), paidDate: ymdOf_(b['Paid date'], tz), note: str_(b.Note),
    series: (subsAll_().filter(x => x.kind === 'Bill' && x.name === str_(b.Name))[0] || null)
  })).sort((a, b) => (first[a.name] - first[b.name]) || (a.row - b.row));
}

// Mark a bill paid or not. No transaction is written (payments are entered by hand).
function markBill(row, name, paid) {
  const today = today_();
  return withLock_(() => {
    checkRow_('Bills', Number(row), 'Name', name);
    updateObj_('Bills', Number(row), paid ? { Paid: true, 'Paid date': today } : { Paid: false, 'Paid date': '' }, ['Paid date']);
    if (paid) {
      const s = subsAll_().filter(x => x.name === name && x.active)[0];
      if (s && s.next && s.next <= today) {
        let next = s.next, guard = 0;
        while (next <= today && guard++ < 60) next = advance_(next, s.period);
        updateObj_('Subscriptions', s.row, { 'Next date': next }, ['Next date']);
      }
    }
    return true;
  });
}

// a phone number stays text in the sheet (otherwise "+1 555..." turns into a number and loses the plus)
function textCell_(v) { v = String(v || '').trim(); return v ? "'" + v : ''; }

// Add or edit a bill. With repeat: it becomes a monthly manual subscription, so a bill appears every month.
function saveBill(o) {
  if (!o || !String(o.name || '').trim()) throw new Error('Name is empty.');
  const name = String(o.name).trim(), amount = Number(String(o.amount).replace(/\s/g, '').replace(',', '.')) || 0, phone = textCell_(o.phone);
  return withLock_(() => {
    if (o.row) {
      checkRow_('Bills', Number(o.row), 'Name', o.origName);
      const series = subsAll_().filter(x => x.kind === 'Bill' && x.name === o.origName)[0];
      if (series) {
        materializeBills_(series);
        updateObj_('Subscriptions', series.row, { Name: name, Amount: amount, Ends: o.ends || '', Phone: phone }, ['Ends']);
        // later months of the series already created follow the new name and amount
        const ym = monthKey_(objects_('Bills').filter(b => b._row === Number(o.row))[0].Month);
        objects_('Bills').forEach(b => { if (str_(b.Name) === o.origName && monthKey_(b.Month) > ym && !isTrue_(b.Paid)) updateObj_('Bills', b._row, { Name: name, Amount: amount, Phone: phone }); });
      }
      updateObj_('Bills', Number(o.row), { Name: name, Amount: amount, Due: o.due || '', Phone: phone }, ['Due']);
      return Number(o.row);
    }
    const month = /^\d{4}-\d{2}$/.test(o.month || '') ? o.month : (o.due || today_()).slice(0, 7);
    if (o.repeat) {
      const next = o.due || '';
      appendObj_('Subscriptions', { Name: name, Amount: amount, Period: 'Monthly', 'Next date': next, Payment: 'Manual', 'Account or card': '', Recipient: '', Phone: phone, Active: true, Note: '', Started: o.due || (month + '-01'), Ends: o.ends || '', Kind: 'Bill' }, ['Next date', 'Started', 'Ends']);
    }
    return appendObj_('Bills', { Month: o.due ? o.due.slice(0, 7) : month, Name: name, Amount: amount, Due: o.due || '', Recipient: '', Phone: phone, Paid: false, 'Paid date': '', Note: '' }, ['Due', 'Paid date']);
  });
}

function deleteBill(row, name) {
  return withLock_(() => { checkRow_('Bills', Number(row), 'Name', name); sheet_('Bills').deleteRow(Number(row)); return true; });
}

function deleteSub(row, name) {
  return withLock_(() => { checkRow_('Subscriptions', Number(row), 'Name', name); sheet_('Subscriptions').deleteRow(Number(row)); return true; });
}

function saveSub(o) {
  if (!o || !String(o.name || '').trim()) throw new Error('Name is empty.');
  const obj = {
    Name: String(o.name).trim(), Amount: Number(o.amount) || 0, Period: o.period || 'Monthly', 'Next date': o.next || '',
    Payment: o.payment || 'Auto', 'Account or card': String(o.card || '').replace(/^.*?(\d{4})$/, '$1'), Recipient: o.recipient || '',
    Phone: textCell_(o.phone), Active: o.active !== false, Note: o.note || ''
  };
  if (!o.row) obj.Started = o.next || today_();
  obj.Ends = o.ends || '';
  delete obj.Note;
  return withLock_(() => {
    if (o.row) {
      checkRow_('Subscriptions', Number(o.row), 'Name', o.origName);
      const old = subsAll_().filter(x => x.row === Number(o.row))[0];
      if (old) materializeBills_(old);
      updateObj_('Subscriptions', Number(o.row), obj, ['Next date', 'Ends']);
      // bills of this month and later (not yet paid) take the new name and amount
      const cur = today_().slice(0, 7);
      objects_('Bills').forEach(b => { if (str_(b.Name) === o.origName && monthKey_(b.Month) >= cur && !isTrue_(b.Paid)) updateObj_('Bills', b._row, { Name: obj.Name, Amount: obj.Amount }); });
      return o.row;
    }
    return appendObj_('Subscriptions', obj, ['Next date', 'Started', 'Ends']);
  });
}

function addMonths_(ym, n) { let y = Number(ym.slice(0, 4)), m = Number(ym.slice(5)) + n; while (m > 12) { m -= 12; y++; } while (m < 1) { m += 12; y--; } return y + '-' + ('0' + m).slice(-2); }

// Create the missing bills of a subscription from its first month up to this month, with its current amount,
// so that a later price change does not rewrite earlier months.
function materializeBills_(sub) {
  if (!sub || !sub.active) return;
  const cur = today_().slice(0, 7);
  let ym = sub.started ? sub.started.slice(0, 7) : cur, guard = 0;
  const have = {};
  objects_('Bills').forEach(b => { if (str_(b.Name) === sub.name) have[monthKey_(b.Month)] = 1; });
  while (ym <= cur && guard++ < 120) {
    if (!have[ym] && !(sub.ends && sub.ends.slice(0, 7) < ym)) {
      const p = ym.split('-').map(Number);
      const due = sub.next ? ymd_(p[0], p[1], Math.min(Number(sub.next.slice(8)), daysInMonth_(p[0], p[1]))) : '';
      appendObj_('Bills', { Month: ym, Name: sub.name, Amount: sub.amount, Due: due, Recipient: sub.recipient, Phone: sub.phone, Paid: false, 'Paid date': '', Note: '' }, ['Due', 'Paid date']);
    }
    ym = addMonths_(ym, 1);
  }
  clearMemo_();
}
