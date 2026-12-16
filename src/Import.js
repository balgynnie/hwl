// hwl - one-time Money Manager import (section 9). Needs an IMPORT_DATA constant, which is private and is not in this repository.

function importStatus() {
  const f = ss_().getSheetByName('Finance');
  return { done: !!(f && f.getLastRow() > 1), available: typeof IMPORT_DATA !== 'undefined', rows: typeof IMPORT_DATA !== 'undefined' ? IMPORT_DATA.finance.length : 0 };
}

function runFinanceImport() {
  ensureSchema_();
  if (typeof IMPORT_DATA === 'undefined') throw new Error('No import data.');
  return withLock_(() => {
    const ss = ss_();
    const fin = sheet_('Finance'), acc = sheet_('Accounts'), cat = sheet_('Categories');
    if (fin.getLastRow() > 1) throw new Error('Finance already has rows. Import was done before.');
    const tzs = ss.getSpreadsheetTimeZone();
    const D = s => Utilities.parseDate(s, tzs, 'yyyy-MM-dd');

    if (acc.getLastRow() < 2) {
      acc.getRange(2, 1, IMPORT_DATA.accounts.length, 5).setValues(IMPORT_DATA.accounts);
    }
    if (cat.getLastRow() < 2) {
      cat.getRange(2, 1, IMPORT_DATA.categories.length, 4).setValues(IMPORT_DATA.categories);
    }
    const rows = IMPORT_DATA.finance.map(r => [D(r[0]), r[1], r[2], r[3], r[4], r[5], r[6], r[7], r[8], r[9]]);
    fin.getRange(2, 2, rows.length, 1).setNumberFormat('@');
    for (let i = 0; i < rows.length; i += 1000) {
      const part = rows.slice(i, i + 1000);
      fin.getRange(2 + i, 1, part.length, 10).setValues(part);
    }
    fin.getRange(2, 1, rows.length, 1).setNumberFormat('yyyy-mm-dd');
    SpreadsheetApp.flush();
    return importReport_();
  });
}

// Compare what is in the sheet with the totals computed from the source file.
function importReport_() {
  const list = financeAll_();
  const byType = {}, totals = {};
  list.forEach(f => {
    byType[f.type] = (byType[f.type] || 0) + 1;
    const y = f.date.slice(0, 4);
    totals[f.type] = totals[f.type] || {};
    totals[f.type][y] = (totals[f.type][y] || 0) + f.amount;
  });
  const exp = IMPORT_DATA.expected;
  const lines = [];
  let ok = list.length === exp.rows;
  lines.push({ k: 'Rows', got: list.length, want: exp.rows, ok: list.length === exp.rows });
  Object.keys(exp.byType).forEach(t => {
    const good = byType[t] === exp.byType[t]; ok = ok && good;
    lines.push({ k: t + ' rows', got: byType[t] || 0, want: exp.byType[t], ok: good });
  });
  Object.keys(exp.totals).forEach(t => Object.keys(exp.totals[t]).forEach(y => {
    const got = Math.round(((totals[t] || {})[y] || 0) * 100) / 100, want = exp.totals[t][y];
    const good = Math.abs(got - want) < 0.01; ok = ok && good;
    lines.push({ k: t + ' ' + y, got, want, ok: good });
  }));
  const bal = balances_(list, accountsAll_());
  return { ok, lines, balances: bal, flags: IMPORT_DATA.flags };
}
