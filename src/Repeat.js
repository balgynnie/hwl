// hwl - repeat rules for tasks and events (section 7.2)
// daily | every:N:d | weekly:MON,WED | every:N:w:MON | monthly:15 | monthly:last | yearly:06-15 | '' (none)

const WD = ['SUN', 'MON', 'TUE', 'WED', 'THU', 'FRI', 'SAT'];

function daysInMonth_(y, m) { return new Date(Date.UTC(y, m, 0)).getUTCDate(); } // m = 1..12

function ymd_(y, m, d) { return y + '-' + ('0' + m).slice(-2) + '-' + ('0' + d).slice(-2); }

function wdOf_(ymd) { const p = parts_(ymd); return new Date(Date.UTC(p[0], p[1] - 1, p[2])).getUTCDay(); }

// The first occurrence strictly after `from` (yyyy-mm-dd). '' when there is no repeat.
function nextDate_(rule, from) {
  rule = String(rule || '').trim();
  if (!rule) return '';
  let m;
  if (rule === 'daily') return addDays_(from, 1);
  if ((m = rule.match(/^every:(\d+):d$/))) return addDays_(from, Math.max(1, Number(m[1])));
  if ((m = rule.match(/^weekly:([A-Z,]+)$/))) {
    const set = m[1].split(',').map(s => WD.indexOf(s)).filter(i => i >= 0);
    if (!set.length) return '';
    for (let i = 1; i <= 7; i++) { const d = addDays_(from, i); if (set.indexOf(wdOf_(d)) >= 0) return d; }
  }
  if ((m = rule.match(/^every:(\d+):w:([A-Z]{3})$/))) {
    const n = Math.max(1, Number(m[1])), wd = WD.indexOf(m[2]);
    if (wdOf_(from) === wd) return addDays_(from, 7 * n);
    for (let i = 1; i <= 7; i++) { const d = addDays_(from, i); if (wdOf_(d) === wd) return d; }
  }
  if ((m = rule.match(/^monthly:(\d+|last)$/))) {
    const p = parts_(from);
    const dayIn = (y, mo) => m[1] === 'last' ? daysInMonth_(y, mo) : Math.min(Number(m[1]), daysInMonth_(y, mo));
    let c = ymd_(p[0], p[1], dayIn(p[0], p[1]));
    if (c > from) return c;
    let y = p[0], mo = p[1] + 1; if (mo > 12) { mo = 1; y++; }
    return ymd_(y, mo, dayIn(y, mo));
  }
  if ((m = rule.match(/^yearly:(\d{2})-(\d{2})$/))) {
    const mo = Number(m[1]), d = Number(m[2]), p = parts_(from);
    let c = ymd_(p[0], mo, Math.min(d, daysInMonth_(p[0], mo)));
    if (c > from) return c;
    return ymd_(p[0] + 1, mo, Math.min(d, daysInMonth_(p[0] + 1, mo)));
  }
  return '';
}

// All occurrences of a repeating item between a and b (inclusive), starting from its anchor date.
function occurrences_(rule, anchor, a, b, max, until) {
  const out = [];
  if (!anchor) return out;
  if (!rule) { if (anchor >= a && anchor <= b) out.push(anchor); return out; }
  if (until && until < b) b = until;
  let d = anchor, guard = 0;
  while (d && d <= b && guard++ < (max || 800)) {
    if (d >= a) out.push(d);
    d = nextDate_(rule, d);
  }
  return out;
}

// Self-test for acceptance check 11 (run from the Check page).
function testRepeat_() {
  const cases = [
    ['every:2:d', '2026-11-30', '2026-12-02'],
    ['weekly:MON,WED', '2026-11-30', '2026-12-02'],
    ['weekly:MON,WED', '2026-12-02', '2026-12-07'],
    ['monthly:31', '2027-01-31', '2027-02-28'],
    ['monthly:31', '2028-01-31', '2028-02-29'],
    ['monthly:last', '2026-11-30', '2026-12-31'],
    ['yearly:06-15', '2026-11-30', '2027-06-15'],
    ['yearly:06-15', '2026-03-01', '2026-06-15'],
    ['every:2:w:MON', '2026-11-30', '2026-12-14'],
    ['daily', '2026-12-31', '2027-01-01']
  ];
  return cases.map(c => ({ rule: c[0], from: c[1], expected: c[2], got: nextDate_(c[0], c[1]), ok: nextDate_(c[0], c[1]) === c[2] }));
}
