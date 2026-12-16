// hwl - habits (section 7.5): no streaks, only done / not done.

function habitsAll_() {
  const tz = tz_();
  return objects_('Habits').map(r => ({
    id: str_(r.ID), name: str_(r.Name), schedule: str_(r.Schedule) || 'daily', times: Math.max(1, num_(r['Times per day']) || 1),
    color: str_(r.Color) || '#007AFF', auto: str_(r['Auto source']).toLowerCase(), active: r.Active === '' ? true : isTrue_(r.Active),
    order: num_(r.Order), starts: ymdOf_(r.Starts, tz), ends: ymdOf_(r.Ends, tz), row: r._row
  })).filter(h => h.id && h.name).sort((a, b) => a.order - b.order);
}

// Everything needed to answer "planned?" and "done?" for dates in [from, to].
function habitCtx_(from, to) {
  const tz = tz_();
  const histFrom = addDays_(from, -62);
  const logs = {};
  rows_('HabitLog', 3).forEach(r => {
    const d = ymdOf_(r[0], tz), id = str_(r[1]);
    if (!d || !id || d < histFrom || d > to) return;
    (logs[id] = logs[id] || {})[d] = (logs[id][d] || 0) + num_(r[2]);
  });
  const diary = {};
  journalStats_(tz).diaryDates.forEach(d => { if (d >= histFrom && d <= to) diary[d] = 1; });
  const reading = {};
  const rl = ss_().getSheetByName('ReadingLog');
  if (rl) rows_('ReadingLog', 3).forEach(r => { const d = ymdOf_(r[0], tz); if (d >= histFrom && d <= to) reading[d] = (reading[d] || 0) + num_(r[2]); });
  const st = settings_();
  return { habits: habitsAll_(), logs, diary, reading, minRead: num_(st.readingMinutesForHabit) || 5, from, to, tz, histFrom };
}

// automatic habits are done by their source, but a manual tick also counts
function habitCount_(h, d, ctx) {
  const manual = Math.min(h.times, (ctx.logs[h.id] && ctx.logs[h.id][d]) || 0);
  if (h.auto === 'diary' && ctx.diary[d]) return h.times;
  if (h.auto === 'reading' && (ctx.reading[d] || 0) >= ctx.minRead) return h.times;
  return manual;
}

function habitDone_(h, d, ctx) { return habitCount_(h, d, ctx) >= h.times; }

function habitPlanned_(h, d, ctx) {
  if ((h.starts && d < h.starts) || (h.ends && d > h.ends)) return false;
  const s = h.schedule;
  let m;
  if (s === 'daily' || !s) return true;
  if ((m = s.match(/^weekly:([A-Z,]+)$/))) return m[1].split(',').indexOf(WD[wdOf_(d)]) >= 0;
  if ((m = s.match(/^monthly:(\d+|last)$/))) {
    const p = parts_(d), dim = daysInMonth_(p[0], p[1]);
    return p[2] === (m[1] === 'last' ? dim : Math.min(Number(m[1]), dim));
  }
  if (/^every:\d+:d$/.test(s)) return habitDone_(h, d, ctx) || habitEveryDue_(h, d, ctx);
  return true;
}

// every:N:d (gym): a day with a visit counts as done. After the last visit
// the first N days off are rest; then one miss is counted every N days (N = 2: days 3, 5, 7... off are misses).
function habitEveryDue_(h, d, ctx) {
  const n = Number(h.schedule.split(':')[1]) || 2, k = habitEveryK_(h, d, ctx);
  return k > n && (k - n - 1) % n === 0;
}

// days since the last visit (1 = the day after)
function habitEveryK_(h, d, ctx) {
  for (let i = 1; i < 400; i++) {
    const p = addDays_(d, -i);
    if ((h.starts && p < h.starts) || p < ctx.histFrom || habitDone_(h, p, ctx)) return i;
  }
  return 400;
}

// an every:N day that is not a miss day: it counts only when ticked
function habitFlex_(h, d, ctx) {
  return /^every:\d+:d$/.test(h.schedule) && !habitEveryDue_(h, d, ctx);
}

// every:N habits in day lists: hidden for the first N-1 days after a visit,
// shown on day N and then every day until the next visit (`optional` = not a miss day, counts only when ticked)
function habitOptional_(h, d, ctx) {
  const n = Number(String(h.schedule).split(':')[1]) || 2;
  return /^every:\d+:d$/.test(h.schedule) && !((h.starts && d < h.starts) || (h.ends && d > h.ends)) && !habitPlanned_(h, d, ctx) && habitEveryK_(h, d, ctx) >= n;
}

// Per-day summary for a range: { ymd: { planned, done, pct } } over active habits.
function habitDays_(ctx, from, to) {
  const out = {};
  for (let d = from; d <= to; d = addDays_(d, 1)) {
    let planned = 0, done = 0;
    ctx.habits.forEach(h => {
      if (!h.active || !habitPlanned_(h, d, ctx)) return;
      planned++;
      if (habitDone_(h, d, ctx)) done++;
    });
    out[d] = { planned, done, pct: planned ? Math.round(done / planned * 100) : null };
  }
  return out;
}

// Habits list for one day (Home Today block).
function habitsForDay_(ctx, d) {
  return ctx.habits.filter(h => h.active && (habitPlanned_(h, d, ctx) || habitOptional_(h, d, ctx))).map(h => Object.assign({
    id: h.id, name: h.name, color: h.color, times: h.times, count: habitCount_(h, d, ctx), auto: h.auto, schedule: h.schedule
  }, habitFlex_(h, d, ctx) ? { optional: true } : {}));
}

function monthHabitStats_(ctx, ym, upTo) {
  const p = ym.split('-').map(Number);
  const first = ym + '-01', last = ymd_(p[0], p[1], daysInMonth_(p[0], p[1]));
  const end = upTo && upTo < last ? upTo : last;
  let planned = 0, done = 0;
  const days = habitDays_(ctx, first, end);
  Object.keys(days).forEach(d => { planned += days[d].planned; done += days[d].done; });
  return { planned, done, pct: planned ? Math.round(done / planned * 100) : null, days };
}

// Track screen: one month.
function getTrack(ym) { return cached_('getTrack', [ym], () => getTrack_(ym)); }
function getTrack_(ym) {
  ensureSchema_();
  const tz = tz_(), today = today_();
  ym = /^\d{4}-\d{2}$/.test(ym || '') ? ym : today.slice(0, 7);
  const p = ym.split('-').map(Number);
  const first = ym + '-01', last = ymd_(p[0], p[1], daysInMonth_(p[0], p[1]));
  const ctx = habitCtx_(first, last);
  const habits = ctx.habits.map(h => {
    let planned = 0, done = 0;
    const days = [];
    for (let d = first; d <= last; d = addDays_(d, 1)) {
      const pl = habitPlanned_(h, d, ctx), dn = habitDone_(h, d, ctx), future = d > today;
      const counted = pl && !future && h.active;
      if (counted) { planned++; if (dn) done++; }
      // o = counted only because of the tick (every:N rest day): unticking makes it a rest day again
      days.push(Object.assign({ d, s: dn ? 'done' : (future ? 'future' : (pl ? 'missed' : 'off')) }, counted ? { p: 1 } : {},
        counted && dn && /^every:/.test(h.schedule) && !habitEveryDue_(h, d, ctx) ? { o: 1 } : {}));
    }
    return { id: h.id, name: h.name, color: h.color, schedule: h.schedule, times: h.times, auto: h.auto, active: h.active, order: h.order, starts: h.starts, ends: h.ends,
      pct: planned ? Math.round(done / planned * 100) : null, planned, done, days };
  });
  const stats = monthHabitStats_(ctx, ym, today);
  const keys = Object.keys(stats.days).sort();
  const series = keys.map(d => stats.days[d].pct);
  return { ym, today, habits, pct: stats.pct, planned: stats.planned, done: stats.done, series,
    sp: keys.map(d => stats.days[d].planned), sd: keys.map(d => stats.days[d].done), daysInMonth: daysInMonth_(p[0], p[1]) };
}

// Set the done count for a habit on a date (late ticking allowed).
function setHabit(habitId, ymd, count) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(ymd || '')) throw new Error('Choose a date.');
  const tz = tz_();
  if (ymd > today_()) throw new Error('Future days cannot be ticked.');
  return withLock_(() => {
    const sh = sheet_('HabitLog');
    const last = sh.getLastRow();
    const vals = last > 1 ? sh.getRange(2, 1, last - 1, 3).getValues() : [];
    // the first row of that day gets the count; any extra rows of the same day go to 0 (they were adding up before)
    let found = false;
    for (let i = 0; i < vals.length; i++) {
      if (ymdOf_(vals[i][0], tz) === ymd && str_(vals[i][1]) === habitId) {
        const v = found ? 0 : Math.max(0, Number(count) || 0);
        if (Number(vals[i][2]) !== v) sh.getRange(i + 2, 3).setValue(v);
        found = true;
      }
    }
    if (found || !Number(count)) return true;
    sh.appendRow([dateCell_(ymd), habitId, Number(count)]);
    sh.getRange(sh.getLastRow(), 1).setNumberFormat('yyyy-mm-dd');
    return true;
  });
}

function markPrayer_() {
  const h = habitsAll_().filter(x => x.auto === 'prayer' && x.active)[0];
  if (!h) return;
  const today = today_();
  const ctx = habitCtx_(today, today);
  if (!habitDone_(h, today, ctx)) setHabit(h.id, today, h.times);
}

function saveHabit(o) {
  if (!o || !String(o.name || '').trim()) throw new Error('Name is empty.');
  const sched = String(o.schedule || 'daily');
  if (!/^(daily|weekly:[A-Z,]+|every:\d+:d|monthly:(\d+|last))$/.test(sched)) throw new Error('Check the schedule.');
  return withLock_(() => {
    const obj = { Name: String(o.name).trim(), Schedule: sched, 'Times per day': Math.max(1, Number(o.times) || 1), Color: o.color || '#007AFF', 'Auto source': o.auto || '', Active: true, Starts: o.starts || '', Ends: o.ends || '' };
    if (o.id) {
      const f = findById_('Habits', o.id);
      if (!f) throw new Error('Habit not found.');
      updateObj_('Habits', f.row, obj, ['Starts', 'Ends']);
      return o.id;
    }
    const id = newId_('h');
    const maxOrder = habitsAll_().reduce((m, h) => Math.max(m, h.order), 0);
    appendObj_('Habits', Object.assign({ ID: id, Order: maxOrder + 1 }, obj), ['Starts', 'Ends']);
    return id;
  });
}

function reorderHabits(ids) {
  return withLock_(() => {
    (ids || []).forEach((id, i) => { const f = findById_('Habits', id); if (f) updateObj_('Habits', f.row, { Order: i + 1 }); });
    return true;
  });
}

// Delete a habit (its old ticks in HabitLog stay).
function deleteHabit(id) {
  return withLock_(() => { const f = findById_('Habits', id); if (!f) throw new Error('Habit not found.'); sheet_('Habits').deleteRow(f.row); return true; });
}
