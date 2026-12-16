// hwl - server API for the web app (called with google.script.run)

const WEEKDAYS = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];

function now_(tz) {
  const now = new Date();
  const today = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  return { now, today, hour: Number(Utilities.formatDate(now, tz, 'H')), hm: Utilities.formatDate(now, tz, 'HH:mm') };
}

function weekday_(ymd) {
  const p = parts_(ymd);
  return new Date(Date.UTC(p[0], p[1] - 1, p[2])).getUTCDay();
}

// Compact payload for Home. Never contains Diary, Dreams, Letters or Gratitude text.
function getBootstrap() { return cached_('getBootstrap', [], () => getBootstrap_()); }
function getBootstrap_() {
  ensureSchema_();
  const st = settings_();
  const tz = String(st.timezone || SETTINGS_DEFAULTS.timezone);
  const t = now_(tz);
  const today = t.today, p = parts_(today);
  const monthKey = today.slice(0, 7);
  const weekFrom = addDays_(today, -6);

  // Plan data
  const tasks = tasksAll_(), projects = projectsAll_();
  const events = eventsAll_();
  const assignments = assignmentsOpen_();

  // Habits: this month, last month, the 7-day strip
  const prevMonth = (() => { let y = p[0], m = p[1] - 1; if (m < 1) { m = 12; y--; } return y + '-' + ('0' + m).slice(-2); })();
  const ctx = habitCtx_(prevMonth + '-01', today);
  const mStats = monthHabitStats_(ctx, monthKey, today);
  const pStats = monthHabitStats_(ctx, prevMonth, null);
  const gym = ctx.habits.filter(h => /gym|зал|спорт/i.test(h.name))[0];
  let gymVisits = 0;
  if (gym) for (let d = monthKey + '-01'; d <= today; d = addDays_(d, 1)) if (habitDone_(gym, d, ctx)) gymVisits++;
  let readMin = 0;
  Object.keys(ctx.reading).forEach(d => { if (d.slice(0, 7) === monthKey) readMin += ctx.reading[d]; });

  // Tasks ring: closed this month / created or due this month
  const inMonth = x => x && x.slice(0, 7) === monthKey;
  const monthTasks = tasks.filter(x => !x.repeat && (inMonth(x.created) || inMonth(x.due) || inMonth(x.doneDate)));
  const closed = monthTasks.filter(x => isDone_(x) && inMonth(x.doneDate)).length;

  // Days of the strip
  const days = {};
  const week = [];
  const occ = eventOccurrences_(events, weekFrom, addDays_(today, 60));
  for (let i = -6; i <= 0; i++) {
    const d = addDays_(today, i);
    const dayAssign = assignments.filter(a => a.due && (d === today ? a.due <= today && a.status.toLowerCase() !== 'done' : a.due === d))
      .map(a => ({ id: a.id, title: a.title, sub: (a.due < d ? 'Overdue · ' : '') + (a.course || 'Study') + (a.time ? ' · ' + a.time : ''), done: a.status.toLowerCase() === 'done', late: a.due < d, kind: 'assignment' }));
    const pct = mStats.days[d] ? mStats.days[d].pct : (habitDays_(ctx, d, d)[d] || {}).pct;
    days[d] = {
      events: occ.filter(e => e.on === d).map(e => ({ id: e.id, title: e.title, date: e.date, start: e.start, end: e.end, place: e.place, repeat: e.repeat, until: e.until, note: e.note, skip: e.skip })),
      study: dayAssign,
      tasks: tasksForDay_(tasks, projects, d, today),
      habits: habitsForDay_(ctx, d)
    };
    week.push({ ymd: d, wd: WEEKDAYS[weekday_(d)], num: Number(d.slice(8)), pct: pct === undefined ? null : pct });
  }
  const nextEvent = occ.filter(e => e.on > today || (e.on === today && (!e.start || e.start >= t.hm)))[0] || null;

  // Exam
  const exams = examsAll_().filter(x => x.title && x.date >= today).sort((a, b) => a.date < b.date ? -1 : 1);
  const exam = exams[0] ? Object.assign({}, exams[0], { days: dayDiff_(today, exams[0].date) }) : null;

  // Birthdays
  const people = peopleList_(today);
  const birthday = people[0] ? { name: people[0].name, day: people[0].day, month: MONTHS[people[0].month - 1], days: people[0].days } : null;

  // Diary: days written this month, On this day (word counts only)
  const js = journalStats_(tz);
  const diaryDays = {};
  js.diaryDates.forEach(d => { if (d.slice(0, 7) === monthKey) diaryDays[d] = 1; });
  const otd = js.otd, dreamYears = js.dreamYears;
  const years = Object.keys(otd).sort((a, b) => otd[b] - otd[a] || (a < b ? 1 : -1));
  const onThisDay = years.length ? {
    year: years[0], words: otd[years[0]], years: years.length, dreams: dreamYears[years[0]] || 0,
    others: years.slice(1).map(y => ({ year: y, words: otd[y], dreams: dreamYears[y] || 0 }))
  } : null;

  // Letters arriving this morning (no text)
  const lm = lettersMeta_(tz, t);
  const arrivedToday = lm.arrived.filter(l => l.arrives === today);
  const letterToday = arrivedToday.length ? { written: arrivedToday[0].written, row: arrivedToday[0].row, count: arrivedToday.length } : null;

  // Money
  let payment = null;
  try { payment = homePayment_(today); } catch (e) { console.error(e); }

  const greeting = t.hour >= 5 && t.hour < 12 ? 'Good morning' : (t.hour >= 12 && t.hour < 18 ? 'Good afternoon' : 'Good evening');
  const openToday = days[today].tasks.concat(days[today].study).filter(x => !x.done).length;

  return {
    today, hour: t.hour, name: str_(st.userName) || 'Friend', greeting,
    dateLine: Utilities.formatDate(t.now, tz, 'EEEE, d MMMM').toUpperCase(),
    summary: {
      openTasks: openToday,
      nextEvent: nextEvent && nextEvent.on === today ? { time: nextEvent.start, title: nextEvent.title } : null,
      birthday: birthday && birthday.days <= 7 ? birthday : null
    },
    month: {
      name: MONTHS[p[1] - 1], diaryDays: Object.keys(diaryDays).length,
      gymVisits, readingHours: Math.round(readMin / 6) / 10, readingGoal: Number(st.readingGoalHoursPerMonth) || 20,
      habitsPct: mStats.pct, tasksPct: monthTasks.length ? Math.round(closed / monthTasks.length * 100) : null,
      habitsDelta: mStats.pct !== null && pStats.pct !== null ? mStats.pct - pStats.pct : null,
      // counts so the app can move the rings at once when something is ticked
      habitsDone: mStats.done, habitsPlanned: mStats.planned, prevHabitsPct: pStats.pct, gymId: gym ? gym.id : '',
      tasksClosed: closed, tasksTotal: monthTasks.length,
      taskMonth: tasks.filter(x => !x.repeat).reduce((o, x) => { const b = inMonth(x.created) || inMonth(x.due); if (b || (isDone_(x) && inMonth(x.doneDate))) o[x.id] = [b ? 1 : 0, isDone_(x) && inMonth(x.doneDate) ? 1 : 0]; return o; }, {})
    },
    codeLen: unlockCode_().length, // the code window opens by itself after this many digits
    exam, birthday, onThisDay, letterToday, week, days, payment,
    projects: projects.map(x => ({ id: x.id, name: x.name, color: x.color, area: x.area }))
  };
}

// The nearest payment for Home. No sums here: money is seen only on the Money page.
function homePayment_(today) {
  let next = null;
  subsAll_().filter(s => s.active && s.next && s.next >= today).forEach(s => { if (!next || s.next < next.date) next = { name: s.name, date: s.next }; });
  billsFor_(today.slice(0, 7)).filter(b => !b.paid && b.due && b.due >= today).forEach(b => { if (!next || b.due < next.date) next = { name: b.name, date: b.due }; });
  if (next) next.days = dayDiff_(today, next.date);
  return next;
}

// One day for Home when a past day is picked (late ticking).
function getDay(ymd) {
  const today = today_();
  const ctx = habitCtx_(ymd, ymd);
  return {
    events: eventOccurrences_(eventsAll_(), ymd, ymd).map(e => ({ id: e.id, title: e.title, start: e.start, end: e.end, place: e.place })),
    tasks: tasksForDay_(tasksAll_(), projectsAll_(), ymd, today),
    habits: habitsForDay_(ctx, ymd)
  };
}

// 7.7: one random note per day, picked at the first open after 06:00, shown all day.
function noteOfDay_(tz, t) {
  const sh = ss_().getSheetByName('Notes');
  if (!sh) return { text: '', written: '', waiting: 0 };
  const read = () => sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues() : [];
  const yesterday = addDays_(t.today, -1);
  const find = (rows, day) => { for (let i = 0; i < rows.length; i++) if (ymdOf_(rows[i][2], tz) === day) return i; return -1; };
  const waitingOf = rows => rows.filter(r => String(r[1]).trim() && !ymdOf_(r[2], tz)).length;

  let rows = read();
  let i = find(rows, t.today);
  if (i < 0 && t.hour >= 6) {
    const lock = LockService.getDocumentLock(); lock.waitLock(20000);
    try {
      rows = read();
      i = find(rows, t.today);
      if (i < 0) {
        const pool = [];
        rows.forEach((r, k) => { if (String(r[1]).trim() && !ymdOf_(r[2], tz) && ymdOf_(r[0], tz) !== t.today) pool.push(k); });
        if (pool.length) {
          i = pool[Math.floor(Math.random() * pool.length)];
          sh.getRange(i + 2, 3).setValue(dateCell_(t.today)).setNumberFormat('yyyy-mm-dd');
          rows[i][2] = t.today;
        }
      }
    } finally { lock.releaseLock(); }
  }
  if (i < 0 && t.hour < 6) i = find(rows, yesterday);
  const waiting = waitingOf(rows);
  if (i < 0) return { text: '', written: '', waiting };
  return { text: String(rows[i][1]), written: ymdOf_(rows[i][0], tz), waiting };
}

// Write a note for future you (no code needed).
function saveNote(text) {
  if (!text || !String(text).trim()) throw new Error('Text is empty.');
  const tz = String(settings_().timezone || SETTINGS_DEFAULTS.timezone);
  const today = now_(tz).today;
  const lock = LockService.getDocumentLock(); lock.waitLock(20000);
  try {
    const sh = ss_().getSheetByName('Notes');
    sh.appendRow([dateCell_(today), String(text), '']);
    sh.getRange(sh.getLastRow(), 1).setNumberFormat('yyyy-mm-dd');
    const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
    return { waiting: rows.filter(r => String(r[1]).trim() && !ymdOf_(r[2], tz)).length };
  } finally { lock.releaseLock(); }
}

// Check page: row counts and checksums of private tabs, compared with the first baseline.
function getCheck() {
  const tz = ss_().getSpreadsheetTimeZone();
  const props = PropertiesService.getScriptProperties();
  const names = ['Diary', 'Dreams', 'Letters', 'Gratitude', 'Notes'];
  const cur = {};
  names.forEach(n => {
    const vals = rows_(n).map(r => r.map(v => v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : String(v)));
    const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, JSON.stringify(vals), Utilities.Charset.UTF_8);
    cur[n] = { rows: vals.length, hash: bytes.map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('').slice(0, 16) };
  });
  let base = props.getProperty('CHECK_BASELINE');
  if (!base) {
    base = JSON.stringify({ at: Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm'), data: cur });
    props.setProperty('CHECK_BASELINE', base);
  }
  base = JSON.parse(base);
  return {
    repeat: testRepeat_(),
    import: importStatus(),
    baselineAt: base.at,
    items: names.map(n => ({
      name: n, rows: cur[n].rows, hash: cur[n].hash,
      baseRows: base.data[n] ? base.data[n].rows : null, baseHash: base.data[n] ? base.data[n].hash : null
    }))
  };
}
