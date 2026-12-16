// hwl - Plan: tasks, projects, events (section 7.2). No reminders, no calendar: dates and optional times only.

const TASK_DATES = ['Due', 'Done date', 'Created', 'Repeat until'];

function tasksAll_() {
  const tz = tz_();
  return objects_('Tasks').map(r => ({
    id: str_(r.ID), title: str_(r.Title), area: str_(r.Area) || 'Personal', projectId: str_(r.ProjectID),
    due: ymdOf_(r.Due, tz), priority: str_(r.Priority), status: str_(r.Status) || 'Open', doneDate: ymdOf_(r['Done date'], tz),
    note: str_(r.Note), repeat: str_(r.Repeat), until: ymdOf_(r['Repeat until'], tz), created: ymdOf_(r.Created, tz), order: num_(r.Order), row: r._row
  })).filter(t => t.id && t.title);
}

function projectsAll_() {
  return objects_('Projects').map(r => ({
    id: str_(r.ID), name: str_(r.Name), area: str_(r.Area) || 'Personal', color: str_(r.Color) || '#007AFF',
    status: str_(r.Status) || 'Active', note: str_(r.Note), row: r._row
  })).filter(p => p.id && p.name);
}

function eventsAll_() {
  const tz = tz_();
  return objects_('Events').map(r => ({
    id: str_(r.ID), title: str_(r.Title), date: ymdOf_(r.Date, tz), start: hmOf_(r.Start, tz), end: hmOf_(r.End, tz),
    place: str_(r['Place or link']), note: str_(r.Note), repeat: str_(r.Repeat), until: ymdOf_(r['Repeat until'], tz),
    skip: str_(r.Skip).split(',').map(s => s.trim()).filter(Boolean), row: r._row
  })).filter(e => e.id && e.title && e.date);
}

function isDone_(t) { return t.status.toLowerCase() === 'done'; }

// Event occurrences in [a, b], sorted.
function eventOccurrences_(events, a, b) {
  const out = [];
  events.forEach(e => occurrences_(e.repeat, e.date, a, b, 800, e.until).forEach(d => { if ((e.skip || []).indexOf(d) < 0) out.push(Object.assign({}, e, { on: d })); }));
  return out.sort((x, y) => (x.on + (x.start || '99')) < (y.on + (y.start || '99')) ? -1 : 1);
}

// Tasks shown for a day on Home: open tasks due that day (and overdue when the day is today) + tasks done on that day.
function tasksForDay_(tasks, projects, d, today) {
  const pmap = {}; projects.forEach(p => pmap[p.id] = p);
  const list = tasks.filter(t => {
    // a done task stays on its own day; the day it was ticked matters only when it has no date
    if (isDone_(t)) return t.repeat ? false : (t.due ? t.due === d : t.doneDate === d);
    if (!t.due) return false;
    return d === today ? t.due <= today : t.due === d;
  }).map(t => {
    const p = pmap[t.projectId];
    return { id: t.id, title: t.title, done: isDone_(t), late: !isDone_(t) && t.due < d, due: t.due, repeat: t.repeat,
      area: t.area, projectId: t.projectId, priority: t.priority, note: t.note, until: t.until,
      sub: (!isDone_(t) && t.due < d ? 'Overdue · ' : '') + (p ? p.name : t.area), color: p ? p.color : '', order: t.order };
  });
  list.sort((a, b) => (a.done - b.done) || (b.late - a.late) || (a.order - b.order));
  return list;
}

function assignmentsOpen_() {
  const tz = tz_();
  const courses = {}; objects_('Courses').forEach(c => courses[str_(c.ID)] = str_(c.Name));
  return objects_('Assignments').map(r => {
    const due = r.Due instanceof Date ? r.Due : null;
    return {
      id: str_(r.ID), courseId: str_(r.CourseID), course: courses[str_(r.CourseID)] || '', unit: num_(r.Unit), type: str_(r.Type),
      title: str_(r.Title) || str_(r.Type), due: ymdOf_(r.Due, tz), time: due ? Utilities.formatDate(due, tz, 'HH:mm') : '',
      status: str_(r.Status) || 'Open', grade: r['Grade %'] === '' ? null : num_(r['Grade %']), row: r._row
    };
  }).filter(a => a.id);
}

function getPlan() { return cached_('getPlan', [], () => getPlan_()); }
function getPlan_() {
  ensureSchema_();
  const today = today_();
  const tasks = tasksAll_(), projects = projectsAll_();
  const projOut = projects.map(p => {
    const mine = tasks.filter(t => t.projectId === p.id && !t.repeat);
    const done = mine.filter(isDone_).length;
    return Object.assign({}, p, { total: mine.length, done, open: mine.length - done });
  });
  const events = eventOccurrences_(eventsAll_(), addDays_(today, -7), addDays_(today, 120));
  const assignments = assignmentsOpen_().filter(a => a.status.toLowerCase() !== 'done' || a.due >= addDays_(today, -14));
  return {
    today,
    tasks: tasks.filter(t => !isDone_(t) || (t.doneDate && t.doneDate >= addDays_(today, -60))),
    projects: projOut, events, assignments, people: peopleList_(today),
    // earlier titles, offered while typing a new event or task
    titles: { events: titles_(eventsAll_().map(e => e.title)), tasks: titles_(tasks.map(t => t.title)) }
  };
}

function saveTask(o) {
  if (!o || !String(o.title || '').trim()) throw new Error('Title is empty.');
  const res = withLock_(() => {
    const obj = {
      Title: String(o.title).trim(), Area: o.area || 'Personal', ProjectID: o.projectId || '', Due: o.due || '',
      Priority: o.priority || '', Note: o.note || '', Repeat: o.repeat || '', 'Repeat until': o.repeat ? (o.until || '') : ''
    };
    if (o.id) {
      const f = findById_('Tasks', o.id);
      if (!f) throw new Error('Task not found.');
      updateObj_('Tasks', f.row, obj, TASK_DATES);
      return o.id;
    }
    const id = newId_('t');
    const maxOrder = tasksAll_().reduce((m, t) => Math.max(m, t.order), 0);
    appendObj_('Tasks', Object.assign({ ID: id, Status: 'Open', Created: today_(), Order: maxOrder + 1 }, obj), TASK_DATES);
    return id;
  });
  return res;
}

// Tick or untick a task. For a repeating task, `on` is the occurrence date being ticked.
function toggleTask(id, done, on) {
  const today = today_();
  return withLock_(() => {
    const f = findById_('Tasks', id);
    if (!f) throw new Error('Task not found.');
    const t = tasksAll_().filter(x => x.id === id)[0];
    if (t.repeat && done) {
      const occ = on || t.due || today;
      appendObj_('Tasks', {
        ID: newId_('t'), Title: t.title, Area: t.area, ProjectID: t.projectId, Due: occ, Priority: t.priority, Status: 'Done',
        'Done date': today, Note: '', Repeat: '', Created: today, Order: t.order
      }, TASK_DATES);
      let next = nextDate_(t.repeat, occ);
      if (t.due && t.due > occ) next = t.due; // ticking an older occurrence keeps the current one
      if (t.until && next > t.until) { updateObj_('Tasks', f.row, { Status: 'Done', 'Done date': today }, TASK_DATES); return { repeat: true, next: '' }; }
      updateObj_('Tasks', f.row, { Due: next }, TASK_DATES);
      return { repeat: true, next };
    }
    updateObj_('Tasks', f.row, done ? { Status: 'Done', 'Done date': today } : { Status: 'Open', 'Done date': '' }, TASK_DATES);
    return { repeat: false };
  });
}

function moveTask(id, due) {
  return withLock_(() => {
    const f = findById_('Tasks', id);
    if (!f) throw new Error('Task not found.');
    updateObj_('Tasks', f.row, { Due: due || '' }, TASK_DATES);
    return true;
  });
}

// Delete returns the row so the client can undo within 5 s.
function deleteTask(id) {
  const out = withLock_(() => {
    const f = findById_('Tasks', id);
    if (!f) throw new Error('Task not found.');
    const sh = sheet_('Tasks');
    const head = headers_(sh);
    const vals = sh.getRange(f.row, 1, 1, head.length).getValues()[0];
    sh.deleteRow(f.row);
    return { head, vals: vals.map(v => v instanceof Date ? ymdOf_(v, tz_()) : v) };
  });
  return out;
}

function restoreTask(saved) {
  return withLock_(() => {
    const obj = {}; saved.head.forEach((h, i) => obj[h] = saved.vals[i]);
    appendObj_('Tasks', obj, TASK_DATES);
    return true;
  });
}

function saveProject(o) {
  if (!o || !String(o.name || '').trim()) throw new Error('Name is empty.');
  return withLock_(() => {
    const obj = { Name: String(o.name).trim(), Area: o.area || 'Personal', Color: o.color || '#007AFF', Status: o.status || 'Active', Note: o.note || '' };
    if (o.id) { const f = findById_('Projects', o.id); if (!f) throw new Error('Project not found.'); updateObj_('Projects', f.row, obj); return o.id; }
    const id = newId_('p');
    appendObj_('Projects', Object.assign({ ID: id }, obj));
    return id;
  });
}

function saveEvent(o) {
  if (!o || !String(o.title || '').trim()) throw new Error('Title is empty.');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(o.date || '')) throw new Error('Choose a date.');
  const id = withLock_(() => {
    const obj = {
      Title: String(o.title).trim(), Date: o.date, Start: o.start || '', End: o.end || '', 'Place or link': o.place || '',
      Note: o.note || '', Repeat: o.repeat || '', 'Repeat until': o.repeat ? (o.until || '') : ''
    };
    if (o.id) { const f = findById_('Events', o.id); if (!f) throw new Error('Event not found.'); updateObj_('Events', f.row, obj, ['Date', 'Repeat until']); return o.id; }
    const nid = newId_('e');
    appendObj_('Events', Object.assign({ ID: nid }, obj), ['Date', 'Repeat until']);
    return nid;
  });
  // keep Start/End as plain text HH:mm
  withLock_(() => {
    const f = findById_('Events', id); const sh = sheet_('Events'); const head = headers_(sh);
    ['Start', 'End'].forEach(c => { const j = head.indexOf(c); sh.getRange(f.row, j + 1).setNumberFormat('@').setValue(c === 'Start' ? (o.start || '') : (o.end || '')); });
  });
  return id;
}

// Delete an event. For a repeating one: mode 'one' hides only the day `on`,
// 'future' ends the series before `on`, 'all' (or no mode) removes the whole series.
function deleteEvent(id, mode, on) {
  const ev = eventsAll_().filter(e => e.id === id)[0];
  if (!ev) throw new Error('Event not found.');
  return withLock_(() => {
    const f = findById_('Events', id);
    const valid = /^\d{4}-\d{2}-\d{2}$/.test(on || '');
    if (ev.repeat && mode === 'one' && valid) {
      const skip = ev.skip.indexOf(on) < 0 ? ev.skip.concat([on]).sort() : ev.skip;
      const sh = sheet_('Events'), j = headers_(sh).indexOf('Skip');
      sh.getRange(f.row, j + 1).setNumberFormat('@').setValue(skip.join(','));
      return true;
    }
    if (ev.repeat && mode === 'future' && valid && on > ev.date) {
      updateObj_('Events', f.row, { 'Repeat until': addDays_(on, -1) }, ['Repeat until']);
      return true;
    }
    sheet_('Events').deleteRow(f.row);
    return true;
  });
}

function toggleAssignment(id, done) {
  return withLock_(() => {
    const f = findById_('Assignments', id);
    if (!f) throw new Error('Not found.');
    updateObj_('Assignments', f.row, { Status: done ? 'Done' : 'Open' });
    return true;
  });
}

function deleteProject(id) {
  return withLock_(() => { const f = findById_('Projects', id); if (!f) throw new Error('Project not found.'); sheet_('Projects').deleteRow(f.row); return true; });
}

// Calendar month for Plan: every day with events, study deadlines, tasks and habits (same order as Home).
function getCalendar(ym) { return cached_('getCalendar', [ym], () => getCalendar_(ym)); }
function getCalendar_(ym) {
  ensureSchema_();
  const today = today_();
  ym = /^\d{4}-\d{2}$/.test(ym || '') ? ym : today.slice(0, 7);
  const p = ym.split('-').map(Number);
  const first = ym + '-01', last = ymd_(p[0], p[1], daysInMonth_(p[0], p[1]));
  const tasks = tasksAll_(), projects = projectsAll_();
  const occ = eventOccurrences_(eventsAll_(), first, last);
  const assigns = assignmentsOpen_();
  const ctx = habitCtx_(first, last < today ? last : (first > today ? first : today));
  const days = {};
  for (let d = first; d <= last; d = addDays_(d, 1)) {
    const habits = ctx.habits.filter(h => h.active !== false && (habitPlanned_(h, d, ctx) || habitOptional_(h, d, ctx))).map(h => Object.assign({
      id: h.id, name: h.name, color: h.color, times: h.times, auto: h.auto, schedule: h.schedule,
      count: d <= today ? habitCount_(h, d, ctx) : 0
    }, habitFlex_(h, d, ctx) ? { optional: true } : {}));
    days[d] = {
      events: occ.filter(e => e.on === d).map(e => ({ id: e.id, title: e.title, date: e.date, start: e.start, end: e.end, place: e.place, repeat: e.repeat, until: e.until, note: e.note, skip: e.skip })),
      study: assigns.filter(a => a.due === d).map(a => ({ id: a.id, title: a.title, sub: (a.course || 'Study') + (a.time ? ' · ' + a.time : ''), done: a.status.toLowerCase() === 'done' })),
      tasks: tasksForDay_(tasks, projects, d, today),
      habits: d <= today ? habits : habits.map(h => Object.assign(h, { future: true }))
    };
  }
  return { ym, today, days };
}

// Search in Plan. f = { q, kind: all|events|tasks|habits|study, period: all|week|month|lastmonth|year|custom, from, to }
function searchPlan(f) {
  f = f || {};
  const today = today_();
  const q = String(f.q || '').trim().toLowerCase();
  const kind = f.kind || 'all';
  let from = '', to = '';
  const p = parts_(today);
  if (f.period === 'week') { const wd = (wdOf_(today) + 6) % 7; from = addDays_(today, -wd); to = addDays_(from, 6); }
  else if (f.period === 'month') { from = today.slice(0, 7) + '-01'; to = ymd_(p[0], p[1], daysInMonth_(p[0], p[1])); }
  else if (f.period === 'lastmonth') { let y = p[0], m = p[1] - 1; if (m < 1) { m = 12; y--; } from = ymd_(y, m, 1); to = ymd_(y, m, daysInMonth_(y, m)); }
  else if (f.period === 'year') { from = p[0] + '-01-01'; to = p[0] + '-12-31'; }
  else if (f.period === 'custom') { from = f.from || ''; to = f.to || ''; }
  const inRange = d => !!d && (!from || d >= from) && (!to || d <= to);
  const has = (...xs) => !q || xs.join(' ').toLowerCase().indexOf(q) >= 0;
  const out = [];

  if (kind === 'all' || kind === 'events') {
    const a = from || '2000-01-01', b = to || addDays_(today, 730);
    eventsAll_().forEach(e => {
      if (!has(e.title, e.place, e.note)) return;
      const occ = (from || to ? occurrences_(e.repeat, e.date, a, b, 2000, e.until) : [e.date]).filter(d => e.skip.indexOf(d) < 0);
      if (!occ.length) return;
      out.push({ kind: 'event', id: e.id, title: e.title, date: occ[0], count: occ.length,
        sub: [e.start ? e.start + (e.end ? ' - ' + e.end : '') : '', e.place, e.repeat ? 'repeats' : ''].filter(Boolean).join(' · '), raw: e });
    });
  }
  if (kind === 'all' || kind === 'tasks') {
    const pmap = {}; projectsAll_().forEach(x => pmap[x.id] = x);
    tasksAll_().forEach(t => {
      const pr = pmap[t.projectId];
      if (!has(t.title, t.note, t.area, pr ? pr.name : '')) return;
      const d = isDone_(t) ? (t.doneDate || t.due) : t.due;
      if ((from || to) && !inRange(t.due) && !inRange(t.doneDate)) return;
      out.push({ kind: 'task', id: t.id, title: t.title, date: d, done: isDone_(t),
        sub: [pr ? pr.name : t.area, isDone_(t) ? 'done' + (t.doneDate ? ' ' + t.doneDate : '') : '', t.repeat ? 'repeats' : ''].filter(Boolean).join(' · '),
        raw: { id: t.id, title: t.title, area: t.area, projectId: t.projectId, due: t.due, priority: t.priority, note: t.note, repeat: t.repeat, until: t.until } });
    });
  }
  if (kind === 'all' || kind === 'study') {
    assignmentsOpen_().forEach(a => {
      if (!has(a.title, a.type, a.course)) return;
      if ((from || to) && !inRange(a.due)) return;
      out.push({ kind: 'study', id: a.id, title: a.title, date: a.due, done: a.status.toLowerCase() === 'done', sub: [a.course, a.time, a.grade != null ? a.grade + '%' : ''].filter(Boolean).join(' · '),
        raw: { id: a.id, title: a.title, status: a.status, grade: a.grade, course: a.course, due: a.due, time: a.time } });
    });
  }
  if (kind === 'all' || kind === 'tasks' || kind === 'habits') {
    const hs = habitsAll_().filter(h => has(h.name));
    if (hs.length) {
      const a = from || addDays_(today, -365), b = to && to < today ? to : today;
      const ctx = a <= b ? habitCtx_(a, b) : null;
      hs.forEach(h => {
        if ((from || to) && ((h.starts && to && h.starts > to) || (h.ends && from && h.ends < from))) return;
        let planned = 0, done = 0;
        if (ctx) for (let d = a; d <= b; d = addDays_(d, 1)) { if (habitPlanned_(h, d, ctx)) { planned++; if (habitDone_(h, d, ctx)) done++; } }
        out.push({ kind: 'habit', id: h.id, title: h.name, date: '', color: h.color,
          sub: 'done ' + done + ' of ' + planned + ' days' + (from || to ? '' : ' in the last year'),
          raw: { id: h.id, name: h.name, color: h.color, schedule: h.schedule, times: h.times, auto: h.auto, starts: h.starts, ends: h.ends } });
      });
    }
  }
  const order = { event: 0, study: 1, task: 2, habit: 3 };
  out.sort((x, y) => (order[x.kind] - order[y.kind]) || ((y.date || '') < (x.date || '') ? -1 : 1));
  return { from, to, count: out.length, items: out.slice(0, 300) };
}
