// hwl - Study (section 7.3): terms, generated weekly assignments, exams, grades.

const DEFAULT_TEMPLATE = [
  { type: 'Discussion post', wd: 'SUN', time: '23:55' },
  { type: 'Replies', wd: 'WED', time: '23:55' },
  { type: 'Written assignment', wd: 'WED', time: '23:55' },
  { type: 'Learning journal', wd: 'WED', time: '23:55' },
  { type: 'Self-quiz', wd: 'WED', time: '23:55' }
];

function coursesAll_() {
  const tz = tz_();
  return objects_('Courses').map(r => ({
    id: str_(r.ID), name: str_(r.Name), term: str_(r.Term), start: ymdOf_(r['Start date'], tz), weeks: num_(r.Weeks) || 9,
    weekStart: str_(r['Week starts on']) || 'THU', finalGrade: r['Final grade'] === '' ? null : num_(r['Final grade']),
    status: str_(r.Status) || 'Active', row: r._row
  })).filter(c => c.id && c.name);
}

function examsAll_() {
  const tz = tz_();
  return objects_('Exams').map(r => ({
    id: str_(r.ID), courseId: str_(r.CourseID), title: str_(r.Title), date: ymdOf_(r.Date, tz), time: hmOf_(r.Time, tz),
    grade: r['Grade %'] === '' ? null : num_(r['Grade %']), row: r._row
  })).filter(e => e.id);
}

function getStudy() { return cached_('getStudy', [], () => getStudy_()); }
function getStudy_() {
  ensureSchema_();
  const today = today_();
  const courses = coursesAll_(), all = assignmentsOpen_(), exams = examsAll_();
  const avg = list => { const g = list.filter(x => x.grade !== null); return g.length ? Math.round(g.reduce((s, x) => s + x.grade, 0) / g.length) : null; };
  const out = courses.map(c => {
    const mine = all.filter(a => a.courseId === c.id);
    const types = {};
    mine.forEach(a => { types[a.type] = types[a.type] || []; types[a.type].push(a); });
    const week = c.start ? Math.min(c.weeks, Math.max(0, Math.floor(dayDiff_(c.start, today) / 7) + 1)) : 0;
    return Object.assign({}, c, {
      avg: avg(mine.concat(exams.filter(e => e.courseId === c.id))), week,
      byType: Object.keys(types).map(t => ({ type: t, avg: avg(types[t]) })),
      exams: exams.filter(e => e.courseId === c.id).sort((a, b) => a.date < b.date ? -1 : 1)
    });
  });
  const active = out.filter(c => c.status !== 'Done' && c.start && addDays_(c.start, c.weeks * 7) >= today);
  const thisWeek = all.filter(a => a.due >= addDays_(today, -1) && a.due <= addDays_(today, 7)).sort((a, b) => (a.due + a.time) < (b.due + b.time) ? -1 : 1);
  const upcomingExams = exams.filter(e => e.date >= today).sort((a, b) => a.date < b.date ? -1 : 1);
  const grades = all.concat(exams).filter(x => x.grade !== null);
  return {
    today, courses: out, active, thisWeek, exams: upcomingExams, allExams: exams,
    average: grades.length ? Math.round(grades.reduce((s, x) => s + x.grade, 0) / grades.length) : null,
    template: DEFAULT_TEMPLATE
  };
}

// Add a course and generate its Assignments (units 1..weeks-1) and an Exams row for the last week.
function addCourse(o) {
  if (!o || !String(o.name || '').trim()) throw new Error('Name is empty.');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(o.start || '')) throw new Error('Choose the start date.');
  const weeks = Math.max(2, Number(o.weeks) || 9);
  const weekStart = String(o.weekStart || 'THU').toUpperCase();
  const tpl = (o.template && o.template.length ? o.template : DEFAULT_TEMPLATE).filter(t => t.type && WD.indexOf(t.wd) >= 0);
  const startWd = WD.indexOf(weekStart);
  return withLock_(() => {
    const id = newId_('c');
    appendObj_('Courses', { ID: id, Name: String(o.name).trim(), Term: o.term || '', 'Start date': o.start, Weeks: weeks, 'Week starts on': weekStart, 'Final grade': '', Status: 'Active' }, ['Start date']);
    const sh = sheet_('Assignments');
    const head = headers_(sh);
    const tzs = ss_().getSpreadsheetTimeZone();
    const rows = [];
    for (let unit = 1; unit < weeks; unit++) {
      const unitStart = addDays_(o.start, 7 * (unit - 1));
      tpl.forEach(t => {
        let off = (WD.indexOf(t.wd) - startWd + 7) % 7;
        if (off === 0) off = 7;
        const due = Utilities.parseDate(addDays_(unitStart, off) + ' ' + (t.time || '23:55'), tzs, 'yyyy-MM-dd HH:mm');
        const obj = { ID: newId_('a'), CourseID: id, Unit: unit, Type: t.type, Title: t.type + ', Unit ' + unit, Due: due, Status: 'Open', 'Grade %': '' };
        rows.push(head.map(h => obj[h] === undefined ? '' : obj[h]));
      });
    }
    if (rows.length) {
      const r0 = sh.getLastRow() + 1;
      sh.getRange(r0, 1, rows.length, head.length).setValues(rows);
      sh.getRange(r0, head.indexOf('Due') + 1, rows.length, 1).setNumberFormat('yyyy-mm-dd hh:mm');
    }
    const examDate = o.examDate || addDays_(o.start, 7 * weeks - 1);
    appendObj_('Exams', { ID: newId_('x'), CourseID: id, Title: String(o.name).trim() + ' final exam', Date: examDate, Time: o.examTime || '', 'Grade %': '' }, ['Date']);
    return id;
  });
}

function saveExam(o) {
  return withLock_(() => {
    const obj = { Title: o.title || 'Exam', Date: o.date || '', Time: o.time || '', CourseID: o.courseId || '' };
    if (o.grade !== undefined) obj['Grade %'] = o.grade === '' || o.grade === null ? '' : Number(o.grade);
    if (o.id) { const f = findById_('Exams', o.id); if (!f) throw new Error('Exam not found.'); updateObj_('Exams', f.row, obj, ['Date']); return o.id; }
    const id = newId_('x'); appendObj_('Exams', Object.assign({ ID: id }, obj), ['Date']); return id;
  });
}

function setGrade(kind, id, grade) {
  const tab = kind === 'exam' ? 'Exams' : 'Assignments';
  return withLock_(() => {
    const f = findById_(tab, id);
    if (!f) throw new Error('Not found.');
    updateObj_(tab, f.row, { 'Grade %': grade === '' || grade === null ? '' : Number(grade) });
    return true;
  });
}

function saveCourse(o) {
  return withLock_(() => {
    const f = findById_('Courses', o.id);
    if (!f) throw new Error('Course not found.');
    const obj = {};
    if (o.name) obj.Name = o.name;
    if (o.term !== undefined) obj.Term = o.term;
    if (o.status) obj.Status = o.status;
    if (o.finalGrade !== undefined) obj['Final grade'] = o.finalGrade === '' ? '' : Number(o.finalGrade);
    updateObj_('Courses', f.row, obj);
    return true;
  });
}

// Optional: university calendar export (iCal). Creates/updates Assignments by event UID, never deletes.
function syncMoodle_() {
  const url = String(settings_().moodleIcalUrl || '').trim();
  if (!/^https:\/\//.test(url)) return 0;
  const text = UrlFetchApp.fetch(url, { muteHttpExceptions: true }).getContentText();
  const events = text.replace(/\r\n[ \t]/g, '').split('BEGIN:VEVENT').slice(1).map(b => {
    const get = k => { const m = b.match(new RegExp('^' + k + '[^:]*:(.*)$', 'm')); return m ? m[1].trim() : ''; };
    return { uid: get('UID'), summary: get('SUMMARY').replace(/\\,/g, ',').replace(/\\n/g, ' '), start: get('DTSTART'), cat: get('CATEGORIES') };
  }).filter(e => e.uid && e.start);
  const courses = coursesAll_();
  let n = 0;
  withLock_(() => {
    events.forEach(e => {
      const id = 'a_' + Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, e.uid).map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('').slice(0, 8);
      const m = e.start.match(/^(\d{4})(\d{2})(\d{2})(T(\d{2})(\d{2}))?/);
      if (!m) return;
      const utc = /Z$/.test(e.start);
      const ds = m[1] + '-' + m[2] + '-' + m[3] + ' ' + (m[5] || '23') + ':' + (m[6] || '55');
      const due = Utilities.parseDate(ds, utc ? 'UTC' : ss_().getSpreadsheetTimeZone(), 'yyyy-MM-dd HH:mm');
      const course = courses.filter(c => (e.cat + ' ' + e.summary).toLowerCase().indexOf(c.name.toLowerCase()) >= 0)[0];
      const f = findById_('Assignments', id);
      if (f) { updateObj_('Assignments', f.row, { Title: e.summary, Due: due }); }
      else { appendObj_('Assignments', { ID: id, CourseID: course ? course.id : '', Unit: '', Type: 'Moodle', Title: e.summary, Due: due, Status: 'Open', 'Grade %': '' }); }
      n++;
    });
  });
  return n;
}

function deleteExam(id) {
  return withLock_(() => { const f = findById_('Exams', id); if (!f) throw new Error('Exam not found.'); sheet_('Exams').deleteRow(f.row); return true; });
}
