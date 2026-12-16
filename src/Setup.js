// hwl - one-time schema setup for the web app (runs automatically once per schema version)

const SCHEMA_VERSION = '13';

function ensureSchema_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('SCHEMA_V') === SCHEMA_VERSION) return;
  withLock_(() => {
    if (props.getProperty('SCHEMA_V') === SCHEMA_VERSION) return;
    // 2.3 columns to add (appended at the right)
    ensureColumns_('Tasks', ['ID', 'Title', 'Area', 'ProjectID', 'Due', 'Priority', 'Status', 'Done date', 'Remind', 'Note', 'Repeat', 'Created', 'Order', 'Repeat until']);
    ensureColumns_('Events', ['ID', 'Title', 'Date', 'Start', 'End', 'Place or link', 'Remind', 'Note', 'Repeat', 'Repeat until', 'Skip']);
    ensureColumns_('Books', ['Title', 'Status', 'Author', 'Rating', 'Finished', 'Kind', 'FileId', 'Format', 'Progress', 'Added']);
    ensureColumns_('Movies', ['Title', 'Year watched', 'Rating', 'Kind', 'Added']);
    ensureColumns_('Watchlist', ['Title', 'Watched', 'Added']);
    ensureColumns_('Habits', ['ID', 'Name', 'Schedule', 'Times per day', 'Color', 'Auto source', 'Active', 'Order', 'Starts', 'Ends']);
    ensureColumns_('HabitLog', ['Date', 'HabitID', 'Count']);
    ensureColumns_('Projects', ['ID', 'Name', 'Area', 'Color', 'Status', 'Note']);
    ensureColumns_('Courses', ['ID', 'Name', 'Term', 'Start date', 'Weeks', 'Week starts on', 'Final grade', 'Status']);
    ensureColumns_('Assignments', ['ID', 'CourseID', 'Unit', 'Type', 'Title', 'Due', 'Status', 'Grade %']);
    ensureColumns_('Exams', ['ID', 'CourseID', 'Title', 'Date', 'Time', 'Grade %']);
    ensureColumns_('Countries', ['Country', 'ISO code', 'First visit', 'Note']);
    ensureColumns_('Finance', ['Date', 'Time', 'Type', 'Account', 'To account', 'Category', 'Subcategory', 'Amount', 'Note', 'To amount']);
    ensureColumns_('Accounts', ['Name', 'Currency', 'Starting balance', 'Active', 'Order']);
    ensureColumns_('Categories', ['Type', 'Category', 'Subcategory', 'Color']);
    ensureColumns_('Subscriptions', ['Name', 'Amount', 'Period', 'Next date', 'Payment', 'Account or card', 'Recipient', 'Phone', 'Active', 'Note', 'Started', 'Ends', 'Kind']);
    // Started = the first payment date; bills exist from that month on
    (function () {
      const sh = sheet_('Subscriptions'), head = headers_(sh), last = sh.getLastRow();
      if (last < 2) return;
      const jn = head.indexOf('Next date'), js = head.indexOf('Started');
      const vals = sh.getRange(2, 1, last - 1, head.length).getValues();
      vals.forEach((r, i) => { if (r[js] === '' && r[jn] !== '') sh.getRange(i + 2, js + 1).setValue(r[jn]).setNumberFormat('yyyy-mm-dd'); });
    })();
    ensureColumns_('Bills', ['Month', 'Name', 'Amount', 'Due', 'Recipient', 'Phone', 'Paid', 'Paid date', 'Note']);
    ensureColumns_('Manifestations', ['Written', 'Text']);
    ensureColumns_('Birthdays', ['Name', 'Day', 'Month']);
    ensureColumns_('Recipes', ['Name', 'Link', 'Extra link', 'Ingredients', 'Order']);
    ensureColumns_('Workouts', ['Name', 'Link', 'Order']);
    ensureTab_('Bookmarks', ['Name', 'Link', 'Order']);
    ensureTab_('ReadingLog', ['Date', 'BookRowId', 'Minutes']);
    migrateExcerpts_(); // 7.9.1 Excerpts tab (plain text) + the first excerpts from ExcerptsSeed.js
    ensureSettingsKeys_();
    mergeDuplicateAccounts_();

    // 7.5 initial habits
    if (!objects_('Habits').length) {
      const sh = sheet_('Habits');
      const head = headers_(sh);
      const rows = [
        { ID: newId_('h'), Name: 'Diary', Schedule: 'daily', 'Times per day': 1, Color: '#007AFF', 'Auto source': 'diary', Active: true, Order: 1 },
        { ID: newId_('h'), Name: 'Reading', Schedule: 'daily', 'Times per day': 1, Color: '#AF52DE', 'Auto source': 'reading', Active: true, Order: 2 },
        { ID: newId_('h'), Name: 'Prayer', Schedule: 'daily', 'Times per day': 1, Color: '#34C759', 'Auto source': 'prayer', Active: true, Order: 3 },
        { ID: newId_('h'), Name: 'Gym', Schedule: 'every:2:d', 'Times per day': 1, Color: '#FF9500', 'Auto source': '', Active: true, Order: 4 }
      ].map(o => head.map(h => o[h] === undefined ? '' : o[h]));
      sh.getRange(2, 1, rows.length, head.length).setValues(rows);
    }

    ensureDailyTrigger_();
    props.setProperty('SCHEMA_V', SCHEMA_VERSION);
  });
}

// Add Settings keys that are missing (values or formulas). Existing values are never changed.
function ensureSettingsKeys_() {
  settings_();
  const sh = sheet_('Settings');
  const have = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => String(r[0]).trim()) : [];
  Object.keys(SETTINGS_DEFAULTS).forEach(k => {
    if (have.indexOf(k) >= 0) return;
    const r = sh.getLastRow() + 1;
    sh.getRange(r, 1).setValue(k);
    const v = SETTINGS_DEFAULTS[k];
    if (typeof v === 'string' && v.charAt(0) === '=') sh.getRange(r, 2).setFormula(v); else sh.getRange(r, 2).setValue(v);
  });
}

// An archived account that is the same as an active one with the currency in its name
// (for example "Bank" or "Bank USD" next to "Bank (USD)") is merged into the active one.
function mergeDuplicateAccounts_() {
  const base = n => n.toLowerCase().replace(/\s*\(?\b(usd|eur|kzt)\b\)?\s*$/, '').trim();
  let acc = accountsAll_();
  acc.filter(a => !a.active).forEach(a => {
    const into = acc.filter(b => b.active && b.name !== a.name && b.currency === a.currency && base(b.name) === base(a.name))[0];
    if (!into) return;
    mergeAccount_(a, into);
    acc = accountsAll_();
  });
}

function ensureDailyTrigger_() {
  const has = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'dailyJob');
  if (!has) ScriptApp.newTrigger('dailyJob').timeBased().everyDays(1).atHour(6).create();
}

// Runs every morning: automatic subscriptions, monthly bills, optional Moodle calendar.
function dailyJob() {
  try { runAutoSubscriptions_(); } catch (e) { console.error('subs', e); }
  try { ensureMonthBills_(); } catch (e) { console.error('bills', e); }
  try { syncMoodle_(); } catch (e) { console.error('moodle', e); }
}
