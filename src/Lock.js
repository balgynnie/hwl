// hwl - private data lock: the code is checked on the server, a short-lived token opens private reads.

const MAX_TRIES = 5; // wrong codes in a row before a pause

function unlockCode_() {
  const props = PropertiesService.getScriptProperties();
  let code = props.getProperty('UNLOCK_CODE');
  if (!code) { code = String(CODE); props.setProperty('UNLOCK_CODE', code); } // CODE comes from Код.js (server only)
  return code;
}

function lockMinutes_() {
  return Math.max(1, Number(settings_().lockMinutes) || SETTINGS_DEFAULTS.lockMinutes);
}

// Returns { token, minutes } or throws 'Wrong code'.
function unlockApp(code) {
  const cache = CacheService.getUserCache();
  const tries = Number(cache.get('lock_tries') || 0);
  if (tries >= MAX_TRIES) throw new Error('Too many tries. Wait 5 minutes.');
  if (String(code || '').trim() !== unlockCode_()) {
    cache.put('lock_tries', String(tries + 1), 300);
    throw new Error('Wrong code');
  }
  cache.remove('lock_tries');
  const minutes = lockMinutes_();
  const token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  cache.put('tok_' + token, '1', minutes * 60);
  return { token, minutes };
}

function lockApp(token) {
  if (token) CacheService.getUserCache().remove('tok_' + token);
  return true;
}

function requireToken_(token) {
  if (!token || !CacheService.getUserCache().get('tok_' + token)) throw new Error('Locked');
}

// 7.8: texts for one past year on today's month and day (Diary entries + Dreams separately).
function getOnThisDay(token, year) {
  requireToken_(token);
  const tz = String(settings_().timezone || SETTINGS_DEFAULTS.timezone);
  const today = now_(tz).today;
  const y = String(year || '');
  if (!/^\d{4}$/.test(y) || y >= today.slice(0, 4)) throw new Error('Choose a year.');
  const date = y + today.slice(4);
  const pick = name => rows_(name, 2).filter(r => ymdOf_(r[0], tz) === date).map(r => String(r[1]));
  return { date, diary: pick('Diary'), dreams: pick('Dreams') };
}
