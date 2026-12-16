// Diary & Dreams - entry window + hidden data
const CODE = '0000'; // default only: set your own in Script Properties, key UNLOCK_CODE
const HOME = 'Home';
const SHEETS = { diary: 'Diary', dream: 'Dreams' };
const LOCKED = { diary: 'Diary', dream: 'Dreams', letters: 'Letters', notes: 'Notes', gratitude: 'Gratitude' };

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Diary')
    .addItem('New entry', 'showEntryDialog')
    .addItem('Open data', 'showUnlockDialog')
    .addItem('Hide data', 'hideData')
    .addSeparator()
    .addItem('Setup (run once)', 'setup')
    .addToUi();
}

// Installable trigger: hides data and opens the entry window on every open
function onOpenInstalled() {
  hideData();
  showEntryDialog();
}

function setup() {
  const ss = SpreadsheetApp.getActive();
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'onOpenInstalled') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('onOpenInstalled').forSpreadsheet(ss).onOpen().create();
  ensureSheets_();
  hideData();
  SpreadsheetApp.getUi().alert('Setup done. The entry window will open every time you open this file.');
}

function ensureSheets_() {
  const ss = SpreadsheetApp.getActive();
  let home = ss.getSheetByName(HOME);
  if (!home) home = ss.insertSheet(HOME, 0);
  home.clear();
  home.getRange('A1').setValue('Diary').setFontSize(18).setFontWeight('bold');
  home.getRange('A3').setValue('Menu "Diary" > New entry - add a dream or a diary entry.');
  home.getRange('A4').setValue('Menu "Diary" > Open data - view entries (code required).');
  home.getRange('A5').setValue('Menu "Diary" > Hide data - hide entries again.');
  home.setColumnWidth(1, 520);

  Object.values(SHEETS).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.getRange('A1:B1').setValues([['Date', 'Text']]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
    sh.setColumnWidth(1, 110);
    sh.setColumnWidth(2, 700);
    sh.getRange('A:A').setNumberFormat('yyyy-mm-dd');
    sh.getRange('B:B').setWrap(true).setVerticalAlignment('top');
    sh.getRange('A:A').setVerticalAlignment('top');
  });
}

function hideData() {
  const ss = SpreadsheetApp.getActive();
  const home = ss.getSheetByName(HOME);
  if (home) {
    home.showSheet();
    ss.setActiveSheet(home);
  }
  Object.values(LOCKED).forEach(name => {
    const sh = ss.getSheetByName(name);
    if (sh && !sh.isSheetHidden()) sh.hideSheet();
  });
}

function showEntryDialog() {
  const html = HtmlService.createHtmlOutput(ENTRY_HTML).setWidth(600).setHeight(600);
  SpreadsheetApp.getUi().showModalDialog(html, 'New entry');
}

function saveEntry(type, dateStr, text, dateStr2) {
  bumpData_();
  const ok = ['diary', 'dream', 'letters', 'notes', 'gratitude'];
  if (ok.indexOf(type) < 0) throw new Error('Choose a type.');
  if (!text || !text.trim()) throw new Error('Text is empty.');
  const toDate = (s) => { const p = s.split('-').map(Number); return new Date(p[0], p[1] - 1, p[2]); };
  const isDate = (s) => /^[0-9]{4}-[0-9]{2}-[0-9]{2}$/.test(s || '');
  const lock = LockService.getDocumentLock(); lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActive();
    if (type === 'gratitude') {
      const sh = ss.getSheetByName('Gratitude');
      const last = sh.getLastRow();
      const prev = last > 1 ? Number(sh.getRange(last, 1).getValue()) || (last - 1) : 0;
      sh.appendRow([prev + 1, text]);
      return 'Saved to Gratitude, number ' + (prev + 1);
    }
    if (!isDate(dateStr)) throw new Error('Choose a date.');
    if (type === 'letters') {
      if (!isDate(dateStr2)) throw new Error('Choose the delivery date.');
      if (dateStr2 <= dateStr) throw new Error('Delivery date must be after the writing date.');
      const sh = ss.getSheetByName('Letters');
      sh.appendRow([toDate(dateStr), toDate(dateStr2), encodeLetter_(text)]); // sealed text is stored encoded (see Inner.js)
      sh.getRange(sh.getLastRow(), 1, 1, 2).setNumberFormat('yyyy-mm-dd');
      return 'Letter sealed until ' + dateStr2;
    }
    if (type === 'notes') {
      const sh = ss.getSheetByName('Notes');
      sh.appendRow([toDate(dateStr), text, '']);
      sh.getRange(sh.getLastRow(), 1).setNumberFormat('yyyy-mm-dd');
      return 'Saved to Notes';
    }
    ensureSheetsExist_();
    const sh = ss.getSheetByName(SHEETS[type]);
    sh.appendRow([toDate(dateStr), text]);
    const last = sh.getLastRow();
    if (last > 2) sh.getRange(2, 1, last - 1, 2).sort({ column: 1, ascending: true });
    return 'Saved to ' + SHEETS[type];
  } finally { lock.releaseLock(); }
}

function ensureSheetsExist_() {
  const ss = SpreadsheetApp.getActive();
  if (!ss.getSheetByName(HOME) || Object.values(SHEETS).some(n => !ss.getSheetByName(n))) {
    ensureSheets_();
    hideData();
  }
}

function showUnlockDialog() {
  const html = HtmlService.createHtmlOutput(UNLOCK_HTML).setWidth(340).setHeight(300);
  SpreadsheetApp.getUi().showModalDialog(html, 'Open data');
}

function unlock(code, type) {
  if (String(code) !== unlockCode_()) return false;
  const ss = SpreadsheetApp.getActive();
  Object.entries(LOCKED).forEach(([k, name]) => {
    const sh = ss.getSheetByName(name);
    if (!sh) return;
    if (k === type) sh.showSheet(); else if (!sh.isSheetHidden()) sh.hideSheet();
  });
  const target = ss.getSheetByName(LOCKED[type]);
  ss.setActiveSheet(target);
  if (target.getLastRow() > 1) target.getRange(target.getLastRow(), 1).activate();
  return true;
}

const ENTRY_HTML = `
<style>
  body{font-family:Arial,sans-serif;margin:0;padding:4px 6px;color:#202124}
  .row{display:flex;gap:10px;margin-bottom:12px;align-items:center;flex-wrap:wrap}
  .seg{display:flex;border:1px solid #dadce0;border-radius:8px;overflow:hidden;flex-wrap:wrap}
  .seg button{border:0;background:#fff;padding:8px 14px;font-size:14px;cursor:pointer}
  .seg button.on{background:#1a73e8;color:#fff}
  label{font-size:12px;color:#5f6368;display:flex;flex-direction:column;gap:4px}
  input[type=date]{padding:7px;font-size:14px;border:1px solid #dadce0;border-radius:8px}
  .chips{display:flex;gap:6px;flex-wrap:wrap;margin-bottom:12px}
  .chips button{border:1px solid #dadce0;background:#fff;border-radius:16px;padding:5px 10px;font-size:12px;cursor:pointer}
  textarea{width:100%;box-sizing:border-box;height:300px;padding:10px;font-size:14px;line-height:1.45;border:1px solid #dadce0;border-radius:8px;resize:vertical;font-family:inherit}
  .save{background:#1a73e8;color:#fff;border:0;border-radius:8px;padding:10px 24px;font-size:14px;cursor:pointer}
  .save:disabled{opacity:.5}
  #msg{font-size:13px;margin-left:10px}
  .hide{display:none!important}
</style>
<div class="row">
  <div class="seg" id="seg">
    <button data-t="diary" class="on">Diary</button>
    <button data-t="dream">Dream</button>
    <button data-t="letters">Letter</button>
    <button data-t="notes">Note</button>
    <button data-t="gratitude">Gratitude</button>
  </div>
</div>
<div class="row">
  <label id="l1"><span id="l1t">Date</span><input type="date" id="date"></label>
  <label id="l2" class="hide">Delivery date<input type="date" id="date2"></label>
</div>
<div class="chips hide" id="chips">
  <button data-q="1y">In 1 year</button><button data-q="2y">2 years</button><button data-q="5y">5 years</button><button data-q="10y">10 years</button><button data-q="ny">31 Dec next year</button>
</div>
<textarea id="text" placeholder="Write here..." autofocus></textarea>
<div class="row" style="margin-top:12px">
  <button class="save" id="save" onclick="save()">Save</button>
  <span id="msg"></span>
</div>
<script>
  var type='diary';
  function iso(d){return d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0');}
  var today=new Date();
  document.getElementById('date').value=iso(today);
  var holders={diary:'Write here...',dream:'Write here...',letters:'Dear future me...',notes:'A short note for future you...',gratitude:'За то, что...'};
  function setType(t){
    type=t;
    document.querySelectorAll('#seg button').forEach(function(b){b.className=b.getAttribute('data-t')==t?'on':'';});
    document.getElementById('l1').classList.toggle('hide',t=='gratitude');
    document.getElementById('l1t').textContent=(t=='letters'||t=='notes')?'Written':'Date';
    document.getElementById('l2').classList.toggle('hide',t!='letters');
    document.getElementById('chips').classList.toggle('hide',t!='letters');
    document.getElementById('text').placeholder=holders[t];
  }
  document.querySelectorAll('#seg button').forEach(function(b){b.onclick=function(){setType(b.getAttribute('data-t'));};});
  document.querySelectorAll('#chips button').forEach(function(b){b.onclick=function(){
    var q=b.getAttribute('data-q'),d=new Date(),y=d.getFullYear(),r;
    if(q=='ny') r=new Date(y+1,11,31); else r=new Date(y+parseInt(q),d.getMonth(),d.getDate());
    document.getElementById('date2').value=iso(r);
  };});
  function save(){
    var b=document.getElementById('save'),m=document.getElementById('msg');
    b.disabled=true;m.style.color='#5f6368';m.textContent='Saving...';
    google.script.run
      .withSuccessHandler(function(r){m.style.color='#188038';m.textContent=r;document.getElementById('text').value='';b.disabled=false;})
      .withFailureHandler(function(e){m.style.color='#d93025';m.textContent=e.message;b.disabled=false;})
      .saveEntry(type,document.getElementById('date').value,document.getElementById('text').value,document.getElementById('date2').value);
  }
</script>`;

const UNLOCK_HTML = `
<style>
  body{font-family:Arial,sans-serif;margin:0;padding:4px 6px}
  input{width:100%;box-sizing:border-box;padding:9px;font-size:16px;border:1px solid #dadce0;border-radius:8px;margin-bottom:14px}
  button{background:#1a73e8;color:#fff;border:0;border-radius:8px;padding:10px 0;font-size:14px;cursor:pointer;width:100%}
  #msg{color:#d93025;font-size:13px;margin-top:10px}
</style>
<input type="password" id="code" placeholder="Code" autofocus>
<div style="display:grid;grid-template-columns:1fr 1fr;gap:8px">
  <button onclick="go('diary')">Diary</button>
  <button onclick="go('dream')">Dreams</button>
  <button onclick="go('letters')">Letters</button>
  <button onclick="go('notes')">Notes</button>
  <button onclick="go('gratitude')">Gratitude</button>
</div>
<div id="msg"></div>
<script>
  function go(t){
    google.script.run.withSuccessHandler(function(ok){
      if(ok) google.script.host.close(); else document.getElementById('msg').textContent='Wrong code';
    }).unlock(document.getElementById('code').value,t);
  }
</script>`;
