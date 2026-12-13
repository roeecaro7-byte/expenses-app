/**
 * הוצאות - שרת קטן לאפליקציה.
 * מותקן בתוך הגוגל שיט (הרחבות > Apps Script) ומפורסם כ-Web app.
 * כל בקשה חייבת לכלול את המפתח שמופיע בגיליון "הגדרות" (תא D9).
 * אם הפרויקט לא מחובר ישירות לגיליון: Project Settings > Script Properties > SHEET_ID = מזהה הגיליון.
 */

var MONTHS = ['ינואר','פברואר','מרץ','אפריל','מאי','יוני','יולי','אוגוסט','ספטמבר','אוקטובר','נובמבר','דצמבר'];
var DAYS = ['א׳', 'ב׳', 'ג׳', 'ד׳', 'ה׳', 'ו׳', 'ש׳'];   // גרש עברי, כמו בשורות הקיימות
var FIRST_ROW = 5;          // שורת הנתונים הראשונה בכל חודש
var SETTINGS = 'הגדרות';
var KEY_CELL = 'D9';
var YEAR_CELL = 'D5';

function doPost(e) {
  var out;
  try {
    var req = JSON.parse(e.postData.contents || '{}');
    checkKey_(req.key);
    var lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      out = route_(req);
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return ContentService.createTextOutput(JSON.stringify({ ok: true, app: 'expenses' })).setMimeType(ContentService.MimeType.JSON);
}

function route_(req) {
  switch (req.action) {
    case 'ping':      return { ok: true };
    case 'data':      return Object.assign({ ok: true }, getData_());
    case 'add':       return addMany_(req.items || [req.item]);
    case 'edit':      return editRow_(req.item);
    case 'delete':    return deleteRow_(req.ref);
    case 'setFavs':   return setProp_('favs', req.favs || []);
    case 'setWallet': return setWallet_(req.amount);
    default: throw new Error('פעולה לא מוכרת');
  }
}

/* ---------- אבטחה ---------- */
function checkKey_(key) {
  var real = String(ss_().getSheetByName(SETTINGS).getRange(KEY_CELL).getValue() || '').trim();
  if (!real || real.length < 16) throw new Error('לא הוגדר מפתח בגיליון ההגדרות');
  key = String(key || '');
  if (key.length !== real.length) throw new Error('מפתח שגוי');
  var diff = 0;
  for (var i = 0; i < real.length; i++) diff |= real.charCodeAt(i) ^ key.charCodeAt(i);
  if (diff !== 0) throw new Error('מפתח שגוי');
}

/* ---------- עזר ---------- */
function ss_() { if (!ss_.c) { var id = PropertiesService.getScriptProperties().getProperty('SHEET_ID'); ss_.c = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet(); } return ss_.c; }   // מזהה הגיליון נשמר ב-Script Properties בשם SHEET_ID
function yy_() { return String(ss_().getSheetByName(SETTINGS).getRange(YEAR_CELL).getValue()).trim(); }
function sheetName_(m) { return MONTHS[m - 1] + ' ' + yy_(); }

function lastDataRow_(sh) {
  // השורה האחרונה שיש בה תאריך, חנות או פירוט בעמודות B..E
  var n = Math.max(sh.getLastRow() - FIRST_ROW + 1, 1);
  var v = sh.getRange(FIRST_ROW, 2, n, 4).getValues();
  var last = FIRST_ROW - 1;
  for (var i = 0; i < v.length; i++) {
    if (String(v[i][0]).trim() || String(v[i][2]).trim() || String(v[i][3]).trim()) last = FIRST_ROW + i;
  }
  return last;
}

function getOrCreateMonth_(m) {
  var name = sheetName_(m);
  var sh = ss_().getSheetByName(name);
  if (sh) return sh;
  var tpl = ss_().getSheetByName('Template');
  sh = tpl.copyTo(ss_()).setName(name);
  // ממקמים אחרי החודש הקודם שקיים
  var idx = sh.getIndex();
  for (var p = m - 1; p >= 1; p--) {
    var prev = ss_().getSheetByName(sheetName_(p));
    if (prev) { idx = prev.getIndex() + 1; break; }
  }
  ss_().setActiveSheet(sh);
  ss_().moveActiveSheet(idx);
  return sh;
}

function rowValues_(it) {
  var d = new Date(it.date + 'T12:00:00');
  var amount = Number(it.amount) || 0;
  var cash = it.payment === 'מזומן';
  return [
    d.getDate() + '.' + (d.getMonth() + 1),
    DAYS[d.getDay()],
    String(it.store || '').trim(),
    String(it.details || '').trim(),
    cash ? 'מזומן' : 'אשראי',
    cash ? amount : '',
    cash ? '' : amount,
    String(it.category || '').trim(),
    !!it.music
  ];
}

function writeRow_(sh, row, it) {
  sh.getRange(row, 2).setNumberFormat('@');
  sh.getRange(row, 2, 1, 9).setValues([rowValues_(it)]);
}

/* ---------- פעולות ---------- */
function addMany_(items) {
  var done = getProp_('ids') || [];
  var added = [];
  items.forEach(function (it) {
    if (!it || !it.date || !(Number(it.amount) > 0)) return;
    if (it.id && done.indexOf(it.id) >= 0) { added.push(it.id); return; }   // כבר נשמר
    var m = Number(it.date.split('-')[1]);
    var sh = getOrCreateMonth_(m);
    writeRow_(sh, lastDataRow_(sh) + 1, it);
    if (it.id) { done.push(it.id); added.push(it.id); }
  });
  setProp_('ids', done.slice(-300));   // ערך ב-PropertiesService מוגבל ל-9KB
  return { ok: true, added: added };
}

function editRow_(it) {
  var sh = ss_().getSheetByName(it.ref.sheet);
  if (!sh) throw new Error('החודש לא נמצא');
  var newMonth = Number(it.date.split('-')[1]);
  if (sheetName_(newMonth) !== it.ref.sheet) {            // הועבר לחודש אחר
    deleteRow_(it.ref);
    return addMany_([it]);
  }
  writeRow_(sh, it.ref.row, it);
  return { ok: true };
}

function deleteRow_(ref) {
  var sh = ss_().getSheetByName(ref.sheet);
  if (!sh) throw new Error('החודש לא נמצא');
  var last = lastDataRow_(sh);
  var r = Number(ref.row);
  if (r < FIRST_ROW || r > last) throw new Error('השורה לא נמצאה');
  if (r < last) {
    var below = sh.getRange(r + 1, 2, last - r, 9).getValues();
    sh.getRange(r, 2, 1, 1).setNumberFormat('@');
    sh.getRange(r, 2, last - r, 9).setValues(below);
  }
  sh.getRange(last, 2, 1, 8).clearContent();
  sh.getRange(last, 10).setValue(false);
  return { ok: true };
}

function setWallet_(amount) {
  var m = new Date().getMonth() + 1;
  getOrCreateMonth_(m).getRange('K11').setValue(Number(amount) || 0);
  return { ok: true };
}

function getData_() {
  var ss = ss_();
  var set = ss.getSheetByName(SETTINGS);
  var cats = set.getRange('B5:B40').getValues().map(function (r) { return String(r[0]).trim(); }).filter(String);
  var aliasRows = set.getRange('G5:H200').getValues();
  var alias = {};
  aliasRows.forEach(function (r) { if (String(r[0]).trim()) alias[String(r[0]).trim()] = String(r[1]).trim(); });

  var rows = [];
  var wallet = null;
  var now = new Date();
  for (var m = 1; m <= 12; m++) {
    var sh = ss.getSheetByName(sheetName_(m));
    if (!sh) continue;
    if (m === now.getMonth() + 1) wallet = sh.getRange('K11').getValue();
    var last = lastDataRow_(sh);
    if (last < FIRST_ROW) continue;
    var v = sh.getRange(FIRST_ROW, 2, last - FIRST_ROW + 1, 9).getValues();
    v.forEach(function (r, i) {
      if (!String(r[2]).trim() && !String(r[3]).trim()) return;
      var day = parseInt(String(r[0]), 10) || 1;
      var cash = typeof r[5] === 'number' ? r[5] : 0;
      var cc = typeof r[6] === 'number' ? r[6] : 0;
      rows.push({
        ref: { sheet: sh.getName(), row: FIRST_ROW + i },
        date: Utilities.formatString('20%s-%02d-%02d', yy_(), m, day),
        store: String(r[2]).trim(),
        storeKey: alias[String(r[2]).trim()] || String(r[2]).trim(),
        details: String(r[3]).trim(),
        payment: String(r[4]).trim() || (cash ? 'מזומן' : 'אשראי'),
        amount: Math.round((cash + cc) * 100) / 100,
        category: String(r[7]).trim(),
        music: r[8] === true
      });
    });
  }
  return { rows: rows, categories: cats, favs: getProp_('favs') || [], wallet: wallet, year: '20' + yy_() };
}

/* ---------- אחסון קטן (מועדפים וכו׳) ---------- */
function getProp_(k) {
  var v = PropertiesService.getScriptProperties().getProperty(k);
  return v ? JSON.parse(v) : null;
}
function setProp_(k, v) {
  PropertiesService.getScriptProperties().setProperty(k, JSON.stringify(v));
  return { ok: true };
}
