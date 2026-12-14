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
var TAGS_COL = 14;          // עמודה N: קטגוריות נוספות (למשל סשה), מופרדות בפסיק
var SUBS_RANGE = 'J5:N40';  // בגיליון ההגדרות: מנויים וחיובים קבועים (שם, סכום, תדירות, יום בחודש, עד מתי)
var BIT_CELL = 'K43';        // בגיליון ההגדרות: יתרה בביט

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
    case 'setSubs':   return setSubs_(req.subs || []);
    case 'setBit':    return setBit_(req.amount);
    case 'arrange':   return arrange_(req);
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

var TOPUP = 'טעינת ביט';      // העברה מהאשראי לביט: לא הוצאה, ולכן בלי סכום בעמודות F ו-G (הסכום כתוב בפירוט)
var PAYS = ['אשראי', 'מזומן', 'ביט'];
function r2_(n) { return Math.round(Number(n) * 100) / 100; }

// עמודות E (אמצעי תשלום), F (מזומן), G (כל השאר)
function payCols_(it, amount) {
  if (it.payment === TOPUP) return [TOPUP, '', ''];
  var parts = (it.split || []).filter(function (p) { return p && PAYS.indexOf(p.pay) >= 0 && Number(p.amount) > 0; });
  if (parts.length > 1) {                                   // תשלום מפוצל, למשל "מזומן 50 + אשראי 30"
    var cash = 0, other = 0;
    parts.forEach(function (p) { if (p.pay === 'מזומן') cash += Number(p.amount); else other += Number(p.amount); });
    return [parts.map(function (p) { return p.pay + ' ' + r2_(p.amount); }).join(' + '), cash ? r2_(cash) : '', other ? r2_(other) : ''];
  }
  var isCash = it.payment === 'מזומן';
  return [it.payment === 'ביט' ? 'ביט' : isCash ? 'מזומן' : 'אשראי', isCash ? amount : '', isCash ? '' : amount];
}

function rowValues_(it) {
  var d = new Date(it.date + 'T12:00:00');
  var amount = Number(it.amount) || 0;
  var pay = payCols_(it, amount);
  return [
    d.getDate() + '.' + (d.getMonth() + 1),
    DAYS[d.getDay()],
    String(it.store || '').trim(),
    String(it.details || '').trim(),
    pay[0],
    pay[1],
    pay[2],
    String(it.category || '').trim(),
    !!it.music
  ];
}

function writeRow_(sh, row, it) {
  sh.getRange(row, 2).setNumberFormat('@');
  sh.getRange(row, 2, 1, 9).setValues([rowValues_(it)]);
  sh.getRange(row, TAGS_COL).setValue((it.tags || []).map(function (t) { return String(t).trim(); }).filter(String).join(', '));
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
    // גם ההערות (M) והתגיות (N) עולות יחד עם השורה. K ו-L לא זזים
    var side = sh.getRange(r + 1, 13, last - r, 2).getValues();
    sh.getRange(r, 13, last - r, 2).setValues(side);
  }
  sh.getRange(last, 2, 1, 8).clearContent();
  sh.getRange(last, 10).setValue(false);
  sh.getRange(last, 13, 1, 2).clearContent();
  return { ok: true };
}

/* שינוי סדר בתוך יום והעברה ליום אחר (גרירה באפליקציה).
   order: השורות של היום, מלמעלה למטה כמו שהן מוצגות (החדשה למעלה = השורה הגבוהה בגיליון).
   move: השורה שעברה מיום אחר, אם יש. השורות רק מחליפות ביניהן תוכן. K ו-L לא זזים */
function readRow_(sh, row) {
  var main = sh.getRange(row, 2, 1, 9).getValues()[0];
  main[0] = sh.getRange(row, 2).getDisplayValue();
  return { main: main, side: sh.getRange(row, 13, 1, 2).getValues()[0] };
}
function putRow_(sh, row, v) {
  sh.getRange(row, 2).setNumberFormat('@');
  sh.getRange(row, 2, 1, 9).setValues([v.main]);
  sh.getRange(row, 13, 1, 2).setValues([v.side]);
}
function arrange_(req) {
  var parts = String(req.day || '').split('-'), m = Number(parts[1]), d = Number(parts[2]);
  if (!m || !d) throw new Error('תאריך לא תקין');
  var target = sheetName_(m), dayTxt = d + '.' + m, dow = DAYS[new Date(req.day + 'T12:00:00').getDay()];
  var same = function (a, b) { return a.sheet === b.sheet && a.row === b.row; };
  var order = (req.order || []).map(function (r) { return { sheet: String(r.sheet), row: Number(r.row) }; });
  var check = function (sh, row) { if (!sh || row < FIRST_ROW || row > lastDataRow_(sh)) throw new Error('השורה לא נמצאה, כדאי לרענן'); };
  if (req.move) {
    var mv = { sheet: String(req.move.sheet), row: Number(req.move.row) }, src = ss_().getSheetByName(mv.sheet);
    check(src, mv.row);
    if (mv.sheet === target) {
      src.getRange(mv.row, 2).setNumberFormat('@');
      src.getRange(mv.row, 2, 1, 2).setValues([[dayTxt, dow]]);
    } else {                                                // לחודש אחר: מוחקים שם ומוסיפים בסוף החודש החדש
      var v = readRow_(src, mv.row);
      v.main[0] = dayTxt; v.main[1] = dow;
      deleteRow_(mv);
      var dst = getOrCreateMonth_(m), nr = lastDataRow_(dst) + 1;
      putRow_(dst, nr, v);
      order = order.map(function (r) { return same(r, mv) ? { sheet: target, row: nr } : r; });
    }
  }
  if (order.length < 2) return { ok: true };
  var sh = ss_().getSheetByName(target);
  var vals = order.map(function (r) {
    if (r.sheet !== target) throw new Error('השורות לא באותו חודש');
    check(sh, r.row);
    var v = readRow_(sh, r.row);
    if (parseInt(v.main[0], 10) !== d) throw new Error('הנתונים השתנו, כדאי לרענן');
    return v;
  });
  var slots = order.map(function (r) { return r.row; }).sort(function (a, b) { return b - a; });
  for (var i = 1; i < slots.length; i++) if (slots[i] === slots[i - 1]) throw new Error('שורה כפולה');
  slots.forEach(function (row, i) { putRow_(sh, row, vals[i]); });
  return { ok: true };
}

function setBit_(amount) {
  ss_().getSheetByName(SETTINGS).getRange(BIT_CELL).setValue(Number(amount) || 0);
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
    var v = sh.getRange(FIRST_ROW, 2, last - FIRST_ROW + 1, 13).getValues();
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
        music: r[8] === true,
        tags: String(r[12] || '').split(',').map(function (t) { return t.trim(); }).filter(String)
      });
    });
  }
  return { rows: rows, categories: cats, favs: getProp_('favs') || [], wallet: wallet, year: '20' + yy_(), subs: getSubs_(set), bit: set.getRange(BIT_CELL).getValue() };
}

/* ---------- מנויים וחיובים קבועים (בגיליון ההגדרות) ---------- */
function getSubs_(set) {
  var tz = ss_().getSpreadsheetTimeZone();
  return set.getRange(SUBS_RANGE).getValues().map(function (r, i) {
    var name = String(r[0]).trim();
    if (!name) return null;
    var end = r[4] instanceof Date ? Utilities.formatDate(r[4], tz, 'yyyy-MM-dd') : String(r[4] || '').trim();
    return { id: 's' + i, name: name, amount: typeof r[1] === 'number' ? r[1] : '', cycle: String(r[2]).trim() === 'שנתי' ? 'year' : 'month', day: Number(r[3]) || '', end: end };
  }).filter(Boolean);
}

function setSubs_(list) {
  var rg = ss_().getSheetByName(SETTINGS).getRange(SUBS_RANGE);
  var rows = rg.getValues().map(function () { return ['', '', '', '', '']; });
  list.slice(0, rows.length).forEach(function (x, i) {
    var amt = Number(x.amount);
    rows[i] = [String(x.name || '').trim(), amt > 0 ? amt : '', x.cycle === 'year' ? 'שנתי' : 'חודשי', Number(x.day) || '', x.cycle === 'year' && x.end ? String(x.end) : ''];
  });
  rg.setValues(rows);
  return { ok: true };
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
