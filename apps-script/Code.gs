/** @OnlyCurrentDoc */
/**
 * דף הרשמה לארוחה משותפת: השרת.
 * הנתונים נשמרים בגיליון שהסקריפט מחובר אליו, בשלוש לשוניות:
 *   הגדרות  : כותרת, תת כותרת, פרטים, הודעה
 *   תפריט   : קטגוריה | פריט | כמות | הערה
 *   הרשמות  : נכתב אוטומטית מהדף (אפשר למחוק שורה ידנית כדי לבטל הרשמה)
 * לשבת הבאה: מוחקים את השורות בלשונית "הרשמות" ומעדכנים את "תפריט".
 */

const SHEET_SETTINGS = 'הגדרות';
const SHEET_MENU = 'תפריט';
const SHEET_SIGNUPS = 'הרשמות';
const EXTRA_KEY = '__extra__';

const DEFAULT_SETTINGS = [
  ['שדה', 'ערך'],
  ['כותרת', 'ארוחת שבת משותפת'],
  ['תת כותרת', 'שבת חנוכה תשפ״ז'],
  ['פרטים', ''],
  ['הודעה', 'בחרו מה אתם מביאים ורשמו את השם. אפשר לבטל מאותו טלפון שממנו נרשמתם.']
];

// התפריט ההתחלתי. אחרי ההתקנה עורכים אותו ישירות בלשונית "תפריט".
const DEFAULT_MENU = [
  ['קטגוריה', 'פריט', 'כמות', 'הערה'],
  ['חלות וסלטים', 'חלות', 1, ''],
  ['חלות וסלטים', 'סלטים', 1, ''],
  ['חלות וסלטים', 'סלט חי', 2, ''],
  ['חלות וסלטים', 'סלט כבד', 1, ''],
  ['חלות וסלטים', 'סלט ביצים', 1, ''],
  ['עיקריות', 'תבנית שניצלים', 1, ''],
  ['עיקריות', 'תוספת', 1, ''],
  ['עיקריות', 'סיר טשולנט', 1, ''],
  ['קינוח', 'קינוח', 1, '']
];

function doGet(e) {
  ensureSetup_();
  if (e && e.parameter && e.parameter.api) return json_(handle_(e.parameter));
  const title = getSettings_()['כותרת'] || 'ארוחה משותפת';
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// הדף החיצוני (GitHub Pages) שולח לכאן בקשות JSON
function doPost(e) {
  let req = {};
  try { req = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) { req = {}; }
  return json_(handle_(req));
}

function handle_(req) {
  try {
    const action = String(req.action || req.api || 'getState');
    let state;
    if (action === 'signUp') state = signUp(req.key, req.name, req.note, req.token);
    else if (action === 'cancel') state = cancel(req.id, req.token);
    else state = getState(req.token);
    return { ok: true, state: state };
  } catch (err) {
    return { ok: false, error: String((err && err.message) || err) };
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- פעולות שהדף קורא להן ---------- */

function getState(token) {
  ensureSetup_();
  return buildState_(cleanToken_(token));
}

function signUp(key, name, note, token) {
  name = clean_(name, 40);
  note = clean_(note, 80);
  key = String(key || '');
  token = cleanToken_(token);
  if (!name) throw new Error('NO_NAME');

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    let label;
    if (key === EXTRA_KEY) {
      if (!note) throw new Error('NO_WHAT');
      label = 'תוספת';
    } else {
      const item = readMenu_().find(function (m) { return m.key === key; });
      if (!item) throw new Error('GONE');
      const count = readSignups_().filter(function (s) { return s.key === key; }).length;
      if (count >= item.qty) throw new Error('FULL');
      label = item.cat + ' / ' + item.name;
    }
    sheet_(SHEET_SIGNUPS).appendRow([
      new Date(), Utilities.getUuid(), key, label, safe_(name), safe_(note), token
    ]);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return buildState_(token);
}

function cancel(id, token) {
  token = cleanToken_(token);
  id = String(id || '');
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = sheet_(SHEET_SIGNUPS);
    const values = sh.getDataRange().getValues();
    for (let r = values.length - 1; r >= 1; r--) {
      if (String(values[r][1]) === id) {
        if (!token || String(values[r][6]) !== token) throw new Error('NOT_YOURS');
        sh.deleteRow(r + 1);
        SpreadsheetApp.flush();
        return buildState_(token);
      }
    }
  } finally {
    lock.releaseLock();
  }
  return buildState_(token);
}

/* ---------- בניית המצב שנשלח לדף ---------- */

function buildState_(token) {
  const s = getSettings_();
  const menu = readMenu_();
  const signups = readSignups_();
  const pub = function (x) {
    return { id: x.id, name: x.name, note: x.note, mine: !!token && x.token === token };
  };

  const byKey = {};
  signups.forEach(function (x) { (byKey[x.key] = byKey[x.key] || []).push(x); });

  const cats = [];
  const catIndex = {};
  const known = {};
  let total = 0;
  let taken = 0;
  menu.forEach(function (m) {
    known[m.key] = true;
    if (!(m.cat in catIndex)) {
      catIndex[m.cat] = cats.length;
      cats.push({ name: m.cat, items: [] });
    }
    const slots = (byKey[m.key] || []).map(pub);
    total += m.qty;
    taken += Math.min(m.qty, slots.length);
    cats[catIndex[m.cat]].items.push({ key: m.key, name: m.name, note: m.note, qty: m.qty, slots: slots });
  });

  // תוספות, וגם הרשמות לפריט ששמו שונה או נמחק מהתפריט
  const extras = [];
  signups.forEach(function (x) {
    if (x.key === EXTRA_KEY) extras.push(pub(x));
    else if (!known[x.key]) {
      const p = pub(x);
      const label = String(x.label || '').split(' / ').pop();
      p.note = [label, x.note].filter(String).join(', ');
      extras.push(p);
    }
  });

  return {
    settings: {
      title: s['כותרת'] || 'ארוחה משותפת',
      subtitle: s['תת כותרת'] || '',
      details: s['פרטים'] || '',
      message: s['הודעה'] || ''
    },
    cats: cats,
    extras: extras,
    total: total,
    taken: taken,
    url: ScriptApp.getService().getUrl()
  };
}

/* ---------- קריאה מהגיליון ---------- */

function readMenu_() {
  const rows = sheet_(SHEET_MENU).getDataRange().getValues().slice(1);
  const out = [];
  const byKey = {};
  rows.forEach(function (r) {
    const name = String(r[1] || '').trim();
    if (!name) return;
    const cat = String(r[0] || '').trim() || 'כללי';
    const qty = Math.max(1, Math.min(50, parseInt(r[2], 10) || 1));
    const key = cat + '|' + name;
    if (byKey[key]) { byKey[key].qty += qty; return; }
    const m = { key: key, cat: cat, name: name, qty: qty, note: String(r[3] || '').trim() };
    byKey[key] = m;
    out.push(m);
  });
  return out;
}

function readSignups_() {
  const rows = sheet_(SHEET_SIGNUPS).getDataRange().getValues().slice(1);
  return rows
    .filter(function (r) { return r[1] && r[4]; })
    .map(function (r) {
      return {
        id: String(r[1]), key: String(r[2]), label: String(r[3]),
        name: String(r[4]), note: String(r[5] || ''), token: String(r[6] || '')
      };
    });
}

function getSettings_() {
  const out = {};
  sheet_(SHEET_SETTINGS).getDataRange().getValues().slice(1).forEach(function (r) {
    const k = String(r[0] || '').trim();
    if (k) out[k] = String(r[1] || '').trim();
  });
  return out;
}

/* ---------- הקמה ראשונה ---------- */

function ensureSetup_() {
  const ss = SpreadsheetApp.getActive();
  if (ss.getSheetByName(SHEET_SETTINGS) && ss.getSheetByName(SHEET_MENU) && ss.getSheetByName(SHEET_SIGNUPS)) return;
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    makeSheet_(ss, SHEET_SETTINGS, DEFAULT_SETTINGS, [120, 420]);
    makeSheet_(ss, SHEET_MENU, DEFAULT_MENU, [140, 200, 70, 260]);
    const sh = makeSheet_(ss, SHEET_SIGNUPS,
      [['זמן', 'מזהה', 'מפתח', 'פריט', 'שם', 'פירוט', 'אסימון']], [140, 60, 60, 220, 160, 220, 60]);
    if (sh) {
      sh.hideColumns(2, 2);
      sh.hideColumns(7);
    }
    const first = ss.getSheets()[0];
    if (first && first.getLastRow() === 0 && ss.getSheets().length > 3 &&
        [SHEET_SETTINGS, SHEET_MENU, SHEET_SIGNUPS].indexOf(first.getName()) === -1) {
      ss.deleteSheet(first);
    }
  } finally {
    lock.releaseLock();
  }
}

function makeSheet_(ss, name, rows, widths) {
  if (ss.getSheetByName(name)) return null;
  const sh = ss.insertSheet(name);
  sh.setRightToLeft(true);
  sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  sh.getRange(1, 1, 1, rows[0].length).setFontWeight('bold').setBackground('#e6edf8');
  sh.setFrozenRows(1);
  widths.forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  return sh;
}

/* ---------- עזר ---------- */

function sheet_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('MISSING_SHEET');
  return sh;
}

function clean_(v, max) {
  return String(v == null ? '' : v).replace(/\s+/g, ' ').trim().slice(0, max);
}

function cleanToken_(t) {
  return String(t == null ? '' : t).replace(/[^\w-]/g, '').slice(0, 64);
}

// מונע מערך שמתחיל ב־= להפוך לנוסחה בגיליון
function safe_(v) {
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}
