// שמירה בענן לכלי "אתגרים ונתונים" (סטטוס 2)
// מדביקים את כל הקובץ הזה ב-Apps Script של גיליון Google (תוספים > Apps Script), שומרים ופורסים כ"אפליקציית אינטרנט".

const MAIN = 'נתונים';
const HIST = 'היסטוריה';
const HEAD = ['מפתח', 'עודכן', 'רשות', 'ראש צוות עיר', 'מועד המפגש', 'מוכנות',
  'מעונות', 'גני ילדים', 'יסודי', 'על-יסודי', 'אקלים חינוכי', 'תחום נוסף',
  'ממשק בשותפויות', 'הסיוע המבוקש', 'נתונים מלאים'];
const KEY_RE = /^[A-Za-z0-9]{20,40}$/;
const HIST_EVERY_MS = 10 * 60 * 1000; // עותק להיסטוריה לכל היותר פעם ב-10 דקות לכל רשות

function sheet_(name, head) {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(name);
  if (!s) {
    s = ss.insertSheet(name);
    s.appendRow(head);
    s.setFrozenRows(1);
    s.getRange(1, 1, 1, head.length).setFontWeight('bold');
    s.setRightToLeft(true);
  }
  return s;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function row_(s, key) {
  const n = s.getLastRow() - 1;
  if (n < 1) return 0;
  const hit = s.getRange(2, 1, n, 1).createTextFinder(key).matchEntireCell(true).findNext();
  return hit ? hit.getRow() : 0;
}

function doGet(e) {
  const key = String((e.parameter || {}).k || '');
  if (!KEY_RE.test(key)) return out_({ ok: false, err: 'key' });
  const s = sheet_(MAIN, HEAD);
  const r = row_(s, key);
  if (!r) return out_({ ok: true, data: null });
  const v = s.getRange(r, 1, 1, HEAD.length).getValues()[0];
  let data = null;
  try { data = JSON.parse(v[HEAD.length - 1]); } catch (err) {}
  return out_({ ok: true, data: data, updated: v[1] instanceof Date ? v[1].getTime() : 0 });
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, err: 'json' }); }
  const key = String(b.k || '');
  if (!KEY_RE.test(key) || !b.data || typeof b.data !== 'object') return out_({ ok: false, err: 'key' });
  const json = JSON.stringify(b.data);
  if (json.length > 48000) return out_({ ok: false, err: 'size' });
  const f = b.flat || {};
  const cell = x => String(x == null ? '' : x).slice(0, 2000);
  const now = new Date();
  const vals = [key, now, cell(f.city), cell(f.head), cell(f.date), cell(f.pct),
    cell(f.maon), cell(f.gan), cell(f.yes), cell(f.al), cell(f.clim), cell(f.ext),
    cell(f.iface), cell(f.help), json];
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const s = sheet_(MAIN, HEAD);
    const r = row_(s, key);
    let prev = null;
    if (r) {
      prev = s.getRange(r, 1, 1, HEAD.length).getValues()[0];
      s.getRange(r, 1, 1, HEAD.length).setValues([vals]);
    } else {
      s.appendRow(vals);
    }
    // היסטוריה: שומרים את הגרסה הקודמת, כדי שאפשר יהיה לשחזר גם אם משהו נמחק בטעות
    if (prev && prev[1] instanceof Date && now - prev[1] > HIST_EVERY_MS) {
      sheet_(HIST, HEAD).appendRow(prev);
    } else if (!prev) {
      sheet_(HIST, HEAD).appendRow(vals);
    }
  } finally {
    lock.releaseLock();
  }
  return out_({ ok: true, updated: now.getTime() });
}
