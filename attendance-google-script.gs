/* WAZZUPDOG - Attendance relay (Google Apps Script)
   1) افتح Google Sheet جديد  ->  Extensions  ->  Apps Script
   2) امسح الكود اللي موجود والصق الكود ده  ->  Save
   3) Deploy -> New deployment -> Web app
        Execute as: Me      |   Who has access: Anyone
   4) انسخ رابط الـ Web app والصقه في التطبيق (الإعدادات -> الحضور). */

const KEY = 'c04b9f18bce30d6fb3';            // نفس المفتاح اللي في التطبيق
const MANAGER_EMAIL = '';         // اختياري: إيميلك لتنبيه الخروج من المحل (يوصل حتى والتطبيق مقفول)
const TG_TOKEN = '';              // اختياري: توكن بوت تيليجرام
const TG_CHAT = '';               // اختياري: رقم الشات في تيليجرام
const TZ = 'Asia/Bahrain';
const VER_ = 2;   // نسخة الكود (لازم تكون 2 علشان تظهر حالة الاتصال)
const SHEET = 'Attendance';
const TYPES = { in: 'Check-in', out: 'Check-out', xo: 'LEFT ZONE', xb: 'BACK IN ZONE' };

const SHEET_ID = '';              // اختياري: لو السكريبت مش مربوط بالشيت، اكتب هنا ID الشيت (اللي في رابطه بين /d/ و /edit)
function ss_() {
  if (SHEET_ID) return SpreadsheetApp.openById(SHEET_ID);
  const a = SpreadsheetApp.getActiveSpreadsheet();      // لو السكريبت اتفتح من داخل الشيت
  if (a) return a;
  const pr = PropertiesService.getScriptProperties();   // سكريبت مستقل: ينشئ شيت جديد مرة واحدة ويفتكره
  const id = pr.getProperty('SSID');
  if (id) return SpreadsheetApp.openById(id);
  const n = SpreadsheetApp.create('WAZZUPDOG Attendance');
  pr.setProperty('SSID', n.getId());
  return n;
}
function sheet_() {
  const ss = ss_();
  let s = ss.getSheetByName(SHEET);
  if (!s) {
    s = ss.insertSheet(SHEET);
    s.appendRow(['ID', 'Time', 'Employee', 'Branch', 'Type', 'Shift date', 'Min', 'Location', 'Distance m', 'Device', 'JSON']);
    s.setFrozenRows(1);
  }
  return s;
}
function out_(o) {
  o.now = Date.now(); o.v = VER_;
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function doPost(e) {
  try {
    const b = JSON.parse(e.postData.contents);
    if (b.key !== KEY) return out_({ ok: false, err: 'key' });
    if (b.hb) {   // heartbeat: employee is online
      b.hb.srv = Date.now();
      CacheService.getScriptCache().put('pr_' + b.hb.e, JSON.stringify(b.hb), 21600);
      return out_({ ok: true });
    }
    const r = b.rec;
    if (!r || !r.id || !r.e || !r.ts) return out_({ ok: false, err: 'bad' });
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    let dup = false;
    try {
      const s = sheet_();
      const n = s.getLastRow();
      const ids = n > 1 ? s.getRange(2, 1, n - 1, 1).getValues().map(x => x[0]) : [];
      if (ids.indexOf(r.id) >= 0) dup = true;
      else s.appendRow([r.id, new Date(r.ts), r.n, r.b === 'J' ? 'Juffair' : 'Hamala', TYPES[r.k] || r.k, r.d, r.dm,
        r.ok === true ? 'inside' : r.ok === false ? 'outside' : 'n/a', r.di == null ? '' : Math.round(r.di), r.dl || '', JSON.stringify(r)]);
    } finally { lock.releaseLock(); }
    if (!dup) { try { alert_(r); } catch (z) {} }
    return out_({ ok: true, dup: dup });
  } catch (err) { return out_({ ok: false, err: String(err) }); }
}
function doGet(e) {
  try {
    const p = e.parameter || {};
    if (p.key !== KEY) return out_({ ok: false, err: 'key' });
    const s = sheet_(), n = s.getLastRow();
    if (p.action === 'ping') return out_({ ok: true, n: Math.max(0, n - 1) });
    let from = parseInt(p.from) || Math.max(2, n - 2999);
    if (from < 2) from = 2;
    const recs = [];
    if (n >= from) {
      s.getRange(from, 11, n - from + 1, 1).getValues().forEach(x => { try { recs.push(JSON.parse(x[0])); } catch (z) {} });
    }
    const pres = {};
    const ids = String(p.ids || '').split(',').filter(String);
    if (ids.length) {
      const got = CacheService.getScriptCache().getAll(ids.map(i => 'pr_' + i));
      ids.forEach(i => { const v = got['pr_' + i]; if (v) { try { pres[i] = JSON.parse(v); } catch (z) {} } });
    }
    return out_({ ok: true, recs: recs, n: n, pres: pres });
  } catch (err) { return out_({ ok: false, err: String(err) }); }
}
function alert_(r) {
  if (r.k !== 'xo' && r.k !== 'xb') return;
  const t = Utilities.formatDate(new Date(r.ts), TZ, 'HH:mm');
  const br = r.b === 'J' ? 'Juffair' : 'Hamala';
  const map = r.la != null ? '\nhttps://maps.google.com/?q=' + r.la + ',' + r.lo : '';
  const msg = r.k === 'xo'
    ? '⚠ ' + r.n + ' (' + br + ') left the shop zone at ' + t + (r.g > 5 ? ' (approx.)' : '') + ' · ' + Math.round(r.di) + ' m away' + map
    : '✅ ' + r.n + ' (' + br + ') is back at ' + t + ' · was out ' + r.dm + ' min (max ' + (r.md || '?') + ' m)';
  if (MANAGER_EMAIL) MailApp.sendEmail(MANAGER_EMAIL, 'WAZZUPDOG: ' + (r.k === 'xo' ? 'left shop' : 'back in shop') + ' - ' + r.n, msg);
  if (TG_TOKEN && TG_CHAT) UrlFetchApp.fetch('https://api.telegram.org/bot' + TG_TOKEN + '/sendMessage', { method: 'post', payload: { chat_id: TG_CHAT, text: msg } });
}
