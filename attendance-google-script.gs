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
const VER_ = 3;   // نسخة الكود (3 = يدعم تذكيرات واتساب)
const SHEET = 'Attendance';
const TYPES = { in: 'Check-in', out: 'Check-out', xo: 'LEFT ZONE', xb: 'BACK IN ZONE' };

/* ===== تذكيرات واتساب (اختياري) =====
   WA_MODE = 'cloud'     -> WhatsApp Business Cloud API من Meta (يحتاج حساب Business + قالب رسالة معتمد)
   WA_MODE = 'callmebot' -> خدمة CallMeBot المجانية (كل موظف يفعّلها مرة من موبايله ويعطيك الـ apikey)
   سيبها فاضية '' لو مش عايز إرسال تلقائي (تقدر تستخدم زر "تذكير يدوي" في التطبيق). */
const WA_MODE = '';
const WA_PHONE_ID = '';           // Meta: Phone number ID
const WA_TOKEN = '';              // Meta: Permanent access token
const WA_TEMPLATE = 'wzd_reminder';   // اسم القالب (Body فيه متغير واحد {{1}})
const WA_LANG = 'ar';             // لغة القالب
const WA_TEXT_FALLBACK = true;    // لو القالب فشل جرّب رسالة نصية (تنجح فقط خلال 24 ساعة من رد الموظف)
const CALLMEBOT_KEYS = {};        // CallMeBot: {'97333123456':'123456'}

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
    if (b.q) return out_(remUpsert_(b.q, b.win || {}));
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
    if (p.action === 'ping') return out_({ ok: true, n: Math.max(0, n - 1), wa: WA_MODE || '' });
    if (p.action === 'remtest') { const x = waSend_(String(p.phone || ''), 'WAZZUPDOG: test message / رسالة تجربة ✅'); return out_({ ok: x.ok, note: x.note, mode: WA_MODE || 'off' }); }
    if (p.action === 'remlist') return out_({ ok: true, rows: remList_(), mode: WA_MODE || 'off' });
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


/* ================= تذكيرات واتساب ================= */
const REM = 'Reminders';
function rem_() {
  const ss = ss_(); let s = ss.getSheetByName(REM);
  if (!s) { s = ss.insertSheet(REM); s.appendRow(['Key', 'Due', 'Name', 'Type', 'Phone', 'Text', 'Status', 'Sent at', 'Note', 'JSON']); s.setFrozenRows(1); }
  return s;
}
function remUpsert_(q, win) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const s = rem_(), n = s.getLastRow();
    const rows = n > 1 ? s.getRange(2, 1, n - 1, 10).getValues() : [];
    const idx = {}; rows.forEach((r, i) => { idx[r[0]] = i; });
    const want = {}; let added = 0;
    q.forEach(it => {
      want[it.k] = 1;
      const rowVals = [it.k, new Date(it.due), it.n, it.t, String(it.p), it.x];
      if (idx[it.k] !== undefined) {
        const r = rows[idx[it.k]];
        if (r[6] === '' || r[6] === 'cancelled') {
          s.getRange(idx[it.k] + 2, 1, 1, 7).setValues([rowVals.concat([''])]);
          s.getRange(idx[it.k] + 2, 10).setValue(JSON.stringify(it));
        }
      } else { s.appendRow(rowVals.concat(['', '', '', JSON.stringify(it)])); added++; }
    });
    rows.forEach((r, i) => {
      if (r[6] !== '' || want[r[0]]) return;
      const d = new Date(r[1]).getTime();
      if (win.from && d >= win.from && d <= win.to) s.getRange(i + 2, 7).setValue('cancelled');
    });
    return { ok: true, n: q.length, added: added };
  } finally { lock.releaseLock(); }
}
function remList_() {
  const s = rem_(), n = s.getLastRow(); if (n < 2) return [];
  const from = Math.max(2, n - 59);
  return s.getRange(from, 1, n - from + 1, 9).getValues().map(r => [r[0], new Date(r[1]).getTime(), r[2], r[3], r[6], r[7] ? new Date(r[7]).getTime() : 0, r[8]]);
}
function recent_() {
  const s = sheet_(), n = s.getLastRow(); if (n < 2) return [];
  const from = Math.max(2, n - 400), out = [];
  s.getRange(from, 11, n - from + 1, 1).getValues().forEach(x => { try { out.push(JSON.parse(x[0])); } catch (z) {} });
  return out;
}
// شغّلها كل 5 دقايق بالـ Trigger (شغّل setupReminders مرة واحدة)
function remTick() {
  if (!WA_MODE) return;
  const s = rem_(), n = s.getLastRow(); if (n < 2) return;
  const rows = s.getRange(2, 1, n - 1, 10).getValues(), now = Date.now(); let recs = null;
  rows.forEach((r, i) => {
    if (r[6] !== '') return;
    const due = new Date(r[1]).getTime(); if (due > now) return;
    const row = i + 2;
    if (now - due > 25 * 60000) { s.getRange(row, 7).setValue('expired'); return; }
    let it; try { it = JSON.parse(r[9]); } catch (z) { s.getRange(row, 7).setValue('bad'); return; }
    if (it.t === 'in' || it.t === 'out') {
      if (!recs) recs = recent_();
      if (recs.some(x => x.e === it.e && x.d === it.d && x.k === it.t)) { s.getRange(row, 7).setValue('skipped (already done)'); return; }
    }
    const res = waSend_(String(it.p), String(it.x));
    s.getRange(row, 7, 1, 3).setValues([[res.ok ? 'sent' : 'failed', new Date(), res.note || '']]);
  });
}
function setupReminders() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'remTick').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('remTick').timeBased().everyMinutes(5).create();
}
function waSend_(ph, text) {
  ph = String(ph).replace(/\D/g, '');
  if (!ph) return { ok: false, note: 'no phone' };
  try {
    if (WA_MODE === 'cloud') {
      const url = 'https://graph.facebook.com/v20.0/' + WA_PHONE_ID + '/messages';
      const hdr = { Authorization: 'Bearer ' + WA_TOKEN };
      const flat = String(text).replace(/\s*[\r\n]+\s*/g, ' | ').replace(/ {2,}/g, ' ');
      let body = { messaging_product: 'whatsapp', to: ph, type: 'template', template: { name: WA_TEMPLATE, language: { code: WA_LANG }, components: [{ type: 'body', parameters: [{ type: 'text', text: flat }] }] } };
      let r = UrlFetchApp.fetch(url, { method: 'post', contentType: 'application/json', headers: hdr, payload: JSON.stringify(body), muteHttpExceptions: true });
      if (r.getResponseCode() >= 300 && WA_TEXT_FALLBACK) {
        body = { messaging_product: 'whatsapp', to: ph, type: 'text', text: { body: text } };
        r = UrlFetchApp.fetch(url, { method: 'post', contentType: 'application/json', headers: hdr, payload: JSON.stringify(body), muteHttpExceptions: true });
      }
      return { ok: r.getResponseCode() < 300, note: r.getContentText().slice(0, 180) };
    }
    if (WA_MODE === 'callmebot') {
      const k = CALLMEBOT_KEYS[ph]; if (!k) return { ok: false, note: 'no CallMeBot key for ' + ph };
      const r = UrlFetchApp.fetch('https://api.callmebot.com/whatsapp.php?phone=' + ph + '&text=' + encodeURIComponent(text) + '&apikey=' + k, { muteHttpExceptions: true });
      return { ok: r.getResponseCode() < 300, note: r.getContentText().replace(/<[^>]+>/g, ' ').slice(0, 180) };
    }
    return { ok: false, note: 'WA_MODE is empty (automatic WhatsApp is off)' };
  } catch (e) { return { ok: false, note: String(e) }; }
}
