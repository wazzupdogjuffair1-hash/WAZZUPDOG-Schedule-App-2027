/* WAZZUPDOG - Attendance relay (Google Apps Script)
   1) افتح Google Sheet جديد  ->  Extensions  ->  Apps Script
   2) امسح الكود اللي موجود والصق الكود ده  ->  Save
   3) Deploy -> New deployment -> Web app
        Execute as: Me      |   Who has access: Anyone
   4) انسخ رابط الـ Web app والصقه في التطبيق (الإعدادات -> الحضور). */

const KEY = 'c04b9f18bce30d6fb3';            // نفس المفتاح اللي في التطبيق
const MANAGER_EMAIL = 'ehabrashed64@gmail.com';         // اختياري: إيميلك لتنبيه الخروج من المحل (يوصل حتى والتطبيق مقفول)
const TG_TOKEN = '';              // اختياري: توكن بوت تيليجرام
const TG_CHAT = '@Ehab_Rashed';               // اختياري: رقم الشات في تيليجرام
const TZ = 'Asia/Bahrain';
const VER_ = 7;   // نسخة الكود (5 = جدول الموظفين في الشيت + تذكيرات الإيميل + واتساب)
const SHEET = 'Attendance';
const TYPES = { in: 'Check-in', out: 'Check-out', xo: 'LEFT ZONE', xb: 'BACK IN ZONE' };

/* ===== تذكيرات واتساب (اختياري) =====
   WA_MODE = 'cloud'     -> WhatsApp Business Cloud API من Meta (يحتاج حساب Business + قالب رسالة معتمد)
   WA_MODE = 'callmebot' -> خدمة CallMeBot لواتساب (كل موظف يفعّلها مرة من موبايله ويعطيك الـ apikey)
   WA_MODE = 'tgbot'     -> تيليجرام عبر @CallMeBot_txtbot، ولو الموظف ما عنده تيليجرام (tg فاضي) أو فشل الإرسال له يُرسل على إيميله (email) تلقائياً
   سيبها فاضية '' لو مش عايز إرسال تلقائي (تقدر تستخدم زر "تذكير يدوي" في التطبيق). */
const WA_MODE = 'tgbot';
const WA_PHONE_ID = '';           // Meta: Phone number ID
const WA_TOKEN = '';              // Meta: Permanent access token
const WA_TEMPLATE = 'wzd_reminder';   // اسم القالب (Body فيه متغير واحد {{1}})
const WA_LANG = 'ar';             // لغة القالب
const WA_TEXT_FALLBACK = true;    // لو القالب فشل جرّب رسالة نصية (تنجح فقط خلال 24 ساعة من رد الموظف)
const CALLMEBOT_KEYS = {};        // CallMeBot: {'97333123456':'123456'}

/* ===== بيانات الإدارة والموظفين (الأرقام والمواعيد) ===== */
const MANAGER_NAME = 'Manager';
const MANAGER_PHONE = '97333030635';
const MANAGER_TG = '@Ehab_Rashed1';            // يوزر تيليجرام المدير '@username' (لازم يرسل /start لـ @CallMeBot_txtbot) - بدونه لن يصل شيء
const REM_SOURCE = 'static';      // 'static' = المواعيد من جدول STAFF تحت | 'app' = المواعيد من التطبيق (تتبع تعديلاتك)
const PRE_MIN = 60;               // تذكير قبل الوردية بـ (دقيقة)
const IN_AFTER = 10;              // تذكير الحضور بعد بداية الوردية بـ (دقيقة) لو ما سجّل
const OUT_AFTER = 0;              // تذكير الانصراف بعد نهاية الوردية بـ (دقيقة) لو ما سجّل
const CHECK_IN = true, CHECK_OUT = true;
// لكل موظف: tg = يوزر تيليجرام ، email = إيميله (يُستخدم تلقائياً لو ما عنده تيليجرام أو فشل الإرسال له)
// أيام الأسبوع: 0=الأحد 1=الاثنين 2=الثلاثاء 3=الأربعاء 4=الخميس 5=الجمعة 6=السبت ، null = إجازة
const wk_ = (s, e, offDays) => { const w = {}; for (let i = 0; i < 7; i++) w[i] = (offDays || []).indexOf(i) >= 0 ? null : [s, e]; return w; };
const STAFF = [
  { name: 'Michael',     match: 'michael',  branch: 'Juffair', phone: '97339194576', tg: '', email: '', week: wk_('10:50', '20:00', [0]) },
  { name: 'Nico',        match: 'nico',     branch: 'Juffair', phone: '97335408385', tg: '', email: '', week: wk_('20:00', '05:00', [2]) },
  { name: 'Kenth',       match: 'kenth',    branch: 'Juffair', phone: '97334336948', tg: '', email: '', week: wk_('20:00', '05:00', [1]) },
  { name: 'Abdelrhmen',  match: 'abdel',    branch: 'Hamala',  phone: '97338044176', tg: '', email: '',
    week: { 6: ['12:00', '00:00'], 0: ['12:00', '17:00'], 1: ['12:00', '17:00'], 2: ['12:00', '18:00'], 3: ['12:00', '18:00'], 4: ['12:00', '21:00'], 5: ['12:00', '21:00'] } },
  { name: 'Gerome',      match: 'gerome',   branch: 'Hamala',  phone: '97333219342', tg: '', email: '',
    // السبت 12AM-5AM هو تكملة وردية الجمعة (18:00-05:00) فلا يُحسب وردية مستقلة
    week: { 6: null, 0: ['17:00', '05:00'], 1: ['17:00', '05:00'], 2: ['18:00', '05:00'], 3: ['18:00', '05:00'], 4: ['18:00', '05:00'], 5: ['18:00', '05:00'] } }
];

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
// شغّلها يدوياً: بتطبع رابط الشيت الحقيقي اللي بيكتب فيه التطبيق (View ← Logs)
function whereIsMySheet() { const ss = ss_(); Logger.log(ss.getName() + ' → ' + ss.getUrl()); return ss.getUrl(); }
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
    if (b.mq) return out_(mailUpsert_(b.mq, b.win || {}));
    if (b.sch) return out_(schedUpsert_(b.sch));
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
    if (p.action === 'ping') { const ss0 = ss_(); return out_({ ok: true, n: Math.max(0, n - 1), wa: WA_MODE || '', url: ss0.getUrl(), sheet: ss0.getName(), mail: mailStat_() }); }
    if (p.action === 'remtest') { const x = waSend_(String(p.phone || ''), 'WAZZUPDOG: test message / رسالة تجربة ✅'); return out_({ ok: x.ok, note: x.note, mode: WA_MODE || 'off' }); }
    if (p.action === 'mailtest') { const to = String(p.to || MANAGER_EMAIL || Session.getEffectiveUser().getEmail() || ''); const x = mailSend_(to, 'WAZZUPDOG · test / تجربة', 'Test email from WAZZUPDOG ✅\nرسالة تجربة من WAZZUPDOG ✅'); return out_({ ok: x.ok, note: x.note, to: to }); }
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
  if (REM_SOURCE === 'static') return staticTick_();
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
    const res = waSend_(String(it.p), String(it.x), it.g || '');
    s.getRange(row, 7, 1, 3).setValues([[res.ok ? 'sent' : 'failed', new Date(), res.note || '']]);
  });
}
function setupReminders() {
  ScriptApp.getProjectTriggers().filter(t => ['remTick', 'mailTick'].indexOf(t.getHandlerFunction()) >= 0).forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('remTick').timeBased().everyMinutes(5).create();
  ScriptApp.newTrigger('mailTick').timeBased().everyMinutes(1).create();
}
/* ================= تذكيرات الإيميل للموظفين ================= */
const MAILQ = 'MailQueue';
function mailq_() {
  const ss = ss_(); let s = ss.getSheetByName(MAILQ);
  if (!s) { s = ss.insertSheet(MAILQ); s.appendRow(['Key', 'Due', 'Name', 'Type', 'Email', 'Subject', 'Status', 'Sent at', 'Note', 'JSON', 'Tries']); s.setFrozenRows(1); }
  return s;
}
function mailUpsert_(q, win) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const s = mailq_(), n = s.getLastRow();
    const rows = n > 1 ? s.getRange(2, 1, n - 1, 11).getValues() : [];
    const idx = {}; rows.forEach((r, i) => { idx[r[0]] = i; });
    const want = {}, fresh = []; let changed = 0;
    q.forEach(it => {
      want[it.k] = 1;
      const json = JSON.stringify(it), vals = [it.k, new Date(it.due), it.n, it.t, String(it.m), it.s], i = idx[it.k];
      if (i === undefined) { fresh.push(vals.concat(['', '', '', json, 0])); return; }
      const r = rows[i];
      if ((r[6] === '' || r[6] === 'cancelled') && (r[9] !== json || r[6] === 'cancelled')) {
        s.getRange(i + 2, 1, 1, 7).setValues([vals.concat([''])]); s.getRange(i + 2, 10).setValue(json); changed++;
      }
    });
    if (fresh.length) {
      const need = n + fresh.length; if (s.getMaxRows() < need) s.insertRowsAfter(s.getMaxRows(), need - s.getMaxRows());
      s.getRange(n + 1, 1, fresh.length, 11).setValues(fresh);
    }
    rows.forEach((r, i) => {
      if (r[6] !== '' || want[r[0]]) return;
      const d = new Date(r[1]).getTime();
      if (win.from && d >= win.from && d <= win.to) s.getRange(i + 2, 7).setValue('cancelled');
    });
    return { ok: true, n: q.length, added: fresh.length, changed: changed, mail: mailStat_() };
  } finally { lock.releaseLock(); }
}
function mailStat_() {
  const s = mailq_(), n = s.getLastRow(), c = { pending: 0, sent: 0, failed: 0, expired: 0, skipped: 0, cancelled: 0 }, now = Date.now(); let next = 0;
  if (n > 1) s.getRange(2, 2, n - 1, 6).getValues().forEach(r => {
    const st = String(r[5]);
    if (st === '') { c.pending++; const d = new Date(r[0]).getTime(); if (d >= now && (!next || d < next)) next = d; }
    else if (st.indexOf('skipped') === 0) c.skipped++; else if (c[st] !== undefined) c[st]++;
  });
  let quota = -1; try { quota = MailApp.getRemainingDailyQuota(); } catch (e) {}
  const tick = Number(PropertiesService.getScriptProperties().getProperty('mtick') || 0);
  const trig = ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'mailTick').length;
  return { pending: c.pending, sent: c.sent, failed: c.failed, expired: c.expired, skipped: c.skipped, next: next, tick: tick, trig: trig, quota: quota };
}
function esc_(x) { return String(x).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
function mailHtml_(subject, text) {
  const body = esc_(text).replace(/\n/g, '<br>');
  return '<div style="font-family:Arial,Tahoma,sans-serif;background:#f4f1ec;padding:18px"><div style="max-width:520px;margin:auto;background:#fff;border-radius:16px;overflow:hidden;border:1px solid #e6dfd5">'
    + '<div style="background:#1b1412;color:#f2b01e;padding:14px 18px;font-weight:800;letter-spacing:.08em">WAZZUPDOG</div>'
    + '<div style="padding:18px;color:#241914;line-height:1.9;font-size:15px">' + body + '</div>'
    + '<div style="padding:10px 18px;background:#faf7f2;color:#8a7f73;font-size:12px">' + esc_(subject) + '</div></div></div>';
}
function mailTick() {
  const lock = LockService.getScriptLock(); if (!lock.tryLock(25000)) return;
  try {
    PropertiesService.getScriptProperties().setProperty('mtick', String(Date.now()));
    const s = mailq_(), n = s.getLastRow(); if (n < 2) return;
    const rows = s.getRange(2, 1, n - 1, 11).getValues(), now = Date.now(); let recs = null;
    rows.forEach((r, i) => {
      const st = String(r[6]); if (st !== '' && st !== 'failed') return;
      const tries = Number(r[10]) || 0; if (st === 'failed' && tries >= 3) return;
      const due = new Date(r[1]).getTime(); if (due > now) return;
      const row = i + 2;
      if (now - due > 30 * 60000) { if (st === '') s.getRange(row, 7).setValue('expired'); return; }
      let it; try { it = JSON.parse(r[9]); } catch (z) { s.getRange(row, 7).setValue('bad'); return; }
      if (it.t === 'm_out' || it.t === 'm_in') {
        if (!recs) recs = recent_();
        const kind = it.t === 'm_in' ? 'in' : 'out';
        if (recs.some(x => x.e === it.e && x.d === it.d && x.k === kind)) { s.getRange(row, 7).setValue('skipped (already done)'); return; }
      }
      let res = { ok: false, note: 'no email' };
      if (it.m && it.m !== '-') res = mailSend_(String(it.m), String(it.s), String(it.x));
      if (it.g && typeof tgSend_ === 'function') { const tr = tgSend_(String(it.g), String(it.s) + '\n' + String(it.x)); res = { ok: res.ok || tr.ok, note: (res.note || '') + ' | telegram: ' + (tr.ok ? 'ok' : tr.note) }; }
      s.getRange(row, 7, 1, 3).setValues([[res.ok ? 'sent' : 'failed', new Date(), res.note || '']]); s.getRange(row, 11).setValue(tries + 1);
    });
  } finally { lock.releaseLock(); }
}
function mailSend_(to, subject, text) {
  try { MailApp.sendEmail({ to: to, subject: subject, body: text, htmlBody: mailHtml_(subject, text), name: 'WAZZUPDOG' }); return { ok: true, note: 'email -> ' + to }; }
  catch (e) { return { ok: false, note: 'email failed: ' + e }; }
}
// شغّلها مرة للتأكد من الإيميل (وتمنح صلاحية إرسال الإيميل)
function testEmail() { return mailSend_(MANAGER_EMAIL || Session.getEffectiveUser().getEmail(), 'WAZZUPDOG test', 'Test email from WAZZUPDOG ✅ / رسالة تجربة'); }
function tgSend_(user, text) {
  const r = UrlFetchApp.fetch('https://api.callmebot.com/text.php?user=' + encodeURIComponent(user) + '&text=' + encodeURIComponent(text), { muteHttpExceptions: true });
  const body = r.getContentText().replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').slice(0, 180);
  return { ok: r.getResponseCode() < 300 && !/error|not authori|failed|invalid/i.test(body), note: body };
}
function waSend_(ph, text, tg) {
  ph = String(ph).replace(/\D/g, '');
  if (!ph && WA_MODE !== 'tgbot') return { ok: false, note: 'no phone' };
  try {
    if (WA_MODE === 'tgbot') {
      const st = STAFF.filter(s => s.phone === ph)[0];
      const name = st ? st.name : ph;
      const tgU = tg || (st && st.tg) || (ph === MANAGER_PHONE ? MANAGER_TG : '');
      const mail = (st && st.email) || (ph === MANAGER_PHONE ? MANAGER_EMAIL : '');
      const subj = 'WAZZUPDOG - تذكير / Reminder';
      if (tgU) {                                   // 1) تيليجرام
        const r = tgSend_(tgU, text);
        if (r.ok || !mail) return r;
        const m = mailSend_(mail, subj, text);     // فشل تيليجرام -> إيميل الموظف
        return { ok: m.ok, note: 'Telegram failed (' + r.note + ') -> ' + m.note };
      }
      if (mail) return mailSend_(mail, subj, text); // 2) ما عنده تيليجرام -> إيميل الموظف
      const msg = '[→ ' + name + ' +' + ph + '] ' + text;   // 3) لا تيليجرام ولا إيميل -> تصلك أنت
      if (MANAGER_TG) { const r = tgSend_(MANAGER_TG, msg); if (r.ok) return r; }
      if (MANAGER_EMAIL) return mailSend_(MANAGER_EMAIL, 'WAZZUPDOG (' + name + ')', msg);
      return { ok: false, note: 'لا يوجد تيليجرام ولا إيميل للموظف، ولا MANAGER_TG / MANAGER_EMAIL' };
    }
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


/* ============ تذكيرات من جدول STAFF الثابت (REM_SOURCE='static') ============ */
function bhDate_(ms) { return Utilities.formatDate(new Date(ms), TZ, 'yyyy-MM-dd'); }
function bhDow_(ms) { return Number(Utilities.formatDate(new Date(ms), TZ, 'u')) % 7; }   // 0=الأحد
function at_(ds, hm) { return Date.parse(ds + 'T' + hm + ':00+03:00'); }
function shiftOf_(st, ds, ms) {
  const w = st.week[bhDow_(ms)]; if (!w) return null;
  const a = at_(ds, w[0]); let b = at_(ds, w[1]); if (b <= a) b += 86400000;
  return { a: a, b: b, s: w[0], e: w[1] };
}
function staticTick_() {
  const s = rem_(), n = s.getLastRow(), now = Date.now();
  const done = {}; if (n > 1) s.getRange(2, 1, n - 1, 1).getValues().forEach(r => { done[r[0]] = 1; });
  let recs = null;
  [now, now + 86400000].forEach(day => {
    const ds = bhDate_(day);
    STAFF.forEach(st => {
      const sh = shiftOf_(st, ds, day); if (!sh) return;
      const items = [['pre', sh.a - PRE_MIN * 60000, '⏰ WAZZUPDOG: ورديتك اليوم ' + sh.s + ' – ' + sh.e + ' (فرع ' + (st.branch === 'Juffair' ? 'الجفير' : 'الهملة') + '). لا تنس تسجيل الحضور في التطبيق.\nYour shift: ' + sh.s + ' – ' + sh.e + ' (' + st.branch + '). Please check in via the app.']];
      if (CHECK_IN) items.push(['in', sh.a + IN_AFTER * 60000, '⚠ WAZZUPDOG: لم يتم تسجيل حضورك لوردية ' + sh.s + '. سجّل الآن.\nYou have not checked in for your ' + sh.s + ' shift. Please check in now.']);
      if (CHECK_OUT) items.push(['out', sh.b + OUT_AFTER * 60000, '🏁 WAZZUPDOG: انتهت ورديتك ' + sh.e + '. لا تنس تسجيل الانصراف.\nYour shift ended at ' + sh.e + '. Please check out.']);
      items.forEach(it => {
        const key = ds + '|' + st.name + '|' + it[0];
        if (done[key]) return;
        const due = it[1]; if (due > now || now - due > 25 * 60000) return;
        if (it[0] === 'in' || it[0] === 'out') {
          if (!recs) recs = recent_();
          if (recs.some(x => String(x.n || '').toLowerCase().indexOf(st.match) >= 0 && x.d === ds && x.k === it[0])) { s.appendRow([key, new Date(due), st.name, it[0], st.phone, '', 'skipped (already done)', new Date(), '', '']); done[key] = 1; return; }
        }
        const res = waSend_(st.phone, it[2], st.tg);
        s.appendRow([key, new Date(due), st.name, it[0], st.phone, it[2], res.ok ? 'sent' : 'failed', new Date(), res.note || '', '']); done[key] = 1;
      });
    });
  });
}
// يرسل للمدير جدول الموظفين (شغّلها يدوياً أو بـ Trigger أسبوعي)
function sendRoster() {
  const D = ['الأحد', 'الاثنين', 'الثلاثاء', 'الأربعاء', 'الخميس', 'الجمعة', 'السبت'];
  let t = 'Employee Schedule\nManager: +' + MANAGER_PHONE + '\n';
  ['Juffair', 'Hamala'].forEach(b => {
    t += '\n== ' + b + ' ==\n';
    STAFF.filter(s => s.branch === b).forEach(s => {
      t += '• ' + s.name + ' (+' + s.phone + ')\n';
      for (let i = 0; i < 7; i++) { const w = s.week[i]; t += '   ' + D[i] + ': ' + (w ? w[0] + ' – ' + w[1] : 'إجازة') + '\n'; }
    });
  });
  const r = MANAGER_TG ? tgSend_(MANAGER_TG, t) : { ok: false };
  return r.ok ? r : mailSend_(MANAGER_EMAIL, 'WAZZUPDOG Roster', t);
}

/* ================= الجدول داخل الشيت (تبويب Schedule) ================= */
function schedUpsert_(sch) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const ss = ss_(); let s = ss.getSheetByName('Schedule'); if (!s) s = ss.insertSheet('Schedule', 0);
    s.clear();
    const rows = [sch.head].concat(sch.rows || []);
    s.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
    s.setFrozenRows(1);
    s.getRange(1, 1, 1, rows[0].length).setFontWeight('bold').setBackground('#1b1412').setFontColor('#ffffff');
    s.getRange(rows.length + 2, 1).setValue('Updated ' + Utilities.formatDate(new Date(sch.at || Date.now()), TZ, 'yyyy-MM-dd HH:mm') + ' (Bahrain)');
    s.setColumnWidths(1, rows[0].length, 110); s.setColumnWidth(3, 130); s.setColumnWidth(10, 160);
    return { ok: true, n: rows.length - 1, url: ss.getUrl(), sheet: ss.getName() };
  } finally { lock.releaseLock(); }
}
