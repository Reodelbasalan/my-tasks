/**
 * My Tasks — backend (Google Apps Script)
 * Stores accounts + tasks in a Google Sheet and emails reminders when tasks are due.
 * Setup: run setup() once, then Deploy > Web app (Execute as: Me, Access: Anyone).
 */
const TZ = 'Asia/Manila';
const APP_URL = 'https://reodelbasalan.github.io/my-tasks/';
const MAX_USERS = 50;
const MAX_TASKS_CHARS = 45000;
const COL = { email: 1, pass: 2, token: 3, tasks: 4, emailed: 5, created: 6, updated: 7 };

function props_() { return PropertiesService.getScriptProperties(); }

function sheet_() {
  const p = props_();
  let id = p.getProperty('SHEET_ID'), ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create('My Tasks DB');
    p.setProperty('SHEET_ID', ss.getId());
    const sh = ss.getSheets()[0];
    sh.setName('Users');
    sh.appendRow(['email', 'passHash', 'token', 'tasks', 'emailed', 'created', 'updated']);
    sh.setFrozenRows(1);
  }
  return ss.getSheetByName('Users');
}

function salt_() {
  const p = props_();
  let s = p.getProperty('SALT');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('SALT', s); }
  return s;
}

function hash_(clientHash) {
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt_() + '|' + clientHash, Utilities.Charset.UTF_8);
  return b.map(x => ('0' + (x & 255).toString(16)).slice(-2)).join('');
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function rows_(sh) { return sh.getLastRow() < 2 ? [] : sh.getRange(2, 1, sh.getLastRow() - 1, 7).getValues(); }
function findBy_(sh, col, val) {
  const r = rows_(sh);
  for (let i = 0; i < r.length; i++) if (r[i][col - 1] && r[i][col - 1] === val) return { row: i + 2, data: r[i] };
  return null;
}

function validEmail_(e) { return typeof e === 'string' && /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(e) && e.length < 120; }
function validHash_(h) { return typeof h === 'string' && /^[a-f0-9]{64}$/.test(h); }

function doGet() { return out_({ ok: true, app: 'my-tasks' }); }

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'Bad request' }); }
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const sh = sheet_();
    const a = body.action;

    if (a === 'register' || a === 'login') {
      const email = String(body.email || '').trim().toLowerCase();
      if (!validEmail_(email)) return out_({ ok: false, error: 'Please enter a valid email' });
      if (!validHash_(body.ph)) return out_({ ok: false, error: 'Bad request' });
      const found = findBy_(sh, COL.email, email);
      if (a === 'register') {
        if (found) return out_({ ok: false, error: 'This email already has an account. Log in instead.' });
        if (sh.getLastRow() - 1 >= MAX_USERS) return out_({ ok: false, error: 'Sign-ups are closed' });
        const token = Utilities.getUuid();
        const now = new Date();
        sh.appendRow([email, hash_(body.ph), token, '[]', '{}', now, now]);
        try { welcome_(email); } catch (err) {}
        return out_({ ok: true, token: token, email: email, tasks: [] });
      }
      if (!found || found.data[COL.pass - 1] !== hash_(body.ph)) return out_({ ok: false, error: 'Wrong email or password' });
      return out_({ ok: true, token: found.data[COL.token - 1], email: email, tasks: parse_(found.data[COL.tasks - 1], []) });
    }

    const token = String(body.token || '');
    const u = token ? findBy_(sh, COL.token, token) : null;
    if (!u) return out_({ ok: false, error: 'AUTH' });

    if (a === 'load') return out_({ ok: true, tasks: parse_(u.data[COL.tasks - 1], []) });

    if (a === 'save') {
      if (!Array.isArray(body.tasks)) return out_({ ok: false, error: 'Bad request' });
      const s = JSON.stringify(body.tasks);
      if (s.length > MAX_TASKS_CHARS) return out_({ ok: false, error: 'Too many tasks — delete some completed ones' });
      sh.getRange(u.row, COL.tasks).setValue(s);
      sh.getRange(u.row, COL.updated).setValue(new Date());
      return out_({ ok: true });
    }
    return out_({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return out_({ ok: false, error: 'Server busy, try again' });
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function parse_(s, d) { try { const v = JSON.parse(s); return v == null ? d : v; } catch (e) { return d; } }
function esc_(s) { return String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }

function shell_(title, inner) {
  return '<div style="font-family:Arial,sans-serif;max-width:480px;margin:auto;background:#F3F6FC;padding:24px">' +
    '<div style="background:linear-gradient(135deg,#1E3A8A,#2563EB);color:#fff;border-radius:16px 16px 0 0;padding:20px 22px;font-size:20px;font-weight:bold">' + title + '</div>' +
    '<div style="background:#fff;border-radius:0 0 16px 16px;padding:22px;color:#0F172A;font-size:15px;line-height:1.5">' + inner +
    '<p style="margin-top:22px"><a href="' + APP_URL + '" style="background:#2563EB;color:#fff;padding:12px 20px;border-radius:10px;text-decoration:none;font-weight:bold">Open My Tasks</a></p></div></div>';
}

function welcome_(email) {
  MailApp.sendEmail({
    to: email, name: 'My Tasks', subject: '💙 Welcome to My Tasks',
    htmlBody: shell_('Welcome to My Tasks 💙', '<p>Your account is ready.</p><p>Whenever you add a task with a <b>reminder time</b>, we\'ll email you here when it\'s due. Turn on Gmail notifications on your phone so you never miss one.</p>')
  });
}

/** Runs every 5 minutes: emails tasks that are due. */
function checkReminders() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return;
  try {
    const sh = sheet_(), r = rows_(sh), now = new Date();
    const PL = { high: '🔴 High', med: '🟡 Medium', low: '🟢 Low' };
    for (let i = 0; i < r.length; i++) {
      const email = r[i][COL.email - 1];
      if (!email) continue;
      const tasks = parse_(r[i][COL.tasks - 1], []);
      const sent = parse_(r[i][COL.emailed - 1], {});
      let changed = false;
      for (const t of tasks) {
        if (!t || t.done || !t.date || !t.time || !t.title) continue;
        if (!/^\d{4}-\d{2}-\d{2}$/.test(t.date) || !/^\d{2}:\d{2}$/.test(t.time)) continue;
        const key = t.id + '|' + t.date + '|' + t.time;
        if (sent[key]) continue;
        const due = Utilities.parseDate(t.date + ' ' + t.time, TZ, 'yyyy-MM-dd HH:mm');
        const diff = now - due;
        if (diff < 0 || diff > 12 * 3600e3) continue;
        if (MailApp.getRemainingDailyQuota() < 1) return;
        const when = Utilities.formatDate(due, TZ, "EEE, MMM d 'at' h:mm a");
        MailApp.sendEmail({
          to: email, name: 'My Tasks', subject: '⏰ Reminder: ' + t.title,
          htmlBody: shell_('⏰ Reminder', '<p style="font-size:18px;font-weight:bold;margin:0 0 8px">' + esc_(t.title) + '</p>' +
            '<p style="color:#64748B;margin:0">' + when + (PL[t.pri] ? ' · ' + PL[t.pri] : '') + '</p>' +
            (t.notes ? '<p style="margin-top:12px;white-space:pre-wrap">' + esc_(t.notes) + '</p>' : ''))
        });
        sent[key] = now.getTime();
        changed = true;
      }
      // forget keys older than 3 days
      for (const k in sent) if (now.getTime() - sent[k] > 3 * 864e5) { delete sent[k]; changed = true; }
      if (changed) sh.getRange(i + 2, COL.emailed).setValue(JSON.stringify(sent));
    }
  } finally { lock.releaseLock(); }
}

/** Run once from the editor: creates the Sheet and the 5-minute trigger. */
function setup() {
  sheet_(); salt_();
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'checkReminders') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('checkReminders').timeBased().everyMinutes(5).create();
  Logger.log('Setup done. Sheet: ' + props_().getProperty('SHEET_ID') + ' | Email quota left: ' + MailApp.getRemainingDailyQuota());
}
