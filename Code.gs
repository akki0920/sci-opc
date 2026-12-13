/** @OnlyCurrentDoc */
/**
 * SCI Open Peer Coaching – registration web app (calendar invite version)
 *
 * The Google Sheet this script is attached to is the database:
 *   Sessions tab      – you add sessions here (incl. the private Zoom link)
 *   Registrations tab – filled automatically; pair status is calculated for you
 *
 * Each session becomes one event on the calendar of the account that runs this script (team@).
 * Registering adds the person to that event, so they receive a calendar invite.
 * Declining the invite cancels their registration. Changes to a session (time, Zoom link)
 * are pushed to everyone's invite automatically.
 *
 * Needs the Google Calendar API service: in the Apps Script editor, Services (+) → Google Calendar API → Add.
 */

/* ================= SETTINGS ================= */
const CONFIG = {
  ORG_NAME: 'Systemic Coaching International',
  CONTACT_EMAIL: 'team@SystemicCoachingInternational.com',
  PUBLIC_PAGE_URL: 'https://opc.sciapps.ai',   // where the registration page lives
  PUBLIC_HOST: 'opc.sciapps.ai',               // human check only accepts tokens issued on this site
  CLOSE_HOURS_BEFORE: 2,     // registration closes this many hours before the session starts
  MAX_ATTEMPTS_PER_HOUR: 5,  // per email address, to stop spamming
  MAX_SESSIONS_PER_REGISTRATION: 8, // how many sessions one person can book in a single registration
  SYNC_EVERY_MINUTES: 15,    // how often the script checks for declines and pushes session changes (5, 10, 15 or 30)
  // Change this whenever you change the agreement wording in Index.html, so you know who accepted which version.
  AGREEMENT_VERSION: 'v3 (Dec 2026)',
  ICF: ['None yet', 'ACC', 'PCC', 'MCC', 'ACTC', 'Currently in ICF-accredited training'],
  EMCC: ['None yet', 'Foundation', 'Practitioner', 'Senior Practitioner', 'Master Practitioner', 'Currently in EMCC-accredited training']
};
// Bump this if you change the invite description text below, so existing invites get the new text.
const INVITE_TEXT_VERSION = 4;
/* ============================================ */

const CAL = 'primary';
const SESSIONS = 'Sessions';
const REGS = 'Registrations';
const S_HEAD = ['Session ID', 'Title', 'Start (date & time)', 'Duration (min)', 'Max participants',
                'Zoom link (private)', 'Open? (Yes/No)', 'Registered', 'Pair status',
                'Calendar event ID (automatic)', 'Invite last updated (automatic)'];
const R_HEAD = ['Reg ID', 'Registered at', 'Session ID', 'First name', 'Last name', 'Email', 'Phone', 'Country',
                'ICF credential', 'EMCC accreditation', 'Coach training', 'Agreement version', 'Signature (typed name)',
                'Status', 'Cancelled at', 'Cancelled how', 'Pair status', 'Invite reply'];
const S = { id: 0, title: 1, start: 2, dur: 3, max: 4, zoom: 5, open: 6, count: 7, pair: 8, event: 9, synced: 10 };
const R = { id: 0, ts: 1, sid: 2, first: 3, last: 4, email: 5, phone: 6, country: 7, icf: 8, emcc: 9, training: 10,
            agreement: 11, signature: 12, status: 13, cancelAt: 14, cancelHow: 15, pair: 16, reply: 17 };
const REPLY_LABEL = { needsAction: 'Awaiting reply', accepted: 'Accepted', tentative: 'Maybe', declined: 'Declined' };

/* ---------- Sheet menu & setup ---------- */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Open Peer Coaching')
    .addItem('Set up (first time only)', 'setup')
    .addItem('Update calendar invites now', 'syncAllFromMenu')
    .addItem('Resend invite to someone…', 'resendInvite')
    .addItem('Refresh pair status', 'refreshStatus')
    .addToUi();
}

function setup() {
  checkCalendarService_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(SESSIONS);
  if (!s) {
    s = ss.insertSheet(SESSIONS);
    s.appendRow(S_HEAD);
    const start = new Date();
    start.setDate(start.getDate() + 7);
    start.setHours(18, 0, 0, 0);
    s.appendRow(['OPC-001', 'Open Peer Coaching (sample)', start, 90, 40, '', 'Yes', 0, '—', '', '']);
    s.getRange('C2:C').setNumberFormat('ddd, dd mmm yyyy h:mm am/pm');
    s.getRange('K2:K').setNumberFormat('dd mmm yyyy h:mm');
  } else {
    s.getRange(1, 1, 1, S_HEAD.length).setValues([S_HEAD]);
  }
  styleHeader_(s, S_HEAD.length);

  let r = ss.getSheetByName(REGS);
  if (!r) {
    r = ss.insertSheet(REGS);
    r.appendRow(R_HEAD);
  } else {
    r.getRange(1, 1, 1, R_HEAD.length).setValues([R_HEAD]);
  }
  styleHeader_(r, R_HEAD.length);
  r.getRange('B2:B').setNumberFormat('dd mmm yyyy h:mm:ss');
  r.getRange('G2:G').setNumberFormat('@');   // phone numbers stay as text (keeps the + and leading zeros)
  r.getRange('O2:O').setNumberFormat('dd mmm yyyy h:mm');

  // Background check for declines and session changes, running as the account that runs setup.
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'syncAll')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('syncAll').timeBased().everyMinutes(CONFIG.SYNC_EVERY_MINUTES).create();

  onOpen();
  SpreadsheetApp.getActive().toast('Setup complete. Invites will be sent from ' + Session.getEffectiveUser().getEmail());
}

function styleHeader_(sh, n) {
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, n).setFontWeight('bold').setBackground('#e8f0f8');
}

function refreshStatus() {
  updatePairStatus_();
  SpreadsheetApp.getActive().toast('Pair status refreshed.');
}

function syncAllFromMenu() {
  syncAll();
  SpreadsheetApp.getActive().toast('Calendar invites are up to date.');
}

/* ---------- Web page and API ---------- */

// The page itself lives at opc.sciapps.ai. Anyone opening the Apps Script link directly is pointed there.
function doGet() {
  const url = esc_(CONFIG.PUBLIC_PAGE_URL);
  return HtmlService.createHtmlOutput(
    '<div style="font-family:Arial,sans-serif;max-width:520px;margin:60px auto;padding:0 20px;line-height:1.5">' +
    '<h2>Open Peer Coaching</h2><p>Registration is at <a href="' + url + '" target="_top">' + url + '</a>.</p></div>')
    .setTitle('Open Peer Coaching | SCI')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// The page hosted at opc.sciapps.ai talks to the script through here.
// Only these three functions can be called from outside.
const API_FUNCTIONS = {
  getPublicSessions: getPublicSessions, getFormOptions: getFormOptions, register: register,
  teamLogin: teamLogin, teamOverview: teamOverview, teamSessions: teamSessions, teamSession: teamSession   // team dashboard: password-checked below
};

function doPost(e) {
  let out;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const fn = API_FUNCTIONS.hasOwnProperty(req.fn) ? API_FUNCTIONS[req.fn] : null;
    if (!fn) throw new Error('Unknown request.');
    const args = Array.isArray(req.args) ? req.args.slice(0, 1) : [];
    out = { ok: true, result: fn.apply(null, args) };
  } catch (err) {
    out = { ok: false, error: (err && err.message) || 'Something went wrong. Please try again.' };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function getFormOptions() {
  return { icf: CONFIG.ICF, emcc: CONFIG.EMCC, countries: COUNTRIES };
}

/* ---------- Public data (counts only – no names or emails) ---------- */

function getPublicSessions() {
  const now = Date.now();
  const counts = {};
  rows_(REGS).rows.forEach(r => {
    if (r[R.status] === 'Active') counts[String(r[R.sid])] = (counts[String(r[R.sid])] || 0) + 1;
  });
  return rows_(SESSIONS).rows
    .filter(s => s[S.id] && s[S.start] instanceof Date && s[S.start].getTime() > now && isYes_(s[S.open]))
    .sort((a, b) => a[S.start] - b[S.start])
    .map(s => {
      const id = String(s[S.id]);
      const count = counts[id] || 0;
      const max = Number(s[S.max]) || 0;
      return {
        id: id, title: String(s[S.title] || 'Open Peer Coaching'), when: fmt_(s[S.start]),
        duration: Number(s[S.dur]) || null, count: count, max: max,
        full: max > 0 && count >= max, closed: !isOpen_(s, now)
      };
    });
}

/* ---------- Register ---------- */

function register(form) {
  form = form || {};
  // Honeypot: real people never fill the hidden "website" field. Bots get a fake success and nothing is saved.
  if (form.website) return { ok: true, results: [] };

  const first = clean_(form.firstName, 60);
  const last = clean_(form.lastName, 60);
  const email = clean_(form.email, 120).toLowerCase();
  const phone = clean_(form.phone, 30).replace(/\s+/g, ' ');
  const country = clean_(form.country, 80);
  const icf = clean_(form.icf, 60);
  const emcc = clean_(form.emcc, 60);
  const training = clean_(form.training, 150);
  const signature = clean_(form.signature, 120);
  let sids = Array.isArray(form.sessionIds) ? form.sessionIds : (form.sessionId ? [form.sessionId] : []);
  sids = sids.map(x => clean_(x, 40)).filter((x, i, a) => x && a.indexOf(x) === i);

  if (!sids.length) throw new Error('Choose at least one session to register for.');
  if (sids.length > CONFIG.MAX_SESSIONS_PER_REGISTRATION) {
    throw new Error('You can register for up to ' + CONFIG.MAX_SESSIONS_PER_REGISTRATION + ' sessions at a time.');
  }
  if (!first || !last) throw new Error('Add your first and last name.');
  if (!/^[^@\s=+]+@[^@\s]+\.[^@\s]{2,}$/.test(email)) throw new Error('Enter a valid email address.');
  const digits = phone.replace(/\D/g, '');
  if (!/^\+?[\d\s()\-.]+$/.test(phone) || digits.length < 7 || digits.length > 15) {
    throw new Error('Enter a valid phone number, including the country code (for example +91 98765 43210).');
  }
  if (COUNTRIES.indexOf(country) === -1) throw new Error('Choose your country.');
  // At least one of ICF or EMCC must be answered; the other may be left blank
  if (icf && CONFIG.ICF.indexOf(icf) === -1) throw new Error('Choose your ICF credential from the list.');
  if (emcc && CONFIG.EMCC.indexOf(emcc) === -1) throw new Error('Choose your EMCC accreditation from the list.');
  if (!icf && !emcc) throw new Error('Choose your ICF credential or your EMCC accreditation. Pick "None yet" if you don\'t hold one.');
  if (form.agree !== true) throw new Error('Tick the box to accept the participation agreement.');
  if (signature.length < 2) throw new Error('Type your full name as your signature.');
  verifyHuman_(form.humanToken);
  rateLimit_(email);

  const results = [];
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const regs = rows_(REGS);
    const added = [];
    sids.forEach(sid => {
      const sess = findSession_(sid);
      const res = { id: sid, title: sess ? String(sess.row[S.title]) : sid, when: sess ? fmt_(sess.row[S.start]) : '' };
      results.push(res);
      if (!sess || !isYes_(sess.row[S.open]) || !isOpen_(sess.row, Date.now())) { res.error = 'Registration has closed for this session.'; return; }
      const active = regs.rows.filter(r => String(r[R.sid]) === sid && r[R.status] === 'Active');
      if (active.some(r => String(r[R.email]).toLowerCase() === email)) { res.error = 'You are already registered for this session.'; return; }
      const max = Number(sess.row[S.max]) || 0;
      if (max && active.length >= max) { res.error = 'This session is full.'; return; }

      const row = [Utilities.getUuid(), new Date(), sid, safeCell_(first), safeCell_(last), email, safeCell_(phone), country,
                   icf, emcc, safeCell_(training), CONFIG.AGREEMENT_VERSION, safeCell_(signature),
                   'Active', '', '', '', 'Invite pending'];
      regs.sh.appendRow(row);
      regs.rows.push(row);   // keep the in-memory copy current for the next session in this loop
      res.ok = true;
      res.standby = (active.length + 1) % 2 === 1;
      added.push(sid);
    });
    if (added.length) updatePairStatus_();

    // Send the invites now. If the calendar is briefly unavailable, the scheduled check sends them later.
    added.forEach(sid => {
      try {
        syncSession_(sid, { freshEmail: email });
      } catch (err) {
        console.error('Invite for ' + sid + ' will be retried by the scheduled check: ' + err);
      }
    });
  } finally {
    lock.releaseLock();
  }
  if (!results.some(r => r.ok)) {
    throw new Error(results.length === 1 ? results[0].error : 'None of the selected sessions could be booked: ' +
      results.map(r => r.title + ' (' + r.error.replace(/\.$/, '').toLowerCase() + ')').join('; ') + '.');
  }
  return { ok: true, results: results };
}

/* ---------- Calendar sync ---------- */

// Runs on a timer (and from the menu). Pushes session changes, sends missing invites,
// and turns declined invites into cancellations.
function syncAll() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return;   // another sync or registration is running; the next run catches up
  try {
    const cutoff = Date.now() - 24 * 3600 * 1000;
    rows_(SESSIONS).rows.forEach(s => {
      if (!s[S.id] || !(s[S.start] instanceof Date) || s[S.start].getTime() < cutoff) return;
      try {
        syncSession_(String(s[S.id]), {});
      } catch (err) {
        console.error('Sync failed for ' + s[S.id] + ': ' + err);
      }
    });
  } finally {
    lock.releaseLock();
  }
}

function syncSession_(sid, opts) {
  checkCalendarService_();
  const sess = findSession_(sid);
  if (!sess) return;
  const sh = getSheet_(SESSIONS);
  const regs = rows_(REGS);

  // Latest registration row for each email in this session
  const latest = {};
  regs.rows.forEach((r, i) => {
    if (String(r[R.sid]) !== sid) return;
    const em = String(r[R.email]).toLowerCase();
    if (!latest[em] || new Date(r[R.ts]) >= new Date(regs.rows[latest[em]][R.ts])) latest[em] = i;
  });
  const anyActive = Object.keys(latest).some(em => regs.rows[latest[em]][R.status] === 'Active');

  // 1. Make sure the event exists and its details match the sheet
  let eventId = String(sess.row[S.event] || '');
  let ev = null;
  if (eventId) {
    try { ev = Calendar.Events.get(CAL, eventId); } catch (err) { ev = null; }
    if (ev && ev.status === 'cancelled') ev = null;
  }
  if (!ev) {
    if (!anyActive) return;   // create the event only once someone has registered
    ev = Calendar.Events.insert(eventBody_(sess.row), CAL, { sendUpdates: 'none' });
    eventId = ev.id;
    sh.getRange(sess.rowNum, S.event + 1).setValue(eventId);
    sh.getRange(sess.rowNum, S.synced + 1).setValue(new Date()).setNote(signature_(sess.row));
  } else if (sh.getRange(sess.rowNum, S.synced + 1).getNote() !== signature_(sess.row)) {
    // Time, title or Zoom link changed: update everyone's invite
    ev = Calendar.Events.patch(eventBody_(sess.row), CAL, eventId, { sendUpdates: 'all' });
    sh.getRange(sess.rowNum, S.synced + 1).setValue(new Date()).setNote(signature_(sess.row));
  }

  // 2. Compare guests on the event with the sheet
  let attendees = (ev.attendees || []).slice();
  const byEmail = {};
  attendees.forEach(a => { byEmail[String(a.email).toLowerCase()] = a; });

  // Someone re-registering after declining: take them off first so they get a fresh invite
  if (opts.freshEmail && byEmail[opts.freshEmail]) {
    attendees = attendees.filter(a => String(a.email).toLowerCase() !== opts.freshEmail);
    Calendar.Events.patch({ attendees: attendees }, CAL, eventId, { sendUpdates: 'none' });
    delete byEmail[opts.freshEmail];
  }

  const toAdd = [], toRemove = [];
  let sheetChanged = false;
  const now = new Date();
  const activeCount = Object.keys(latest).filter(em => regs.rows[latest[em]][R.status] === 'Active').length;
  let seats = (Number(sess.row[S.max]) || Infinity) - activeCount;

  Object.keys(latest).forEach(em => {
    const i = latest[em];
    const r = regs.rows[i];
    const rowNum = i + 2;
    const att = byEmail[em];

    if (r[R.status] === 'Active') {
      if (!att) {
        toAdd.push({ email: em, displayName: (r[R.first] + ' ' + r[R.last]).trim() });
        setCell_(regs.sh, rowNum, R.reply, 'Invite sent');
      } else if (att.responseStatus === 'declined') {
        // Declined the invite → cancel the registration (they stay on the event as "declined")
        setCell_(regs.sh, rowNum, R.status, 'Cancelled');
        setCell_(regs.sh, rowNum, R.cancelAt, now);
        setCell_(regs.sh, rowNum, R.cancelHow, 'Declined invite');
        setCell_(regs.sh, rowNum, R.reply, REPLY_LABEL.declined);
        sheetChanged = true;
      } else {
        const label = REPLY_LABEL[att.responseStatus] || att.responseStatus;
        if (r[R.reply] !== label) setCell_(regs.sh, rowNum, R.reply, label);
      }
    } else if (r[R.status] === 'Cancelled' && att) {
      if (r[R.cancelHow] === 'Declined invite' && att.responseStatus === 'accepted') {
        // Changed their mind and accepted again → re-join if there is room (back of the queue)
        if (seats > 0 && isOpen_(sess.row, Date.now())) {
          setCell_(regs.sh, rowNum, R.status, 'Active');
          setCell_(regs.sh, rowNum, R.ts, now);
          setCell_(regs.sh, rowNum, R.cancelAt, '');
          setCell_(regs.sh, rowNum, R.cancelHow, 'Re-joined by accepting invite');
          setCell_(regs.sh, rowNum, R.reply, REPLY_LABEL.accepted);
          seats--;
          sheetChanged = true;
        }
      } else if (att.responseStatus !== 'declined') {
        // Cancelled in the sheet by the team → remove from the event (they get a cancellation notice)
        toRemove.push(em);
        if (!r[R.cancelHow]) setCell_(regs.sh, rowNum, R.cancelHow, 'Cancelled by SCI team');
        if (!r[R.cancelAt]) setCell_(regs.sh, rowNum, R.cancelAt, now);
        setCell_(regs.sh, rowNum, R.reply, 'Removed from invite');
      }
    }
  });
  // Guests added by hand in Google Calendar (e.g. a facilitator) are not in the sheet and are left alone.

  if (toAdd.length || toRemove.length) {
    const next = attendees.filter(a => toRemove.indexOf(String(a.email).toLowerCase()) === -1).concat(toAdd);
    Calendar.Events.patch({ attendees: next }, CAL, eventId, { sendUpdates: 'all' });
  }
  if (sheetChanged || toRemove.length) updatePairStatus_();
}

function eventBody_(s) {
  const tz = Session.getScriptTimeZone();
  const start = s[S.start];
  const end = new Date(start.getTime() + (Number(s[S.dur]) || 90) * 60000);
  const zoom = validZoom_(s[S.zoom]);
  return {
    summary: String(s[S.title] || 'Open Peer Coaching') + ' | SCI',
    start: { dateTime: Utilities.formatDate(start, tz, "yyyy-MM-dd'T'HH:mm:ss"), timeZone: tz },
    end: { dateTime: Utilities.formatDate(end, tz, "yyyy-MM-dd'T'HH:mm:ss"), timeZone: tz },
    location: zoom || 'Zoom (link to follow)',
    description: inviteText_(zoom, String(s[S.zoom] || '')),
    guestsCanSeeOtherGuests: false,   // participants never see each other's email addresses
    guestsCanInviteOthers: false,
    guestsCanModify: false,
    reminders: { useDefault: true }
  };
}

function inviteText_(zoom, raw) {
  const lines = [];
  lines.push('Welcome to Open Peer Coaching with ' + CONFIG.ORG_NAME + '.');
  lines.push('');
  if (zoom) {
    lines.push('<b>Join on Zoom:</b> <a href="' + esc_(zoom) + '">' + esc_(zoom) + '</a>');
    // Meeting ID and passcode, for anyone whose link doesn't open
    const id = raw.match(/Meeting ID:\s*([\d ]{9,})/i);
    const pass = raw.match(/Passcode:\s*(\S+)/i);
    if (id) lines.push('<b>Meeting ID:</b> ' + esc_(id[1].trim()));
    if (pass) lines.push('<b>Passcode:</b> ' + esc_(pass[1]));
    lines.push('If the link doesn\'t open, start Zoom, choose Join, and enter the Meeting ID and Passcode.');
    lines.push('These details are for registered participants only. Please don\'t share them.');
    // Everything that was pasted into the Zoom cell, so nothing is lost
    if (raw.trim() && raw.trim() !== zoom) {
      lines.push('');
      lines.push('<b>Full Zoom details</b>');
      lines.push(linkify_(raw.trim()));
    }
  } else {
    lines.push('<b>Zoom link:</b> it will be added to this invite before the session, and your calendar will update automatically.');
  }
  lines.push('');
  lines.push('<b>Can\'t make it?</b> Peer coaching runs in pairs, so please <b>decline this invite</b> (don\'t just delete it) and, if you can, ask a fellow coach to register in your place at ' + CONFIG.PUBLIC_PAGE_URL + '. You can also write to ' + CONFIG.CONTACT_EMAIL + '.');
  lines.push('');
  lines.push('<b>Pairing:</b> peer coaching runs in pairs. If numbers are uneven on the day, the person who registered last will be excused from this session and is warmly welcome at a future one.');
  lines.push('');
  lines.push('<b>On the day</b>');
  lines.push('• Come with a real topic you\'d like to be coached on.');
  lines.push('• Each coaching conversation runs about 40 to 45 minutes, then you swap roles.');
  lines.push('• There\'s no need for a discovery conversation. <b>Start coaching straight away.</b>');
  lines.push('• Use your breakout room for peer coaching only, and note your room number in case of technical issues.');
  lines.push('• If you have technical difficulties, post in the Zoom chat or come back to the main room.');
  lines.push('• A facilitator may briefly join your room to check everything is running smoothly.');
  lines.push('• SCI doesn\'t record sessions. You may record your own session on your computer <b>only if your partner agrees</b> before you start, and must handle it in line with the ICF or EMCC Code of Ethics. What\'s shared in your session stays there.');
  lines.push('');
  lines.push('Questions or last-minute changes: ' + CONFIG.CONTACT_EMAIL);
  return lines.join('<br>');
}

function signature_(s) {
  return [INVITE_TEXT_VERSION, s[S.title], s[S.start] instanceof Date ? s[S.start].getTime() : '',
          s[S.dur], validZoom_(s[S.zoom]), String(s[S.zoom] || '').trim()].join('|');
}

// Escapes pasted text and turns its web addresses into clickable links, keeping line breaks.
function linkify_(text) {
  return esc_(text)
    .replace(/https:\/\/[^\s<>"']+/g, u => '<a href="' + u + '">' + u + '</a>')
    .replace(/\r?\n/g, '<br>');
}

/* ---------- Resend invite (menu) ---------- */

function resendInvite() {
  const ui = SpreadsheetApp.getUi();
  const a = ui.prompt('Resend invite', 'Session ID (for example OPC-001):', ui.ButtonSet.OK_CANCEL);
  if (a.getSelectedButton() !== ui.Button.OK) return;
  const b = ui.prompt('Resend invite', 'Participant\'s email address:', ui.ButtonSet.OK_CANCEL);
  if (b.getSelectedButton() !== ui.Button.OK) return;
  const sid = a.getResponseText().trim();
  const email = b.getResponseText().trim().toLowerCase();
  const reg = rows_(REGS).rows.find(r => String(r[R.sid]) === sid && String(r[R.email]).toLowerCase() === email && r[R.status] === 'Active');
  if (!reg) { ui.alert('No active registration found for ' + email + ' in ' + sid + '.'); return; }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    syncSession_(sid, { freshEmail: email });
  } finally {
    lock.releaseLock();
  }
  ui.alert('A fresh invite has been sent to ' + email + '.');
}

/* ---------- Pair status (who is excused = the last to register when numbers are odd) ---------- */

function updatePairStatus_() {
  const regs = rows_(REGS);
  const groups = {};
  regs.rows.forEach((r, i) => {
    if (r[R.status] === 'Active') {
      const k = String(r[R.sid]);
      (groups[k] = groups[k] || []).push(i);
    }
  });
  const pair = regs.rows.map(() => ['']);
  Object.keys(groups).forEach(k => {
    const idx = groups[k].sort((a, b) => new Date(regs.rows[a][R.ts]) - new Date(regs.rows[b][R.ts]));
    idx.forEach((i, pos) => {
      pair[i][0] = (idx.length % 2 === 1 && pos === idx.length - 1) ? 'To be excused if uneven (registered last)' : 'In a pair';
    });
  });
  if (pair.length) regs.sh.getRange(2, R.pair + 1, pair.length, 1).setValues(pair);

  const sess = rows_(SESSIONS);
  if (sess.rows.length) {
    const out = sess.rows.map(s => {
      const n = (groups[String(s[S.id])] || []).length;
      return [n, n === 0 ? '—' : (n % 2 ? 'Odd – 1 waiting for a partner' : 'Even – all in pairs')];
    });
    sess.sh.getRange(2, S.count + 1, out.length, 2).setValues(out);
  }
}

/* ---------- Team dashboard (opc.sciapps.ai/team) ---------- */
// Switched on once a password is saved in Project Settings → Script Properties as TEAM_PASSWORD.
// Changing that password signs everyone out straight away.

function teamLogin(req) {
  const pw = PropertiesService.getScriptProperties().getProperty('TEAM_PASSWORD');
  if (!pw) throw new Error('The team dashboard is not switched on yet.');
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('team_fails') || 0);
  if (fails >= 10) throw new Error('Too many wrong attempts. The dashboard is locked for 15 minutes.');
  const given = String((req && req.password) || '').slice(0, 200);
  if (digest_(given) !== digest_(pw)) {
    cache.put('team_fails', String(fails + 1), 900);
    Utilities.sleep(800);   // slows down guessing
    throw new Error('That password is not right.');
  }
  const token = Utilities.getUuid() + Utilities.getUuid().replace(/-/g, '');
  cache.put('team_tok_' + token, digest_(pw).slice(0, 24), 8 * 3600);
  return { token: token, hours: 8 };
}

function checkTeam_(req) {
  const token = String((req && req.token) || '');
  const pw = PropertiesService.getScriptProperties().getProperty('TEAM_PASSWORD');
  if (!pw || !/^[0-9a-f-]{60,80}$/i.test(token)) throw new Error('SESSION_EXPIRED');
  const saved = CacheService.getScriptCache().get('team_tok_' + token);
  if (!saved || saved !== digest_(pw).slice(0, 24)) throw new Error('SESSION_EXPIRED');
}

function digest_(text) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(text), Utilities.Charset.UTF_8));
}

// Everything the dashboard needs when it opens, in one call and one read of the sheet:
// all sessions with their numbers, plus full details for every upcoming session.
function teamOverview(req) {
  checkTeam_(req);
  const sess = rows_(SESSIONS).rows;
  const regs = rows_(REGS).rows;
  const list = sessionList_(sess, regs);
  const details = {};
  list.filter(x => !x.past).forEach(x => { details[x.id] = sessionDetail_(x.id, sess, regs); });
  return { sessions: list, details: details };
}

// All sessions with their numbers: upcoming first (soonest first), then past (latest first)
function teamSessions(req) {
  checkTeam_(req);
  return sessionList_(rows_(SESSIONS).rows, rows_(REGS).rows);
}

// One session's full details (used for past sessions, which aren't sent up front)
function teamSession(req) {
  checkTeam_(req);
  const sid = clean_(req && req.sid, 40);
  const d = sessionDetail_(sid, rows_(SESSIONS).rows, rows_(REGS).rows);
  if (!d) throw new Error('Session not found.');
  return d;
}

function sessionList_(sessRows, regRows) {
  const now = Date.now();
  const stats = {};
  regRows.forEach(r => {
    const k = String(r[R.sid]);
    const st = stats[k] = stats[k] || { active: 0, cancelled: 0 };
    if (r[R.status] === 'Active') st.active++; else if (r[R.status] === 'Cancelled') st.cancelled++;
  });
  const list = sessRows.filter(s => s[S.id] && s[S.start] instanceof Date).map(s => {
    const id = String(s[S.id]);
    const st = stats[id] || { active: 0, cancelled: 0 };
    const end = s[S.start].getTime() + (Number(s[S.dur]) || 90) * 60000;
    return { id: id, title: String(s[S.title] || id), when: fmt_(s[S.start]), start: s[S.start].getTime(),
             past: end < now, open: isYes_(s[S.open]), max: Number(s[S.max]) || 0,
             active: st.active, cancelled: st.cancelled, zoom: !!validZoom_(s[S.zoom]) };
  });
  const upcoming = list.filter(x => !x.past).sort((a, b) => a.start - b.start);
  const past = list.filter(x => x.past).sort((a, b) => b.start - a.start);
  return upcoming.concat(past);
}

// Everyone who registered for one session, in the order they registered
function sessionDetail_(sid, sessRows, regRows) {
  const s = sessRows.find(x => String(x[S.id]) === String(sid));
  if (!s) return null;
  const tz = Session.getScriptTimeZone();
  const f = d => d instanceof Date ? Utilities.formatDate(d, tz, 'd MMM yyyy, h:mm a') : String(d || '');
  const people = regRows
    .filter(r => String(r[R.sid]) === String(sid))
    .sort((a, b) => new Date(a[R.ts]) - new Date(b[R.ts]))
    .map(r => ({
      registered: f(r[R.ts]), first: String(r[R.first]), last: String(r[R.last]), email: String(r[R.email]),
      phone: String(r[R.phone]), country: String(r[R.country]), icf: String(r[R.icf]), emcc: String(r[R.emcc]),
      training: String(r[R.training]), status: String(r[R.status]), cancelled: f(r[R.cancelAt]),
      cancelHow: String(r[R.cancelHow]), pair: String(r[R.pair]), reply: String(r[R.reply])
    }));
  return { id: String(sid), title: String(s[S.title] || sid), when: fmt_(s[S.start]),
           duration: Number(s[S.dur]) || 90, max: Number(s[S.max]) || 0,
           zoom: !!validZoom_(s[S.zoom]), people: people };
}

/* ---------- Human check (Cloudflare Turnstile) ---------- */

// Switched on once the secret key is saved in Project Settings → Script Properties as TURNSTILE_SECRET.
function verifyHuman_(token) {
  const secret = PropertiesService.getScriptProperties().getProperty('TURNSTILE_SECRET');
  if (!secret) return;
  if (!token) throw new Error('Please complete the "Verify you are human" check, then try again.');
  const res = UrlFetchApp.fetch('https://challenges.cloudflare.com/turnstile/v0/siteverify', {
    method: 'post',
    payload: { secret: secret, response: String(token).slice(0, 2048) },
    muteHttpExceptions: true
  });
  let j = {};
  try { j = JSON.parse(res.getContentText()); } catch (err) { j = {}; }
  if (!j.success) throw new Error('We couldn\'t confirm you\'re human. Refresh the page and try again.');
  const testing = /^1x0+AA$/.test(secret) || /^2x0+AA$/.test(secret);   // Cloudflare's test keys
  if (!testing && CONFIG.PUBLIC_HOST && j.hostname && j.hostname !== CONFIG.PUBLIC_HOST) {
    throw new Error('Please register at ' + CONFIG.PUBLIC_PAGE_URL + '.');
  }
}

/* ---------- Helpers ---------- */

function checkCalendarService_() {
  if (typeof Calendar === 'undefined') {
    throw new Error('Turn on the Google Calendar API: in the Apps Script editor, click Services (+), choose Google Calendar API, then Add.');
  }
}

function getSheet_(name) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh) throw new Error('The "' + name + '" tab is missing. Run "Set up" first.');
  return sh;
}

function rows_(name) {
  const sh = getSheet_(name);
  const last = sh.getLastRow();
  const width = name === SESSIONS ? S_HEAD.length : R_HEAD.length;
  const rows = last < 2 ? [] : sh.getRange(2, 1, last - 1, width).getValues();
  if (name === SESSIONS && rows.length) {
    // The Zoom cell may be a link chip or a hyperlink showing a title: use the web address behind it.
    const rich = sh.getRange(2, S.zoom + 1, rows.length, 1).getRichTextValues();
    rows.forEach((r, i) => {
      const rt = rich[i][0];
      if (!rt) return;
      let url = rt.getLinkUrl();
      if (!url) {
        const run = rt.getRuns().find(x => x.getLinkUrl());
        url = run ? run.getLinkUrl() : '';
      }
      if (url && !validZoom_(r[S.zoom])) r[S.zoom] = url;
    });
  }
  return { sh: sh, rows: rows };
}

function findSession_(sid) {
  const rows = rows_(SESSIONS).rows;
  const i = rows.findIndex(s => String(s[S.id]) === String(sid));
  return i === -1 ? null : { row: rows[i], rowNum: i + 2 };
}

function setCell_(sh, rowNum, col, value) { sh.getRange(rowNum, col + 1).setValue(value); }

function isYes_(v) { return String(v).trim().toLowerCase() === 'yes'; }

function isOpen_(s, now) {
  return s[S.start] instanceof Date &&
    now < s[S.start].getTime() - CONFIG.CLOSE_HOURS_BEFORE * 3600 * 1000;
}

function rateLimit_(email) {
  const cache = CacheService.getScriptCache();
  const key = 'rl_' + Utilities.base64EncodeWebSafe(email).slice(0, 200);
  const n = Number(cache.get(key) || 0);
  if (n >= CONFIG.MAX_ATTEMPTS_PER_HOUR) throw new Error('Too many attempts. Please try again later.');
  cache.put(key, String(n + 1), 3600);
}

function clean_(v, max) {
  return String(v == null ? '' : v).replace(/[\u0000-\u001f\u007f]/g, ' ').trim().slice(0, max);
}

// Stops text like "=IMPORTXML(...)" being treated as a formula in the sheet
function safeCell_(v) { return /^[=+\-@]/.test(v) ? "'" + v : v; }

// Finds the Zoom web address in the cell, even if extra invitation text was pasted around it.
function validZoom_(v) {
  const text = String(v || '');
  let m = text.match(/https:\/\/[^\s<>"']*zoom\.us\/[^\s<>"']+/i) || text.match(/https:\/\/[^\s<>"']+/i);
  if (m) return m[0].replace(/[).,;]+$/, '');
  m = text.match(/(?:^|\s)((?:[\w-]+\.)*zoom\.us\/[^\s<>"']+)/i);   // link pasted without https://
  return m ? 'https://' + m[1].replace(/[).,;]+$/, '') : '';
}

function fmt_(d) {
  const tz = Session.getScriptTimeZone();
  const label = (tz === 'Asia/Kolkata' || tz === 'Asia/Calcutta') ? 'IST' : tz;
  return Utilities.formatDate(new Date(d), tz, "EEE, d MMM yyyy, h:mm a") + ' ' + label;
}

function esc_(v) {
  return String(v == null ? '' : v).replace(/&/g, '&amp;').replace(/</g, '&lt;')
    .replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

/* Country list shown on the form */
const COUNTRIES = ["Afghanistan", "Albania", "Algeria", "American Samoa", "Andorra", "Angola", "Anguilla", "Antarctica", "Antigua and Barbuda", "Argentina", "Armenia", "Aruba", "Australia", "Austria", "Azerbaijan", "Bahamas", "Bahrain", "Bangladesh", "Barbados", "Belarus", "Belgium", "Belize", "Benin", "Bermuda", "Bhutan", "Bolivia", "Bonaire, Sint Eustatius and Saba", "Bosnia and Herzegovina", "Botswana", "Bouvet Island", "Brazil", "British Indian Ocean Territory", "British Virgin Islands", "Brunei Darussalam", "Bulgaria", "Burkina Faso", "Burundi", "Cabo Verde", "Cambodia", "Cameroon", "Canada", "Cayman Islands", "Central African Republic", "Chad", "Chile", "China", "Christmas Island", "Cocos (Keeling) Islands", "Colombia", "Comoros", "Congo", "Cook Islands", "Costa Rica", "Croatia", "Cuba", "Curaçao", "Cyprus", "Czech Republic", "Côte d'Ivoire", "Democratic Republic of the Congo", "Denmark", "Djibouti", "Dominica", "Dominican Republic", "Ecuador", "Egypt", "El Salvador", "Equatorial Guinea", "Eritrea", "Estonia", "Eswatini", "Ethiopia", "Falkland Islands (Malvinas)", "Faroe Islands", "Fiji", "Finland", "France", "French Guiana", "French Polynesia", "French Southern Territories", "Gabon", "Gambia", "Georgia", "Germany", "Ghana", "Gibraltar", "Greece", "Greenland", "Grenada", "Guadeloupe", "Guam", "Guatemala", "Guernsey", "Guinea", "Guinea-Bissau", "Guyana", "Haiti", "Heard Island and McDonald Islands", "Honduras", "Hong Kong", "Hungary", "Iceland", "India", "Indonesia", "Iran", "Iraq", "Ireland", "Isle of Man", "Israel", "Italy", "Jamaica", "Japan", "Jersey", "Jordan", "Kazakhstan", "Kenya", "Kiribati", "Kuwait", "Kyrgyzstan", "Laos", "Latvia", "Lebanon", "Lesotho", "Liberia", "Libya", "Liechtenstein", "Lithuania", "Luxembourg", "Macao", "Madagascar", "Malawi", "Malaysia", "Maldives", "Mali", "Malta", "Marshall Islands", "Martinique", "Mauritania", "Mauritius", "Mayotte", "Mexico", "Micronesia", "Moldova", "Monaco", "Mongolia", "Montenegro", "Montserrat", "Morocco", "Mozambique", "Myanmar", "Namibia", "Nauru", "Nepal", "Netherlands", "New Caledonia", "New Zealand", "Nicaragua", "Niger", "Nigeria", "Niue", "Norfolk Island", "North Korea", "North Macedonia", "Northern Mariana Islands", "Norway", "Oman", "Pakistan", "Palau", "Palestine", "Panama", "Papua New Guinea", "Paraguay", "Peru", "Philippines", "Pitcairn", "Poland", "Portugal", "Puerto Rico", "Qatar", "Romania", "Russia", "Rwanda", "Réunion", "Saint Barthélemy", "Saint Helena, Ascension and Tristan da Cunha", "Saint Kitts and Nevis", "Saint Lucia", "Saint Martin (French part)", "Saint Pierre and Miquelon", "Saint Vincent and the Grenadines", "Samoa", "San Marino", "Sao Tome and Principe", "Saudi Arabia", "Senegal", "Serbia", "Seychelles", "Sierra Leone", "Singapore", "Sint Maarten (Dutch part)", "Slovakia", "Slovenia", "Solomon Islands", "Somalia", "South Africa", "South Georgia and the South Sandwich Islands", "South Korea", "South Sudan", "Spain", "Sri Lanka", "Sudan", "Suriname", "Svalbard and Jan Mayen", "Sweden", "Switzerland", "Syria", "Taiwan", "Tajikistan", "Tanzania", "Thailand", "Timor-Leste", "Togo", "Tokelau", "Tonga", "Trinidad and Tobago", "Tunisia", "Turkey", "Turkmenistan", "Turks and Caicos Islands", "Tuvalu", "US Virgin Islands", "Uganda", "Ukraine", "United Arab Emirates", "United Kingdom", "United States", "United States Minor Outlying Islands", "Uruguay", "Uzbekistan", "Vanuatu", "Vatican City", "Venezuela", "Vietnam", "Wallis and Futuna", "Western Sahara", "Yemen", "Zambia", "Zimbabwe", "Åland Islands"];
