// ════════════════════════════════════════════════════════════════════════════
//  DOVETAIL JOB PORTAL — Google Apps Script backend  v3
//  Deploy: Deploy → Manage deployments → edit (pencil) → New version → Deploy
//          (the web address stays the same)
//
//  WHO CAN ASK FOR WHAT
//    Staff      — every action needs the token that login() gives for a PIN
//    Customer   — a private link code AND that link's PIN: that one job, nothing else
//    Contractor — a private link code: that contractor's own bookings only
//
//  SCRIPT PROPERTIES (Project Settings → Script Properties)
//    PASSCODE         Tom's PIN     — exactly 6 digits
//    PASSCODE_FRASER  Fraser's PIN  — exactly 6 digits
//    ALERT_EMAILS     Who gets email alerts, separated by commas (optional).
//                     After setting it, run setUpAlerts once BEFORE deploying.
//    RESTORE_DATE     Only for restoreBackup — see BACKUPS at the bottom.
//    The rest are created and managed by this script.
//    Changing a PIN signs that person out everywhere.
//
//  This file is in a public repository: never put PINs, phone numbers or
//  customer details in it.
// ════════════════════════════════════════════════════════════════════════════

const SPREADSHEET_ID = '1H40bB1iTibRGz5ZyxLvypPiXd8B7une83Pz87qt0R6E';
const TZ = 'Europe/London';
const SESSION_HOURS = 12;
const CLIENT_DAYS = 30;          // a customer's device is remembered this long after their PIN
const KEYCODE_DAYS_BEFORE = 3;   // contractors see a key code this many days before they start
const BACKUP_KEEP_DAYS = 30;
const PORTAL_URL = 'https://fraserdovetail-cmyk.github.io/dovetail-jobs/';
const MAX_ALERTS_PER_DAY = 40;

// Starting phone numbers, used once if none are stored yet. Blank in GitHub.
const SEED_PHONES = {};

function getSpreadsheet() { return SpreadsheetApp.openById(SPREADSHEET_ID); }
function props() { return PropertiesService.getScriptProperties(); }
function todayStr() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }

// ─── ENTRY POINTS ────────────────────────────────────────────────────────────

const PUBLIC_ACTIONS = {
  login:          function(b) { return login(b.passcode, b.device); },
  clientView:     function(b) { return clientView(b.link, b.access); },
  clientLogin:    function(b) { return clientLogin(b.link, b.pin); },
  clientDone:     function(b) { return clientDone(b.link, b.access, b.id, b.done); },
  clientApprove:  function(b) { return clientApprove(b.link, b.access, b.extraId, b.value); },
  contractorView: function(b) { return contractorView(b.link); },
  contractorReply: function(b) { return contractorReply(b.link, b.id, b.start, b.end, b.reply, b.note); }
};

const STAFF_ACTIONS = {
  getJobs:         function(b) { return { jobs: getJobs(), backupError: props().getProperty('backup_error') || '' }; },
  patchJob:        function(b) { return write(function() { return patchJob(b.id, b.fields, b.base, b.isNew); }); },
  deleteJob:       function(b) { return write(function() { return deleteJob(b.id); }); },
  getSchedule:     function(b) { return { entries: readSchedule() }; },
  syncSchedule:    function(b) { return write(function() { return syncSchedule(b.upserts, b.deletes); }); },
  getContractors:  function(b) { return getContractors(); },
  saveContractors: function(b) { return write(function() { return saveContractors(b); }); },
  getLink:         function(b) { return withLock(function() { return getLink(b.type, b.key, false); }); },
  resetLink:       function(b) { return withLock(function() { return getLink(b.type, b.key, true); }); }
};

function doGet() { return reply({ ok: true }); }

function doPost(e) {
  let body;
  try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); }
  catch (err) { return reply({ error: 'Bad request' }); }
  const action = String(body.action || '');
  try {
    if (Object.prototype.hasOwnProperty.call(PUBLIC_ACTIONS, action)) return reply(PUBLIC_ACTIONS[action](body));
    if (!sessionUser(body.token)) return reply({ error: 'Please sign in', auth: true });
    if (Object.prototype.hasOwnProperty.call(STAFF_ACTIONS, action)) return reply(STAFF_ACTIONS[action](body));
    return reply({ error: 'Unknown action' });
  } catch (err) {
    Logger.log(action + ' error: ' + err + '\n' + (err && err.stack));
    // Never pass a failure off as "no data": the portal must know it failed
    return reply({ error: Object.prototype.hasOwnProperty.call(PUBLIC_ACTIONS, action) ? 'Something went wrong — please try again' : String(err) });
  }
}

function reply(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// One writer at a time, so two people saving together can't overwrite each other
function withLock(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try { const r = fn(); SpreadsheetApp.flush(); return r; }
  finally { lock.releaseLock(); }
}
function write(fn) { return withLock(function() { dailyBackup(); return fn(); }); }

// ════════════════════════════════════════════════════════════════════════════
//  LOGIN
// ════════════════════════════════════════════════════════════════════════════

function secret() {
  let s = props().getProperty('SESSION_SECRET');
  if (!s) {
    s = Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid();
    props().setProperty('SESSION_SECRET', s);
  }
  return s;
}
function sign(text) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(text, secret()));
}
function sameText(a, b) {
  a = String(a); b = String(b);
  if (a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}
function pinFor(user) {
  return (props().getProperty(user === 'fraser' ? 'PASSCODE_FRASER' : 'PASSCODE') || '').trim();
}

function makeToken(user) {
  const body = user + '.' + (Date.now() + SESSION_HOURS * 3600000) + '.' + Utilities.getUuid();
  return body + '.' + sign('session|' + body + '|' + pinFor(user));
}
function sessionUser(token) {
  const p = String(token || '').split('.');
  if (p.length !== 4 || (p[0] !== 'tom' && p[0] !== 'fraser')) return null;
  if (!(Number(p[1]) > Date.now()) || !pinFor(p[0])) return null;
  const body = p.slice(0, 3).join('.');
  return sameText(p[3], sign('session|' + body + '|' + pinFor(p[0]))) ? p[0] : null;
}

// Five wrong PINs locks sign-in for 15 minutes. A phone or laptop that has
// signed in before has its own count, so a stranger guessing can't lock you out.
function login(entered, device) {
  return withLock(function() {
    const tom = pinFor('tom'), fraser = pinFor('fraser');
    if (!/^\d{6}$/.test(tom) || (fraser && !/^\d{6}$/.test(fraser))) {
      return { error: 'PINs must be 6 digits — update them in Script Properties' };
    }
    const d = String(device || '').split('.');
    const known = d.length === 2 && sameText(d[1], sign('device|' + d[0]));
    const key = known ? 'fail_' + d[0] : 'fail_new';
    let f = JSON.parse(props().getProperty(key) || '{"n":0,"until":0}');
    if (f.until > Date.now()) {
      return { error: 'Too many wrong PINs — try again in ' + Math.ceil((f.until - Date.now()) / 60000) + ' min' };
    }
    entered = String(entered || '').trim();
    const user = sameText(entered, tom) ? 'tom' : (fraser && sameText(entered, fraser) ? 'fraser' : null);
    if (!user) {
      f = { n: f.n + 1, until: 0 };
      if (f.n >= 5) f = { n: 0, until: Date.now() + 15 * 60000 };
      props().setProperty(key, JSON.stringify(f));
      return { valid: false };
    }
    // Only a known device clears its count: otherwise nothing would be gained
    // by it, and the shared count simply expires with its lock.
    if (known) props().deleteProperty(key);
    let deviceToken = device;
    if (!known) { const id = Utilities.getUuid(); deviceToken = id + '.' + sign('device|' + id); }
    return { valid: true, user: user, token: makeToken(user), device: deviceToken };
  });
}

// Lost a phone? Run this from the editor: every device must enter a PIN again.
function signOutEverywhere() { props().deleteProperty('SESSION_SECRET'); }

// ════════════════════════════════════════════════════════════════════════════
//  JOBS
//  To add a field: add it to JOB_COLS and jobPayload() in index.html, then
//  redeploy. The sheet column is added on the next save.
// ════════════════════════════════════════════════════════════════════════════

const JOB_COLS = [
  'id', 'ref', 'name', 'client', 'phone', 'email', 'address', 'value',
  'startDate', 'startTime', 'prestartDate', 'prestartTime', 'durationNum', 'durationUnit',
  'notes', 'stage', 'declined', 'created', 'updated', 'gcalAdded', 'depositReceived',
  'activityLog', 'siteLog', 'promptHistory', 'bom', 'bomFilename', 'extras', 'paymentLinks',
  'keyCode', 'contractorNotes', 'clientNotes', 'bomDropboxUrl', 'whatsappLink'
];
// Stored as plain text, so Sheets can't drop a leading 0 or run text as a formula
const TEXT_COLS = ['id', 'ref', 'name', 'client', 'phone', 'email', 'address', 'startTime', 'prestartTime',
  'notes', 'activityLog', 'siteLog', 'promptHistory', 'bom', 'bomFilename', 'extras', 'paymentLinks',
  'keyCode', 'contractorNotes', 'clientNotes', 'bomDropboxUrl', 'whatsappLink'];
// Lists merged item by item, with what identifies an item
const LIST_COLS = { activityLog: 'ts', siteLog: 'ts', extras: 'id', clientNotes: 'id' };

function getJobsSheet() {
  const ss = getSpreadsheet();
  const named = ss.getSheetByName('Jobs') || ss.getSheetByName('jobs');
  if (named && named.getLastRow() > 1) return named;
  return ss.getSheetByName('Sheet1') || ss.getSheets().find(function(s) { return s.getLastRow() > 1; }) || ss.getSheets()[0];
}

function squash(v) { return String(v).trim().toLowerCase().replace(/\s+/g, ''); }

// Column names in the portal's own spelling, e.g. 'Start Date' → 'startDate'
function jobHeaders(sheet, addMissing) {
  const lastCol = sheet.getLastColumn();
  const raw = lastCol > 0 ? sheet.getRange(1, 1, 1, lastCol).getValues()[0] : [];
  const heads = raw.map(function(h) {
    const k = squash(h);
    return JOB_COLS.find(function(c) { return c.toLowerCase() === k; }) || k;
  });
  if (addMissing) {
    JOB_COLS.forEach(function(c) {
      if (heads.indexOf(c) < 0) { heads.push(c); sheet.getRange(1, heads.length).setValue(c); }
    });
  }
  return heads;
}

function cellText(col, v) {
  if (v === null || v === undefined) return '';
  if (v instanceof Date) {
    if (isNaN(v.getTime())) return '';
    return /Time$/.test(col) ? Utilities.formatDate(v, getSpreadsheet().getSpreadsheetTimeZone(), 'HH:mm')
                             : Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  }
  if (col === 'phone' && typeof v === 'number' && String(v).length === 10) return '0' + v; // 0 dropped by Sheets
  return String(v);
}

function getJobs() {
  const sheet = getJobsSheet();
  if (sheet.getLastRow() < 2) return [];
  const heads = jobHeaders(sheet, false);
  if (heads.indexOf('id') < 0) throw new Error('Jobs sheet has no "id" column');
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, heads.length).getValues().map(function(row) {
    const job = {};
    JOB_COLS.forEach(function(c) { job[c] = ''; });
    heads.forEach(function(h, i) { if (h) job[h] = cellText(h, row[i]); });
    return job;
  }).filter(function(j) { return j.id.trim(); });
}

function jobRow(sheet, heads, id) {
  const last = sheet.getLastRow();
  if (last < 2) return -1;
  const ids = sheet.getRange(2, heads.indexOf('id') + 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]).trim() === String(id).trim()) return i + 2;
  return -1;
}

function parseList(v) {
  if (!v) return [];
  const list = typeof v === 'string' ? JSON.parse(v) : v;
  return Array.isArray(list) ? list : [];
}

// Apply what one device changed (from → to) to the list as it is now, keeping
// anything added by someone else in the meantime.
function mergeList(now, from, to, key) {
  const id = function(x) { return String(x[key]); };
  const text = JSON.stringify;
  const before = {}, after = {};
  from.forEach(function(x) { before[id(x)] = text(x); });
  to.forEach(function(x) { after[id(x)] = x; });
  const out = now.filter(function(x) { return !(id(x) in before) || (id(x) in after); }).map(function(x) {
    const a = after[id(x)];
    return a && text(a) !== before[id(x)] ? a : x;
  });
  const have = {};
  out.forEach(function(x) { have[id(x)] = 1; });
  to.forEach(function(x) { if (!have[id(x)] && !(id(x) in before)) out.push(x); });
  return out;
}

// Saves only the fields that changed. For lists, `base` is the list as that
// device last saw it, so messages and approvals that arrived since are kept.
function patchJob(id, fields, base, isNew) {
  if (!id || !fields) throw new Error('Missing job details');
  const sheet = getJobsSheet();
  const heads = jobHeaders(sheet, true);
  let row = jobRow(sheet, heads, id);
  if (row < 0 && !isNew) return { success: true, missing: true }; // deleted elsewhere
  base = base || {};

  const changes = {};
  Object.keys(fields).forEach(function(c) { if (c !== 'id' && JOB_COLS.indexOf(c) > -1) changes[c] = fields[c]; });

  if (row < 0) {
    row = sheet.getLastRow() + 1;
    changes.id = id;
  } else {
    Object.keys(LIST_COLS).forEach(function(c) {
      if (!(c in changes)) return;
      const now = parseList(String(sheet.getRange(row, heads.indexOf(c) + 1).getValue() || ''));
      const merged = mergeList(now, parseList(base[c]), parseList(changes[c]), LIST_COLS[c]);
      if (c === 'extras') {
        merged.forEach(function(x) {
          const was = now.find(function(n) { return String(n.id) === String(x.id); });
          if (was && was.customerApprovedAt && (was.customerApprovedAt > (x.customerApprovedAt || 0))) {
            x.customerApprovedAt = was.customerApprovedAt;
            x.approvedValue = was.approvedValue;
          }
        });
      }
      changes[c] = JSON.stringify(merged);
    });
  }
  setCells(sheet, heads, row, changes);
  return { success: true };
}

function setCells(sheet, heads, row, changes) {
  // Check sizes first so a save is all or nothing
  Object.keys(changes).forEach(function(c) {
    if (String(changes[c]).length > 49000) throw new Error('"' + c + '" is too long to save');
  });
  Object.keys(changes).forEach(function(c) {
    const cell = sheet.getRange(row, heads.indexOf(c) + 1);
    if (TEXT_COLS.indexOf(c) > -1) cell.setNumberFormat('@');
    const v = changes[c];
    cell.setValue(v === null || v === undefined ? '' : v);
  });
}

function deleteJob(id) {
  if (!id) throw new Error('Missing id');
  const sheet = getJobsSheet();
  const row = jobRow(sheet, jobHeaders(sheet, false), id);
  if (row > 0) sheet.deleteRow(row);
  removeLinks('client', id);
  return { success: true };
}

// ════════════════════════════════════════════════════════════════════════════
//  SCHEDULE — A1 = "SCHEDULE_V2"; from row 2: A = ISO week, B = JSON entries.
//  A busy week is split over several rows to stay under the cell size limit.
// ════════════════════════════════════════════════════════════════════════════

function getTab(name) {
  const ss = getSpreadsheet();
  return ss.getSheetByName(name) || ss.insertSheet(name, ss.getSheets().length);
}

function isoWeekKey(dateStr) {
  if (!dateStr) return 'unscheduled';
  const d = new Date(dateStr + 'T12:00:00Z');
  if (isNaN(d.getTime())) return 'unscheduled';
  d.setUTCDate(d.getUTCDate() + 4 - (d.getUTCDay() || 7));
  const yearStart = new Date(Date.UTC(d.getUTCFullYear(), 0, 1));
  const week = Math.ceil(((d - yearStart) / 86400000 + 1) / 7);
  return d.getUTCFullYear() + '-W' + String(week).padStart(2, '0');
}

// Stops with an error if anything can't be read, so a damaged row is never
// mistaken for an empty calendar and then saved over.
function readSchedule() {
  const sheet = getTab('Schedule');
  const a1 = String(sheet.getRange(1, 1).getValue() || '').trim();
  if (!a1) {
    if (sheet.getLastRow() > 1) throw new Error('Schedule sheet is damaged (A1 is empty)');
    return [];
  }
  let entries = [];
  if (a1 !== 'SCHEDULE_V2') {
    entries = JSON.parse(a1); // oldest format: everything in A1
  } else if (sheet.getLastRow() > 1) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues().forEach(function(row) {
      const json = String(row[1] || '').trim();
      if (!json) return;
      try { entries = entries.concat(JSON.parse(json)); }
      catch (e) { throw new Error('Schedule sheet is damaged (week ' + row[0] + ')'); }
    });
  }
  if (!Array.isArray(entries)) throw new Error('Schedule sheet is damaged');
  return entries;
}

function writeSchedule(entries) {
  const sheet = getTab('Schedule');
  const weeks = {};
  entries.forEach(function(e) { const k = isoWeekKey(e.start); (weeks[k] = weeks[k] || []).push(e); });
  const rows = [['SCHEDULE_V2', '']];
  Object.keys(weeks).sort().forEach(function(k) {
    let chunk = [], size = 2;
    weeks[k].forEach(function(e) {
      const n = JSON.stringify(e).length + 1;
      if (chunk.length && size + n > 45000) { rows.push([k, JSON.stringify(chunk)]); chunk = []; size = 2; }
      chunk.push(e); size += n;
    });
    rows.push([k, JSON.stringify(chunk)]);
  });
  while (rows.length < sheet.getLastRow()) rows.push(['', '']); // blank out old rows in the same write
  sheet.getRange(1, 1, rows.length, 2).setValues(rows);
}

// Only the contractor writes their reply, so an older copy of the booking can't
// undo it. Moving the booking to other dates or another person clears it.
const REPLY_FIELDS = ['reply', 'replyAt', 'replyNote'];
function keepReply(was, now) {
  const seen = now.replyAt === was.replyAt;
  REPLY_FIELDS.forEach(function(k) { delete now[k]; });
  if (!was.replyAt) return;
  const moved = was.col !== now.col || was.start !== now.start || (was.end || was.start) !== (now.end || now.start);
  if (moved) { if (was.reply === 'yes') now.confirmed = false; return; }
  REPLY_FIELDS.forEach(function(k) { if (was[k] !== undefined) now[k] = was[k]; });
  if (!seen) now.confirmed = was.confirmed;
}

// Takes only what changed on that device and returns the full, current schedule
function syncSchedule(upserts, deletes) {
  upserts = Array.isArray(upserts) ? upserts : [];
  deletes = Array.isArray(deletes) ? deletes : [];
  const change = {}, gone = {};
  upserts.forEach(function(e) { if (e && e.id && !e.isPlaceholder) change[e.id] = e; });
  deletes.forEach(function(id) { gone[id] = 1; });
  const seen = {}, out = [];
  readSchedule().forEach(function(e) {
    if (e.isPlaceholder || gone[e.id]) {
      if (!change[e.id]) return;
    }
    if (change[e.id]) {
      // Only the client ticks their actions, so an older copy can't untick one
      if (e.clientDoneAt) change[e.id].clientDoneAt = e.clientDoneAt; else delete change[e.id].clientDoneAt;
      keepReply(e, change[e.id]);
      if (!seen[e.id]) out.push(change[e.id]);
      seen[e.id] = 1;
    } else out.push(e);
  });
  Object.keys(change).forEach(function(id) { if (!seen[id]) out.push(change[id]); });
  writeSchedule(out);
  return { entries: out };
}

// ════════════════════════════════════════════════════════════════════════════
//  CONTRACTORS — sheet 'Contractors': A2 = added contractors,
//  A3 = names and phone numbers for the built-in ones
// ════════════════════════════════════════════════════════════════════════════

function getContractors() {
  const sheet = getTab('Contractors');
  const list = String(sheet.getRange(2, 1).getValue() || '').trim();
  const names = String(sheet.getRange(3, 1).getValue() || '').trim();
  const extra = names ? JSON.parse(names) : { labels: {}, phones: SEED_PHONES };
  return { contractors: list ? JSON.parse(list) : [], labels: extra.labels || {}, phones: extra.phones || {}, stored: !!names };
}

function saveContractors(b) {
  if (!Array.isArray(b.contractors)) throw new Error('Missing contractors');
  const sheet = getTab('Contractors');
  sheet.getRange(1, 1, 3, 1).setValues([
    ['contractors_json'], [JSON.stringify(b.contractors)],
    [JSON.stringify({ labels: b.labels || {}, phones: b.phones || {} })]
  ]);
  return { success: true };
}

// ════════════════════════════════════════════════════════════════════════════
//  PRIVATE LINKS — sheet 'Links': type | key | code | created | pin (customers)
//  To switch a link off, delete its row, or use "New link" in the portal.
// ════════════════════════════════════════════════════════════════════════════

const NOT_CONTRACTORS = ['notes', 'client-actions', 'invoices', 'todo', 'coupon', 'colorder'];

function linkRows() {
  const sheet = getTab('Links');
  return sheet.getLastRow() < 2 ? [] : sheet.getRange(2, 1, sheet.getLastRow() - 1, 5).getValues();
}
function removeLinks(type, key) {
  const rows = linkRows(), sheet = getTab('Links');
  for (let i = rows.length - 1; i >= 0; i--) {
    if (rows[i][0] === type && String(rows[i][1]) === String(key)) {
      sheet.deleteRow(i + 2);
      props().deleteProperty('cfail_' + rows[i][2]);
    }
  }
}
function getLink(type, key, fresh) {
  if ((type !== 'client' && type !== 'contractor') || !key) throw new Error('Unknown link');
  if (type === 'client' && !getJobs().some(function(j) { return j.id === key; })) throw new Error('Save the job first');
  if (type === 'contractor' && NOT_CONTRACTORS.indexOf(key) > -1) throw new Error('Unknown contractor');
  const sheet = getTab('Links'), rows = linkRows();
  const at = rows.findIndex(function(r) { return r[0] === type && String(r[1]) === String(key); });
  if (at > -1 && !fresh) {
    let pin = String(rows[at][4] || '');
    if (type === 'client' && !pin) { // link made before PINs were added
      pin = newPin();
      sheet.getRange(at + 2, 5).setNumberFormat('@').setValue(pin);
    }
    return { code: String(rows[at][2]), pin: pin };
  }
  removeLinks(type, key);
  sheet.getRange(1, 1, 1, 5).setValues([['type', 'key', 'code', 'created', 'pin']]);
  // Starts with a letter so Sheets always keeps it as text
  const code = 'k' + Utilities.getUuid().replace(/-/g, '');
  const pin = type === 'client' ? newPin() : '';
  const range = sheet.getRange(sheet.getLastRow() + 1, 1, 1, 5);
  range.setNumberFormat('@');
  range.setValues([[type, key, code, todayStr(), pin]]);
  return { code: code, pin: pin };
}
function newPin() {
  // 6 digits from a secure random id
  return String(parseInt(Utilities.getUuid().replace(/-/g, '').slice(0, 8), 16) % 1000000).padStart(6, '0');
}
function linkPin(code) {
  const r = linkRows().find(function(x) { return x[0] === 'client' && sameText(x[2], code); });
  return r ? String(r[4] || '') : '';
}
function linkKey(type, code) {
  code = String(code || '');
  if (!/^k[0-9a-f]{32}$/.test(code)) return null;
  const r = linkRows().find(function(x) { return x[0] === type && sameText(x[2], code); });
  return r ? String(r[1]) : null;
}
const BAD_LINK = { error: 'This link is no longer active', badLink: true };

// ─── Customer ───

function clientAccess(code, pin, expires) {
  return expires + '.' + sign('client|' + code + '|' + pin + '|' + expires);
}

// Five wrong PINs locks that one link for 15 minutes
function clientLogin(code, entered) {
  return withLock(function() {
    if (!linkKey('client', code)) return BAD_LINK;
    const key = 'cfail_' + code, pin = linkPin(code);
    const f = JSON.parse(props().getProperty(key) || '{"n":0,"until":0}');
    if (f.until > Date.now()) {
      return { error: 'Too many wrong PINs. Please try again in ' + Math.ceil((f.until - Date.now()) / 60000) + ' minutes, or contact Dovetail.' };
    }
    if (!pin || !sameText(String(entered || '').trim(), pin)) {
      const n = f.n + 1;
      props().setProperty(key, JSON.stringify(n >= 5 ? { n: 0, until: Date.now() + 15 * 60000 } : { n: n, until: 0 }));
      return { error: 'That PIN isn\'t right. Please check it and try again.' };
    }
    props().deleteProperty(key);
    return { access: clientAccess(code, pin, Date.now() + CLIENT_DAYS * 86400000) };
  });
}

// The job for a link whose PIN has been entered; otherwise { fail: reply }
function clientJob(code, access) {
  const id = linkKey('client', code);
  if (!id) return { fail: BAD_LINK };
  const expires = Number(String(access || '').split('.')[0]), pin = linkPin(code);
  if (!pin || !(expires > Date.now()) || !sameText(access, clientAccess(code, pin, expires))) {
    return { fail: { error: 'Please refresh the page and enter your PIN again', needPin: true } };
  }
  const job = getJobs().find(function(j) { return j.id === id; });
  return job ? { job: job } : { fail: BAD_LINK };
}

function clientView(code, access) {
  const who = clientJob(code, access), job = who.job;
  if (!job) return who.fail;
  const mine = readSchedule().filter(function(e) { return e.jobId === job.id && !e.isPlaceholder && e.start; });
  const c = getContractors();
  const work = mine.filter(function(e) { return NOT_CONTRACTORS.indexOf(e.col) < 0; });
  const used = {};
  work.forEach(function(e) { used[e.col] = 1; });
  const labels = {};
  Object.keys(c.labels).forEach(function(k) { if (used[k]) labels[k] = c.labels[k]; });
  let pay = null;
  if (job.paymentLinks) {
    const p = JSON.parse(job.paymentLinks) || {};
    pay = { mode: p.mode, links: p.links, invoiceDates: p.invoiceDates, extraLinks: p.extraLinks,
            extraDates: p.extraDates, paid: p.paid || [], extraPaid: p.extraPaid || [] };
    if (job.depositReceived === 'true' || Number(job.stage) >= 5) pay.paid[0] = true; // stage 5 = Deposit paid
  }
  return {
    job: { name: job.name, client: job.client, address: job.address, value: job.value, stage: Number(job.stage) || 0,
           whatsapp: /^https:\/\/chat\.whatsapp\.com\/[\w\/-]+(\?[\w=&%.-]*)?$/.test(job.whatsappLink) ? job.whatsappLink : '' },
    // Tile text is shown to the customer as the outline of the work planned.
    // Private notes belong in Notes/Orders, which is never sent.
    entries: work.map(function(e) { return { col: e.col, start: e.start, end: e.end || e.start, confirmed: !!e.confirmed, text: e.text || '' }; }),
    custom: c.contractors.filter(function(x) { return used[x.id]; })
      .map(function(x) { return { id: x.id, label: x.label, bg: x.bg, text: x.text }; }),
    labels: labels,
    extras: parseList(job.extras).map(function(x) {
      return { id: x.id, desc: x.desc || x.description || '', value: x.value || '', ts: x.ts || 0,
               agreed: x.status === 'approved' || x.status === 'invoiced',
               customerApprovedAt: x.customerApprovedAt || 0, approvedValue: x.approvedValue };
    }),
    paymentLinks: pay,
    clientActions: mine.filter(function(e) { return e.col === 'client-actions' && e.text; })
      .map(function(e) { return { id: e.id, text: e.text, start: e.start, end: e.end || e.start, doneAt: e.clientDoneAt || 0 }; })
      .sort(function(a, b) { return a.start < b.start ? -1 : 1; }),
    generated: todayStr()
  };
}

// The client ticks (or unticks) something on their "Action required" list
function clientDone(code, access, id, done) {
  const first = clientJob(code, access);
  if (first.fail) return first.fail;
  let item = null;
  const result = write(function() {
    const who = clientJob(code, access);
    if (!who.job) return who.fail;
    const entries = readSchedule();
    const e = entries.find(function(x) { return x.id === id && x.jobId === who.job.id && x.col === 'client-actions'; });
    if (!e) return { error: 'That item has been removed. Please refresh the page.' };
    if (done) e.clientDoneAt = Date.now(); else delete e.clientDoneAt;
    writeSchedule(entries);
    item = e;
    return { success: true, doneAt: e.clientDoneAt || 0 };
  });
  if (item && done) alertStaff('client marked something done', [first.job.name + ' (' + first.job.client + ')', item.text]);
  return result;
}

function clientApprove(code, access, extraId, value) {
  const first = clientJob(code, access);
  if (first.fail) return first.fail;
  let item = null;
  const result = write(function() {
    const who = clientJob(code, access), job = who.job;
    if (!job) return who.fail;
    const extras = parseList(job.extras);
    const x = extras.find(function(e) { return String(e.id) === String(extraId); });
    if (!x) return { error: 'That extra has been removed — please refresh the page' };
    // They must be approving the price that is on file now
    if (String(x.value || '') !== String(value || '')) return { error: 'The price has changed — please refresh the page' };
    x.customerApprovedAt = Date.now();
    x.approvedValue = x.value || '';
    if (!x.status || x.status === 'pending') x.status = 'approved';
    saveField(job.id, 'extras', extras);
    item = x;
    return { success: true, ts: x.customerApprovedAt };
  });
  if (item) alertStaff('client approved an extra', [first.job.name + ' (' + first.job.client + ')', (item.desc || 'Extra') + (item.value ? ': £' + item.value : ' (price to be agreed)')]);
  return result;
}

function saveField(id, col, list) {
  const sheet = getJobsSheet(), heads = jobHeaders(sheet, true), c = {};
  c[col] = JSON.stringify(list);
  setCells(sheet, heads, jobRow(sheet, heads, id), c);
}

// ─── Contractor ───

function addDays(ds, n) {
  const d = new Date(ds + 'T12:00:00Z');
  d.setUTCDate(d.getUTCDate() + n);
  return d.toISOString().slice(0, 10);
}

function contractorView(code) {
  const key = linkKey('contractor', code);
  if (!key) return BAD_LINK;
  const c = getContractors();
  const custom = c.contractors.find(function(x) { return x.id === key; });
  if (key.indexOf('custom_') === 0 && !custom) return BAD_LINK; // contractor removed
  const today = todayStr(), from = addDays(today, -14);
  const jobs = {};
  getJobs().forEach(function(j) { jobs[j.id] = j; });
  return {
    id: key,
    name: custom ? custom.label : (c.labels[key] || ''),
    entries: readSchedule().filter(function(e) {
      return e.col === key && !e.isPlaceholder && e.start && (e.end || e.start) >= from;
    }).sort(function(a, b) { return a.start < b.start ? -1 : a.start > b.start ? 1 : 0; }).map(function(e) {
      const j = e.jobId ? jobs[e.jobId] : null, end = e.end || e.start;
      const out = e.reply === 'no' && !e.confirmed; // said they can't make it
      const now = !out && today >= addDays(e.start, -KEYCODE_DAYS_BEFORE) && today <= end;
      return {
        id: e.id, start: e.start, end: end, text: e.text || '', confirmed: !!e.confirmed, reply: e.reply || '',
        job: j ? { name: j.name, address: j.address, notes: j.contractorNotes,
                   keyCode: now ? j.keyCode : '', keyLater: !!j.keyCode && !now && !out && today < e.start } : null
      };
    })
  };
}

// "I can make it" / "I can't". They must be answering the dates on file now.
function contractorReply(code, id, start, end, reply, note) {
  const key = linkKey('contractor', code);
  if (!key) return BAD_LINK;
  if (reply !== 'yes' && reply !== 'no') return { error: 'Please choose an answer' };
  let done = null;
  const result = write(function() {
    const entries = readSchedule();
    const e = entries.find(function(x) { return x.id === id && x.col === key && !x.isPlaceholder; });
    if (!e || e.start !== start || (e.end || e.start) !== end) return { error: 'These dates have changed. Please refresh the page.' };
    if (end < todayStr()) return { error: 'This booking has finished.' };
    e.reply = reply;
    e.replyAt = Date.now();
    e.replyNote = reply === 'no' ? String(note || '').trim().slice(0, 300) : '';
    e.confirmed = reply === 'yes';
    writeSchedule(entries);
    done = e;
    return { success: true, confirmed: e.confirmed, reply: e.reply };
  });
  if (done && reply === 'no') {
    const c = getContractors(), custom = c.contractors.find(function(x) { return x.id === key; });
    const job = getJobs().find(function(j) { return j.id === done.jobId; });
    alertStaff((custom ? custom.label : c.labels[key] || CONTRACTOR_NAMES[key] || key.charAt(0).toUpperCase() + key.slice(1)) + " can't make it",
      [(job ? job.name + ' (' + job.client + ')' : ''), 'Dates: ' + start + (end !== start ? ' to ' + end : ''), done.text ? 'Work: ' + done.text : '',
       done.replyNote ? 'They said: ' + done.replyNote : '']);
  }
  return result;
}
const CONTRACTOR_NAMES = { barnetts: 'Plumbing', sec: 'Electrician', kbc: 'Bricklayer', roofer: 'Roofer', painter: 'Painter', flooring: 'Flooring' };

// ════════════════════════════════════════════════════════════════════════════
//  EMAIL ALERTS
// ════════════════════════════════════════════════════════════════════════════

function alertEmails() {
  return (props().getProperty('ALERT_EMAILS') || '').split(',').map(function(x) { return x.trim(); })
    .filter(function(x) { return /^[^@\s]+@[^@\s]+$/.test(x); }).join(',');
}

// Never lets an email problem spoil what the client or contractor just did
function alertStaff(title, lines) {
  try {
    const to = alertEmails();
    if (!to) return;
    const today = todayStr(), sent = JSON.parse(props().getProperty('alerts_sent') || '{}');
    const n = sent.day === today ? sent.n : 0;
    if (n >= MAX_ALERTS_PER_DAY) return;
    props().setProperty('alerts_sent', JSON.stringify({ day: today, n: n + 1 }));
    MailApp.sendEmail(to, 'Dovetail portal: ' + title, title + '\n\n' + lines.filter(Boolean).join('\n') + '\n\nOpen the portal: ' + PORTAL_URL);
  } catch (err) { Logger.log('Alert not sent: ' + err); }
}

// Run once from the editor after setting ALERT_EMAILS. Google asks for
// permission to send email; do this BEFORE deploying a new version.
function setUpAlerts() {
  const to = alertEmails();
  if (!to) throw new Error('First add ALERT_EMAILS in Project Settings → Script Properties');
  MailApp.sendEmail(to, 'Dovetail portal: alerts are on', 'You will get an email when a client approves an extra or marks something done, and when a contractor can\'t make it.');
  Logger.log('Test email sent to ' + to);
}

// ════════════════════════════════════════════════════════════════════════════
//  BACKUPS — before the first change each day, copies the data tabs into a
//  separate private spreadsheet called "Dovetail portal backups".
// ════════════════════════════════════════════════════════════════════════════

function dailyBackup() {
  const today = todayStr();
  if (props().getProperty('backup_date') === today) return;
  try {
    runBackup(today);
    props().setProperty('backup_date', today);
    props().deleteProperty('backup_error');
  } catch (err) {
    // Don't stop work being saved; the portal shows a warning instead
    Logger.log('Backup failed: ' + err);
    props().setProperty('backup_error', String(err).slice(0, 300));
  }
}

function runBackup(today) {
  let id = props().getProperty('backup_sheet'), book = null;
  if (id) { try { book = SpreadsheetApp.openById(id); } catch (e) { book = null; } }
  if (!book) {
    book = SpreadsheetApp.create('Dovetail portal backups');
    props().setProperty('backup_sheet', book.getId());
  }
  const ss = getSpreadsheet();
  [getJobsSheet(), ss.getSheetByName('Schedule'), ss.getSheetByName('Contractors')].forEach(function(tab) {
    if (!tab) return;
    const name = tab.getName() + ' ' + today, old = book.getSheetByName(name);
    if (old) return;
    tab.copyTo(book).setName(name);
  });
  const oldest = addDays(today, -BACKUP_KEEP_DAYS);
  book.getSheets().forEach(function(s) {
    const m = /(\d{4}-\d{2}-\d{2})$/.exec(s.getName());
    if ((!m || m[1] < oldest) && book.getSheets().length > 1) book.deleteSheet(s);
  });
}

// Puts the portal back to how it was at the start of a given day.
//  1. Add a Script Property RESTORE_DATE, e.g. 2026-12-27
//  2. Run restoreBackup from the editor
// Today's data is copied to the backup spreadsheet first, so it can be undone.
function restoreBackup() {
  const date = (props().getProperty('RESTORE_DATE') || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('First add RESTORE_DATE in Script Properties, like 2026-12-27');
  withLock(function() {
    const book = SpreadsheetApp.openById(props().getProperty('backup_sheet')), ss = getSpreadsheet();
    const tabs = [getJobsSheet(), ss.getSheetByName('Schedule'), ss.getSheetByName('Contractors')].filter(Boolean);
    const pairs = tabs.map(function(tab) { return { tab: tab, from: book.getSheetByName(tab.getName() + ' ' + date) }; });
    const missing = pairs.filter(function(x) { return !x.from; });
    if (missing.length) throw new Error('No backup for ' + date + ' of: ' + missing.map(function(x) { return x.tab.getName(); }).join(', '));
    const stamp = Utilities.formatDate(new Date(), TZ, 'HH.mm.ss');
    pairs.forEach(function(x) { x.tab.copyTo(book).setName(x.tab.getName() + ' before restore ' + stamp + ' ' + todayStr()); });
    pairs.forEach(function(x) {
      const rows = Math.max(x.from.getLastRow(), 1), cols = Math.max(x.from.getLastColumn(), 1), src = x.from.getRange(1, 1, rows, cols);
      const values = src.getValues(), formats = src.getNumberFormats();
      x.tab.clearContents();
      const dest = x.tab.getRange(1, 1, rows, cols);
      dest.setNumberFormats(formats);
      dest.setValues(values);
    });
  });
  props().deleteProperty('RESTORE_DATE'); // so it can't be run twice by accident
  Logger.log('Restored ' + date + ': ' + getJobs().length + ' jobs, ' + readSchedule().length + ' bookings. Refresh the portal on every device.');
}
