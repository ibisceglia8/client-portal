/**
 * Bisceglia Performance & Wellness: client portal backend (Google Apps Script).
 *
 * This script lives inside one Google Sheet in Izzy's Drive (the "Client App" sheet).
 * It runs as Izzy, so it can read each client's program sheet, and it keeps every
 * client's logged sets in this sheet's "Logs" tab. Program sheets are only ever read.
 *
 * Setup steps are in clients/SETUP.md in the website repository.
 */

// ---- Settings ----
// Fill these in once and run "setup": they are then remembered, so pasting a newer version of
// this script later never loses them (blank lines here mean "use the remembered value").
var IZZY_PHONE = '';          // e.g. '+15185551234'. Powers the "Text Izzy" button.
var COACH_NAME = 'Izzy';
var COACH_EMAIL = '';         // your own email. Signing in with it opens the coach view: every client's notes and plan.
var EMAIL_REPLIES = true;     // email a client when you reply to their workout note
// -------------------

var APP_URL = 'https://app.izzybisceglia.com/';

// The settings above, or the copy remembered by setup.
function cfg_(name) {
  var v = { IZZY_PHONE: IZZY_PHONE, COACH_NAME: COACH_NAME, COACH_EMAIL: COACH_EMAIL }[name];
  if (v) return v;
  return PropertiesService.getScriptProperties().getProperty('cfg:' + name) || (name === 'COACH_NAME' ? 'Izzy' : '');
}

var SESSION_DAYS = 120;       // how long a client stays signed in on a device
var CODE_MINUTES = 10;        // how long an emailed sign-in code works

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Client App')
    .addItem('Set up tabs', 'setup')
    .addItem('Test a client sheet', 'testClient')
    .addItem('Send reminders now (test)', 'sendReminders')
    .addToUi();
}

var LOG_HEADERS = ['Saved at', 'Client email', 'Workout date', 'Week', 'Day', 'Exercise', 'Set', 'Weight', 'Unit', 'Reps', 'Note', 'Key',
                   'Effort (1-5)', 'Energy (1-5)', 'Swaps', 'Coach reply', 'Replied at'];
var LOG_COLS = LOG_HEADERS.length;

/**
 * Creates the Clients, Logs, Swaps and Reminders tabs if they are missing, remembers the settings
 * at the top, and turns on the hourly reminder check. Safe to run again anytime.
 */
function setup() {
  var props = PropertiesService.getScriptProperties();
  ['IZZY_PHONE', 'COACH_NAME', 'COACH_EMAIL'].forEach(function (k) {
    var v = { IZZY_PHONE: IZZY_PHONE, COACH_NAME: COACH_NAME, COACH_EMAIL: COACH_EMAIL }[k];
    if (v) props.setProperty('cfg:' + k, v);
  });
  var ss = SpreadsheetApp.getActive();
  var c = ss.getSheetByName('Clients') || ss.insertSheet('Clients');
  if (c.getLastRow() === 0) {
    c.appendRow(['Name', 'Email', 'Program sheet link', 'Active (Y/N)']);
    c.setFrozenRows(1);
    c.getRange('A1:D1').setFontWeight('bold');
  }
  var l = ss.getSheetByName('Logs') || ss.insertSheet('Logs');
  if (l.getLastRow() === 0) { l.appendRow(LOG_HEADERS); l.setFrozenRows(1); }
  if (l.getMaxColumns() < LOG_COLS) l.insertColumnsAfter(l.getMaxColumns(), LOG_COLS - l.getMaxColumns());
  l.getRange(1, 1, 1, LOG_COLS).setValues([LOG_HEADERS]).setFontWeight('bold');
  var w = ss.getSheetByName('Swaps');
  if (!w) {
    w = ss.insertSheet('Swaps');
    w.appendRow(['Exercise (as written in the plan)', 'Swap with', 'Demo link (optional)', 'Coaching note (optional)', 'Only for this client email (blank = everyone)']);
    w.setFrozenRows(1); w.getRange('A1:E1').setFontWeight('bold'); w.setColumnWidths(1, 5, 220);
  }
  var r = ss.getSheetByName('Reminders');
  if (!r) {
    r = ss.insertSheet('Reminders');
    r.appendRow(['Client email', 'On (Y/N)', 'Days', 'Hour (0-23)', 'Time zone', 'Last sent']);
    r.setFrozenRows(1); r.getRange('A1:F1').setFontWeight('bold');
  }
  var has = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'sendReminders'; });
  if (!has) ScriptApp.newTrigger('sendReminders').timeBased().everyHours(1).create();
}

/** Checks that every client row's sheet can be read. Results show in the Executions log. */
function testClient() {
  clientRows_().forEach(function (c) {
    try {
      var p = readProgram_(c.sheetId);
      Logger.log(c.email + ': ' + p.weeks.length + ' weeks, ' + p.extras.length + ' extra tabs');
    } catch (e) {
      Logger.log(c.email + ': ERROR ' + e);
    }
  });
}

// ---------- web entry point ----------

function doPost(e) {
  var out;
  try {
    var req = JSON.parse(e.postData.contents);
    out = route_(req);
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return ContentService.createTextOutput(JSON.stringify({ ok: true, service: 'client-portal' }))
    .setMimeType(ContentService.MimeType.JSON);
}

function route_(req) {
  switch (req.action) {
    case 'requestCode': return requestCode_(req.email);
    case 'verifyCode': return verifyCode_(req.email, req.code);
    case 'signOut': return signOut_(req.token);
  }
  var who = session_(req.token);
  if (!who) return { ok: false, error: 'signed_out' };
  if (who.coach) {
    // Coach view: Izzy picks a client and sees exactly what that client sees.
    if (req.action === 'clients' || (req.action === 'program' && !req.client))
      return { ok: true, isCoach: true, name: cfg_('COACH_NAME'), clients: clientRows_().map(function (c) { return { name: c.name, email: c.email }; }) };
    if (req.action === 'saveDay' || req.action === 'setReminder') return { ok: false, error: 'coach view' };  // only the client does these
    if (req.action === 'reply') return reply_(req);
    if (req.action === 'boot') return boot_(who, req.client);
    who = findClient_(req.client);
    if (!who) return { ok: false, error: 'no client' };
  }
  switch (req.action) {
    case 'boot': return boot_(who);
    case 'program': return clientData_(who, false, false);
    case 'setReminder': return setReminder_(who.email, req);
    case 'logs': return { ok: true, logs: readLogs_(who.email) };
    case 'saveDay': return saveDay_(who.email, req);
    case 'saveCell': return saveCell_(who, req);
    case 'addRecord': return addRecord_(who, req);
  }
  return { ok: false, error: 'unknown action' };
}

// ---------- what the app needs to open, in one request ----------

function clientData_(who, quick, withLogs) {
  var pr = program_(who.sheetId, quick);
  var out = { ok: true, name: who.name, coach: cfg_('COACH_NAME'), phone: cfg_('IZZY_PHONE'), program: pr.program, cached: pr.cached,
              swaps: swapsFor_(who.email), reminder: reminderFor_(who.email),
              features: { swaps: true, ratings: true, replies: true, reminders: true } };
  if (withLogs) out.logs = readLogs_(who.email);
  return out;
}

// A client gets their plan and logs. The coach gets the client list plus one client's plan and logs.
function boot_(who, clientEmail) {
  if (!who.coach) return clientData_(who, true, true);
  var list = clientRows_();
  var out = { ok: true, isCoach: true, name: cfg_('COACH_NAME'), clients: list.map(function (c) { return { name: c.name, email: c.email }; }) };
  var first = (clientEmail && findClient_(clientEmail)) || list[0];
  if (first) {
    try { var d = clientData_(first, true, true); d.email = first.email; out.first = d; } catch (e) {}
  }
  return out;
}

// ---------- speed: each plan is kept ready in the script's cache ----------
// Reading a program sheet takes Google a few seconds. A copy is kept for up to 6 hours, refreshed
// every time the sheet is read and every hour by the reminder check. The app shows the copy at once
// and then reads the sheet again, so your edits still show the next time the app is opened.

function planCacheGet_(sheetId) {
  try {
    var cache = CacheService.getScriptCache(), n = Number(cache.get('pc:' + sheetId));
    if (!n) return null;
    var keys = []; for (var i = 0; i < n; i++) keys.push('pc:' + sheetId + ':' + i);
    var parts = cache.getAll(keys), b64 = '';
    for (i = 0; i < n; i++) { if (!parts[keys[i]]) return null; b64 += parts[keys[i]]; }
    var blob = Utilities.newBlob(Utilities.base64Decode(b64), 'application/x-gzip');
    return JSON.parse(Utilities.ungzip(blob).getDataAsString());
  } catch (e) { return null; }
}

function planCachePut_(sheetId, program) {
  try {
    var gz = Utilities.gzip(Utilities.newBlob(JSON.stringify(program), 'application/json'));
    var b64 = Utilities.base64Encode(gz.getBytes()), size = 90000, map = {}, n = Math.ceil(b64.length / size);
    for (var i = 0; i < n; i++) map['pc:' + sheetId + ':' + i] = b64.substr(i * size, size);
    map['pc:' + sheetId] = String(n);
    CacheService.getScriptCache().putAll(map, 21600);
  } catch (e) {}
}

function program_(sheetId, quick) {
  if (quick) { var hit = planCacheGet_(sheetId); if (hit) return { program: hit, cached: true }; }
  var p = readProgram_(sheetId);
  planCachePut_(sheetId, p);
  return { program: p, cached: false };
}

/** Refreshes every active client's saved copy. Runs with the hourly reminder check. */
function warmPlans() {
  clientRows_().forEach(function (c) { try { planCachePut_(c.sheetId, readProgram_(c.sheetId)); } catch (e) {} });
}

// ---------- sign in by emailed code ----------

function norm_(email) { return String(email || '').trim().toLowerCase(); }

function clientRows_() {
  var sh = SpreadsheetApp.getActive().getSheetByName('Clients');
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().map(function (r) {
    var m = String(r[2]).match(/\/d\/([a-zA-Z0-9_-]+)/);
    return { name: String(r[0]).trim(), email: norm_(r[1]), sheetId: m ? m[1] : String(r[2]).trim(),
             active: !/^n/i.test(String(r[3]).trim()) };
  }).filter(function (c) { return c.email && c.sheetId && c.active; });
}

function findClient_(email) {
  email = norm_(email);
  var list = clientRows_();
  for (var i = 0; i < list.length; i++) if (list[i].email === email) return list[i];
  return null;
}

// The coach (COACH_EMAIL) or an active client.
function findPerson_(email) {
  email = norm_(email);
  var coach = cfg_('COACH_EMAIL');
  if (coach && email === norm_(coach)) return { coach: true, name: cfg_('COACH_NAME'), email: email };
  return findClient_(email);
}

function requestCode_(email) {
  var c = findPerson_(email);
  // Same answer whether or not the email is a client, so the page never reveals who is.
  if (c) {
    var cache = CacheService.getScriptCache();
    // counted per clock hour, so asking again never pushes the wait further out
    var bucket = 'sent:' + c.email + ':' + Math.floor(Date.now() / 3600000);
    var tries = Number(cache.get(bucket) || 0);
    if (c.coach || tries < 5) {   // clients: at most 5 codes an hour. The coach is never locked out.
      var code = String(Math.floor(100000 + Math.random() * 900000));
      cache.put('code:' + c.email, code + '|0', CODE_MINUTES * 60);
      cache.put(bucket, String(tries + 1), 3600);
      MailApp.sendEmail({
        to: c.email,
        subject: 'Your sign-in code: ' + code,
        name: cfg_('COACH_NAME') + ' · Bisceglia Performance & Wellness',
        body: 'Hi ' + (c.name || 'there') + ',\n\nYour code to sign in to your training plan is ' + code +
              '.\nIt works for ' + CODE_MINUTES + ' minutes.\n\nIf you did not ask for this, you can ignore this email.\n\n' + cfg_('COACH_NAME')
      });
    }
  }
  return { ok: true };
}

function verifyCode_(email, code) {
  var c = findPerson_(email);
  if (!c) return { ok: false, error: 'bad_code' };
  var cache = CacheService.getScriptCache();
  var saved = cache.get('code:' + c.email);
  if (!saved) return { ok: false, error: 'bad_code' };
  var parts = saved.split('|'), fails = Number(parts[1]);
  if (String(code).trim() !== parts[0]) {
    if (fails >= 4) cache.remove('code:' + c.email);
    else cache.put('code:' + c.email, parts[0] + '|' + (fails + 1), CODE_MINUTES * 60);
    return { ok: false, error: 'bad_code' };
  }
  cache.remove('code:' + c.email);
  var token = Utilities.getUuid() + Utilities.getUuid().replace(/-/g, '');
  PropertiesService.getScriptProperties().setProperty('s:' + token,
    JSON.stringify({ email: c.email, exp: Date.now() + SESSION_DAYS * 864e5 }));
  var out = { ok: true, token: token, name: c.name };
  try { out.boot = boot_(c); } catch (e) {}   // the first screen comes back with the sign-in: no second wait
  return out;
}

function session_(token) {
  if (!token) return null;
  var props = PropertiesService.getScriptProperties();
  var raw = props.getProperty('s:' + token);
  if (!raw) return null;
  var s = JSON.parse(raw);
  if (s.exp < Date.now()) { props.deleteProperty('s:' + token); return null; }
  return findPerson_(s.email); // a client marked inactive is signed out everywhere
}

function signOut_(token) {
  if (token) PropertiesService.getScriptProperties().deleteProperty('s:' + token);
  return { ok: true };
}

// ---------- reading a program sheet ----------

function cellRows_(sheet) {
  var rng = sheet.getDataRange();
  var vals = rng.getDisplayValues();
  var rich = rng.getRichTextValues();
  var forms = rng.getFormulas();
  return vals.map(function (row, r) {
    return row.map(function (v, c) {
      var links = [];
      var fm = String(forms[r][c] || '').match(/^=\s*HYPERLINK\(\s*"([^"]+)"/i);
      if (fm) links.push(fm[1]);
      var rt = rich[r][c];
      if (rt) rt.getRuns().forEach(function (run) {
        var u = run.getLinkUrl();
        if (u && links.indexOf(u) < 0) links.push(u);
      });
      var cell = { t: String(v).trim(), links: links };
      if (forms[r][c] && !fm) cell.f = 1;  // calculated in the sheet: shown, not edited
      return cell;
    });
  });
}

function isTitleRow_(row) {
  // Only the first cell has text (merged title or section rows read this way).
  if (!row[0] || !row[0].t) return false;
  for (var i = 1; i < row.length; i++) if (row[i].t && row[i].t !== row[0].t) return false;
  return true;
}

function readProgram_(sheetId) {
  var ss = SpreadsheetApp.openById(sheetId);
  var sheets = ss.getSheets();
  var tracker = null;
  sheets.forEach(function (s) { if (!tracker && /workout\s*tracker/i.test(s.getName())) tracker = s; });
  if (!tracker) tracker = sheets[0];

  var rows = cellRows_(tracker);
  var program = { title: '', subtitle: '', logLabel: 'Weight', weeks: [], extras: [] };
  var headerAt = -1;
  for (var r = 0; r < rows.length; r++) {
    if (/exercise/i.test(rows[r][1] ? rows[r][1].t : '')) { headerAt = r; break; }
  }
  if (headerAt < 0) throw new Error('Could not find the EXERCISE header row in ' + tracker.getName());
  var pre = rows.slice(0, headerAt).filter(function (row) { return row[0] && row[0].t; });
  program.title = pre[0] ? pre[0][0].t : '';
  program.subtitle = pre[1] ? pre[1][0].t : '';
  if (rows[headerAt][6] && rows[headerAt][6].t) program.logLabel = rows[headerAt][6].t;

  var week = null, day = null, block = '';
  for (r = headerAt + 1; r < rows.length; r++) {
    var row = rows[r];
    var a = row[0] ? row[0].t : '', b = row[1] ? row[1].t : '';
    if (!a && !b) continue;
    if (isTitleRow_(row)) {
      if (/^week/i.test(a)) {
        week = { label: a, days: [] };
        program.weeks.push(week);
        day = null;
      } else if (/^day/i.test(a) || !week) {
        if (!week) { week = { label: 'Program', days: [] }; program.weeks.push(week); }
        day = { label: a, exercises: [], notes: [] };
        week.days.push(day);
        block = '';
      } else if (day) {
        day.notes.push(a);
      }
      continue;
    }
    if (!b) continue;
    if (!week) { week = { label: 'Program', days: [] }; program.weeks.push(week); }
    if (!day) { day = { label: 'Workout', exercises: [], notes: [] }; week.days.push(day); }
    if (a) block = a;
    var links = [];
    [1, 5, 6].forEach(function (c) { if (row[c]) row[c].links.forEach(function (u) { if (links.indexOf(u) < 0) links.push(u); }); });
    day.exercises.push({
      block: block, newBlock: !!a, name: b,
      sets: row[2] ? row[2].t : '', reps: row[3] ? row[3].t : '', time: row[4] ? row[4].t : '',
      notes: row[5] ? row[5].t : '', plan: row[6] ? row[6].t : '', links: links
    });
  }

  sheets.forEach(function (s) {
    if (s.getSheetId() === tracker.getSheetId() || s.isSheetHidden()) return;
    var name = s.getName().trim();
    var ex = readExtra_(s, name);
    if (ex) program.extras.push(ex);
  });
  return program;
}

/**
 * Reads a reference tab (warm ups, mobility, cardio...). Title rows on top, then a header
 * row in capitals, then rows. When the first column names a group and the rows under it
 * leave it blank, the group becomes a section.
 */
function readExtra_(sheet, name) {
  var rr = cellRows_(sheet).filter(function (row) { return row.some(function (c) { return c.t; }); });
  if (!rr.length) return null;
  var hdr = -1;
  for (var k = 0; k < rr.length; k++) {
    var filled = rr[k].filter(function (c) { return c.t; });
    if (!isTitleRow_(rr[k]) && filled.length >= 2 &&
        filled.every(function (c) { return c.t === c.t.toUpperCase(); })) { hdr = k; break; }
  }
  var titles = rr.slice(0, Math.max(hdr, 0));
  var ex = { name: name, title: titles[0] ? titles[0][0].t : name, subtitle: titles[1] ? titles[1][0].t : '',
             columns: [], sections: [] };
  var width = 0;
  (hdr >= 0 ? rr[hdr] : rr[0]).forEach(function (c, i) { if (c.t) width = i + 1; });
  if (hdr >= 0) ex.columns = rr[hdr].slice(0, width).map(function (c) { return c.t; });
  var body = rr.slice(hdr + 1).map(function (row) { return row.slice(0, width); });
  var grouped = body.some(function (row) { return !row[0].t && row.slice(1).some(function (c) { return c.t; }); });
  var sec = null;
  body.forEach(function (row) {
    var rest = row.slice(1).some(function (c) { return c.t; });
    if (!rest) { sec = { label: row[0].t, rows: [] }; ex.sections.push(sec); return; }
    if (grouped) {
      if (row[0].t) { sec = { label: row[0].t, rows: [] }; ex.sections.push(sec); }
      if (!sec) { sec = { label: '', rows: [] }; ex.sections.push(sec); }
      sec.rows.push(row.slice(1));
    } else {
      if (!sec) { sec = { label: '', rows: [] }; ex.sections.push(sec); }
      sec.rows.push(row);
    }
  });
  if (grouped) ex.columns = ex.columns.slice(1);
  // Dashboard-style tabs (measurements, benchmarks) read better as the sheet's own grid.
  if (/measure|milestone|benchmark|check.?in/i.test(name)) {
    ex.layout = 'grid';
    // keep each cell's place in the sheet (r, c from 1) so the app can save edits back to it
    var all = cellRows_(sheet).map(function (row, r) {
      return row.map(function (cell, c) { cell.r = r + 1; cell.c = c + 1; return cell; });
    }).filter(function (row) { return row.some(function (c) { return c.t; }); });
    var first = 99, last = 0;
    all.forEach(function (row) { row.forEach(function (c, i) { if (c.t) { first = Math.min(first, i); last = Math.max(last, i); } }); });
    ex.grid = all.map(function (row) { return row.slice(first, last + 1); });
  }
  return ex;
}

// ---------- measurements: the client (or Izzy, in the sheet) fills them in ----------

var MEASURE_TAB = /measure|milestone|benchmark|check.?in/i;

function measureSheet_(who, tab) {
  if (!MEASURE_TAB.test(String(tab || ''))) return null;
  return SpreadsheetApp.openById(who.sheetId).getSheetByName(String(tab));
}

// Write one value into the client's measurements tab. Only plain cells to the right of a row label;
// calculated cells and labels are never touched.
function saveCell_(who, req) {
  var sh = measureSheet_(who, req.tab);
  var r = Math.floor(Number(req.r)), c = Math.floor(Number(req.c));
  if (!sh || !(r >= 1 && c >= 2 && r <= sh.getMaxRows() && c <= sh.getMaxColumns())) return { ok: false, error: 'not editable' };
  var cell = sh.getRange(r, c);
  if (cell.getFormula()) return { ok: false, error: 'calculated cell' };
  var left = sh.getRange(r, 1, 1, c - 1).getDisplayValues()[0];
  if (!left.some(function (v) { return String(v).trim(); })) return { ok: false, error: 'not editable' };
  var v = String(req.v == null ? '' : req.v).slice(0, 500);
  if (/^[=+@-]/.test(v) && !/^-?\d/.test(v)) v = "'" + v;  // never let typed text become a formula
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try { cell.setValue(v); } finally { lock.releaseLock(); }
  CacheService.getScriptCache().remove('pc:' + who.sheetId);
  return { ok: true, t: cell.getDisplayValue() };
}

// Add a row under a log table's header (e.g. Personal record history: Date, Exercise, Load...).
function addRecord_(who, req) {
  var sh = measureSheet_(who, req.tab);
  var r = Math.floor(Number(req.r)), c = Math.floor(Number(req.c));
  if (!sh || !(r >= 1 && c >= 1 && r <= sh.getLastRow())) return { ok: false, error: 'not editable' };
  if (!/^date$/i.test(String(sh.getRange(r, c).getDisplayValue()).trim())) return { ok: false, error: 'not a log table' };
  var vals = (req.values || []).slice(0, 12).map(function (v) {
    v = String(v == null ? '' : v).slice(0, 500);
    return /^[=+@-]/.test(v) && !/^-?\d/.test(v) ? "'" + v : v;
  });
  if (!vals.some(function (v) { return v; })) return { ok: false, error: 'empty' };
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    sh.insertRowAfter(r);
    sh.getRange(r + 1, c, 1, vals.length).setValues([vals]);
  } finally { lock.releaseLock(); }
  CacheService.getScriptCache().remove('pc:' + who.sheetId);
  return { ok: true };
}

// ---------- logs ----------

function logSheet_() {
  var sh = SpreadsheetApp.getActive().getSheetByName('Logs');
  if (!sh) { setup(); sh = SpreadsheetApp.getActive().getSheetByName('Logs'); }
  return sh;
}

function readLogs_(email) {
  var sh = logSheet_();
  if (sh.getLastRow() < 2) return [];
  var cols = Math.min(LOG_COLS, sh.getMaxColumns());
  return sh.getRange(2, 1, sh.getLastRow() - 1, cols).getValues()
    .filter(function (r) { return norm_(r[1]) === email; })
    .map(function (r) {
      return { savedAt: r[0] instanceof Date ? r[0].toISOString() : String(r[0]),
               date: r[2] instanceof Date ? Utilities.formatDate(r[2], Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(r[2]),
               week: r[3], day: r[4], exercise: r[5], set: r[6], weight: r[7], unit: r[8], reps: r[9], note: r[10], key: r[11],
               effort: r[12] || '', energy: r[13] || '', swaps: r[14] || '', reply: r[15] || '',
               replyAt: r[16] instanceof Date ? r[16].toISOString() : String(r[16] || '') };
    });
}

function rating_(v) { v = Math.round(Number(v)); return v >= 1 && v <= 5 ? v : ''; }
function safe_(v, n) {
  v = String(v == null ? '' : v).slice(0, n);
  return /^[=+@-]/.test(v) && !/^-?\d/.test(v) ? "'" + v : v;   // never let typed text become a formula
}

/**
 * Saves one workout day. Replaces anything this client saved before for the same day,
 * so editing and saving again never doubles the log. Izzy's reply is kept.
 */
function saveDay_(email, req) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = logSheet_();
    if (sh.getMaxColumns() < LOG_COLS) setup();
    var dayKey = String(req.dayKey || '');
    if (!dayKey) return { ok: false, error: 'missing day' };
    var last = sh.getLastRow(), reply = '', replyAt = '';
    if (last >= 2) {
      var vals = sh.getRange(2, 1, last - 1, LOG_COLS).getValues();
      for (var i = vals.length - 1; i >= 0; i--) {
        if (norm_(vals[i][1]) === email && String(vals[i][11]).indexOf(dayKey + '|') === 0) {
          if (vals[i][15] && !reply) { reply = vals[i][15]; replyAt = vals[i][16]; }
          sh.deleteRow(i + 2);
        }
      }
    }
    var now = new Date();
    var extra = [rating_(req.effort), rating_(req.energy), safe_(req.swaps, 500), reply, replyAt];
    var rows = (req.entries || []).slice(0, 400).map(function (en) {
      return [now, email, String(req.date || ''), String(req.week || ''), String(req.day || ''),
              safe_(en.exercise, 200), Number(en.set) || '', safe_(en.weight, 40),
              safe_(en.unit, 10), safe_(en.reps, 40), safe_(en.note, 500),
              dayKey + '|' + String(en.key || '').slice(0, 200), '', '', '', '', ''];
    });
    // a completed day with nothing logged still records that it was done
    if (!rows.length) rows.push([now, email, String(req.date || ''), String(req.week || ''), String(req.day || ''), '(workout done)', '', '', '', '', safe_(req.note, 2000), dayKey + '|done', '', '', '', '', '']);
    else if (req.note) rows[0][10] = safe_(req.note, 2000);
    for (var k = 0; k < 5; k++) rows[0][12 + k] = extra[k];
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, LOG_COLS).setValues(rows);
    return { ok: true, saved: rows.length };
  } finally {
    lock.releaseLock();
  }
}

// ---------- Izzy replies to a workout note ----------

function reply_(req) {
  var c = findClient_(req.client);
  if (!c) return { ok: false, error: 'no client' };
  var dayKey = String(req.dayKey || ''), text = safe_(String(req.text || '').trim(), 2000);
  if (!dayKey) return { ok: false, error: 'missing day' };
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  var row = null, now = new Date();
  try {
    var sh = logSheet_();
    if (sh.getMaxColumns() < LOG_COLS) setup();
    if (sh.getLastRow() < 2) return { ok: false, error: 'not found' };
    var vals = sh.getRange(2, 1, sh.getLastRow() - 1, LOG_COLS).getValues();
    for (var i = 0; i < vals.length; i++) {
      if (norm_(vals[i][1]) === c.email && String(vals[i][11]).indexOf(dayKey + '|') === 0) { row = vals[i]; break; }
    }
    if (!row) return { ok: false, error: 'not found' };
    sh.getRange(i + 2, 16, 1, 2).setValues([[text, text ? now : '']]);
  } finally { lock.releaseLock(); }
  if (text && EMAIL_REPLIES) {
    try {
      var day = String(row[4]).split(/\s+[•·]\s+/)[0];
      MailApp.sendEmail({
        to: c.email,
        subject: cfg_('COACH_NAME') + ' replied to your workout note',
        name: cfg_('COACH_NAME') + ' · Bisceglia Performance & Wellness',
        body: 'Hi ' + (c.name.split(/\s+/)[0] || 'there') + ',\n\n' + cfg_('COACH_NAME') + ' replied to your note on ' + day + ':\n\n"' + text + '"\n\n' +
              'See it in your plan: ' + APP_URL + '\n\n' + cfg_('COACH_NAME')
      });
    } catch (e) {}
  }
  return { ok: true, replyAt: text ? now.toISOString() : '' };
}

// ---------- exercise swaps Izzy approves (Swaps tab) ----------

function swapsFor_(email) {
  var sh = SpreadsheetApp.getActive().getSheetByName('Swaps');
  if (!sh || sh.getLastRow() < 2) return [];
  var rng = sh.getRange(2, 1, sh.getLastRow() - 1, 5);
  var vals = rng.getDisplayValues(), rich = rng.getRichTextValues();
  var out = [];
  vals.forEach(function (r, i) {
    var only = norm_(r[4]);
    if (!String(r[0]).trim() || !String(r[1]).trim() || (only && only !== email)) return;
    var link = String(r[2]).trim();
    if (!/^https?:\/\//i.test(link)) {
      var rt = rich[i][2] || rich[i][1];
      link = rt && rt.getLinkUrl() ? rt.getLinkUrl() : '';
    }
    out.push({ exercise: String(r[0]).trim(), swap: String(r[1]).trim(), link: link, note: String(r[3]).trim() });
  });
  return out;
}

// ---------- workout reminders by email (Reminders tab, checked every hour) ----------

var DAY_NAMES = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'];

function reminderSheet_() {
  var sh = SpreadsheetApp.getActive().getSheetByName('Reminders');
  if (!sh) { setup(); sh = SpreadsheetApp.getActive().getSheetByName('Reminders'); }
  return sh;
}

function reminderFor_(email) {
  var sh = SpreadsheetApp.getActive().getSheetByName('Reminders');
  if (!sh || sh.getLastRow() < 2) return null;
  var vals = sh.getRange(2, 1, sh.getLastRow() - 1, 5).getDisplayValues();
  for (var i = 0; i < vals.length; i++) if (norm_(vals[i][0]) === email) {
    return { on: /^y/i.test(vals[i][1]), days: String(vals[i][2]).split(/[\s,]+/).filter(function (d) { return DAY_NAMES.indexOf(d) >= 0; }),
             hour: Number(vals[i][3]) || 0 };
  }
  return null;
}

function setReminder_(email, req) {
  var days = (req.days || []).filter(function (d) { return DAY_NAMES.indexOf(d) >= 0; });
  var hour = Math.floor(Number(req.hour));
  if (!(hour >= 0 && hour <= 23)) return { ok: false, error: 'bad hour' };
  var tz = String(req.tz || '').slice(0, 60);
  try { Utilities.formatDate(new Date(), tz, 'H'); } catch (e) { tz = Session.getScriptTimeZone(); }
  var row = [email, req.on ? 'Y' : 'N', days.join(', '), hour, tz || Session.getScriptTimeZone()];
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    var sh = reminderSheet_();
    var n = sh.getLastRow() - 1, at = -1;
    if (n > 0) sh.getRange(2, 1, n, 1).getValues().forEach(function (r, i) { if (norm_(r[0]) === email) at = i + 2; });
    if (at > 0) sh.getRange(at, 1, 1, 5).setValues([row]);
    else sh.getRange(sh.getLastRow() + 1, 1, 1, 5).setValues([row]);
  } finally { lock.releaseLock(); }
  return { ok: true };
}

/** Runs every hour (setup turns this on). Emails each client whose reminder time is now. */
function sendReminders() {
  try { warmPlans(); } catch (e) {}
  var sh = reminderSheet_();
  if (sh.getLastRow() < 2) return;
  var vals = sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues();
  var now = new Date();
  vals.forEach(function (r, i) {
    var email = norm_(r[0]);
    if (!email || !/^y/i.test(String(r[1]))) return;
    var tz = String(r[4] || Session.getScriptTimeZone());
    var today = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
    var dow = DAY_NAMES[Number(Utilities.formatDate(now, tz, 'u')) - 1];
    var hour = Number(Utilities.formatDate(now, tz, 'H'));
    var days = String(r[2]).split(/[\s,]+/);
    if (days.indexOf(dow) < 0 || hour !== Number(r[3])) return;
    var last = r[5] instanceof Date ? Utilities.formatDate(r[5], tz, 'yyyy-MM-dd') : String(r[5]).replace(/^'/, '');
    if (last === today) return;
    var c = findClient_(email); if (!c) return;
    try {
      var title = todaysWorkout_(c, now, tz);
      if (title === false) { sh.getRange(i + 2, 6).setValue("'" + today); return; }   // already done today
      MailApp.sendEmail({
        to: c.email,
        subject: title ? "Today's workout: " + title : 'Time to train today',
        name: cfg_('COACH_NAME') + ' · Bisceglia Performance & Wellness',
        body: 'Hi ' + (c.name.split(/\s+/)[0] || 'there') + ',\n\n' +
              (title ? "Today's workout is " + title + '.' : 'Your next workout is ready.') +
              '\nOpen your plan: ' + APP_URL + '\n\n' + cfg_('COACH_NAME') +
              '\n\n(To change or stop these reminders, open the app, tap the menu at the top right, then Workout reminders.)'
      });
      sh.getRange(i + 2, 6).setValue("'" + today);
    } catch (e) { Logger.log(email + ': ' + e); }
  });
}

// The name of the workout dated today in the client's plan, '' if none is dated today, false if it's already done.
function todaysWorkout_(c, now, tz) {
  var md = Number(Utilities.formatDate(now, tz, 'M')) + '/' + Number(Utilities.formatDate(now, tz, 'd'));
  var re = new RegExp('(^|[^\\d/])0?' + md.replace('/', '/0?') + '(?![\\d/])');
  var p, found = null;
  try { p = readProgram_(c.sheetId); } catch (e) { return ''; }
  p.weeks.forEach(function (w) { w.days.forEach(function (d) { if (!found && re.test(d.label)) found = d; }); });
  if (!found) return '';
  var today = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  if (readLogs_(c.email).some(function (l) { return l.date === today; })) return false;
  var name = String(found.label).split(/\s+[•·]\s+/)[0].replace(/^day\s*\d+\s*[—–-]\s*/i, '');
  return name.charAt(0) + name.slice(1).toLowerCase();
}
