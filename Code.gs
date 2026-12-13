/**
 * Bisceglia Performance & Wellness: client portal backend (Google Apps Script).
 *
 * This script lives inside one Google Sheet in Izzy's Drive (the "Client App" sheet).
 * It runs as Izzy, so it can read each client's program sheet, and it keeps every
 * client's logged sets in this sheet's "Logs" tab. Program sheets are only ever read.
 *
 * Setup steps are in clients/SETUP.md in the website repository.
 */

// ---- Settings: edit these two lines ----
var IZZY_PHONE = '';          // e.g. '+15185551234'. Powers the "Text Izzy" button.
var COACH_NAME = 'Izzy';
var COACH_EMAIL = '';         // your own email. Signing in with it opens the coach view: every client's notes and plan.
// -----------------------------------------

var SESSION_DAYS = 120;       // how long a client stays signed in on a device
var CODE_MINUTES = 10;        // how long an emailed sign-in code works

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Client App')
    .addItem('Set up tabs', 'setup')
    .addItem('Test a client sheet', 'testClient')
    .addToUi();
}

/** Creates the Clients and Logs tabs if they are missing. */
function setup() {
  var ss = SpreadsheetApp.getActive();
  var c = ss.getSheetByName('Clients') || ss.insertSheet('Clients');
  if (c.getLastRow() === 0) {
    c.appendRow(['Name', 'Email', 'Program sheet link', 'Active (Y/N)']);
    c.setFrozenRows(1);
    c.getRange('A1:D1').setFontWeight('bold');
  }
  var l = ss.getSheetByName('Logs') || ss.insertSheet('Logs');
  if (l.getLastRow() === 0) {
    l.appendRow(['Saved at', 'Client email', 'Workout date', 'Week', 'Day', 'Exercise', 'Set', 'Weight', 'Unit', 'Reps', 'Note', 'Key']);
    l.setFrozenRows(1);
    l.getRange('A1:L1').setFontWeight('bold');
  }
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
      return { ok: true, isCoach: true, name: COACH_NAME, clients: clientRows_().map(function (c) { return { name: c.name, email: c.email }; }) };
    if (req.action === 'saveDay') return { ok: false, error: 'coach view' };  // only the client marks a workout done
    who = findClient_(req.client);
    if (!who) return { ok: false, error: 'no client' };
  }
  switch (req.action) {
    case 'program':
      return { ok: true, name: who.name, coach: COACH_NAME, phone: IZZY_PHONE, program: readProgram_(who.sheetId) };
    case 'logs': return { ok: true, logs: readLogs_(who.email) };
    case 'saveDay': return saveDay_(who.email, req);
    case 'saveCell': return saveCell_(who, req);
    case 'addRecord': return addRecord_(who, req);
  }
  return { ok: false, error: 'unknown action' };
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
  if (COACH_EMAIL && email === norm_(COACH_EMAIL)) return { coach: true, name: COACH_NAME, email: email };
  return findClient_(email);
}

function requestCode_(email) {
  var c = findPerson_(email);
  // Same answer whether or not the email is a client, so the page never reveals who is.
  if (c) {
    var cache = CacheService.getScriptCache();
    var tries = Number(cache.get('sent:' + c.email) || 0);
    if (tries < 5) {
      var code = String(Math.floor(100000 + Math.random() * 900000));
      cache.put('code:' + c.email, code + '|0', CODE_MINUTES * 60);
      cache.put('sent:' + c.email, String(tries + 1), 3600);
      MailApp.sendEmail({
        to: c.email,
        subject: 'Your sign-in code: ' + code,
        name: COACH_NAME + ' · Bisceglia Performance & Wellness',
        body: 'Hi ' + (c.name || 'there') + ',\n\nYour code to sign in to your training plan is ' + code +
              '.\nIt works for ' + CODE_MINUTES + ' minutes.\n\nIf you did not ask for this, you can ignore this email.\n\n' + COACH_NAME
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
  return { ok: true, token: token, name: c.name };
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
  return sh.getRange(2, 1, sh.getLastRow() - 1, 12).getValues()
    .filter(function (r) { return norm_(r[1]) === email; })
    .map(function (r) {
      return { savedAt: r[0] instanceof Date ? r[0].toISOString() : String(r[0]),
               date: r[2] instanceof Date ? Utilities.formatDate(r[2], Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(r[2]),
               week: r[3], day: r[4], exercise: r[5], set: r[6], weight: r[7], unit: r[8], reps: r[9], note: r[10], key: r[11] };
    });
}

/**
 * Saves one workout day. Replaces anything this client saved before for the same day,
 * so editing and saving again never doubles the log.
 */
function saveDay_(email, req) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = logSheet_();
    var dayKey = String(req.dayKey || '');
    if (!dayKey) return { ok: false, error: 'missing day' };
    var last = sh.getLastRow();
    if (last >= 2) {
      var vals = sh.getRange(2, 1, last - 1, 12).getValues();
      for (var i = vals.length - 1; i >= 0; i--) {
        if (norm_(vals[i][1]) === email && String(vals[i][11]).indexOf(dayKey + '|') === 0) sh.deleteRow(i + 2);
      }
    }
    var now = new Date();
    var rows = (req.entries || []).slice(0, 400).map(function (en) {
      return [now, email, String(req.date || ''), String(req.week || ''), String(req.day || ''),
              String(en.exercise || '').slice(0, 200), Number(en.set) || '', String(en.weight || '').slice(0, 40),
              String(en.unit || '').slice(0, 10), String(en.reps || '').slice(0, 40), String(en.note || '').slice(0, 500),
              dayKey + '|' + String(en.key || '').slice(0, 200)];
    });
    // a completed day with nothing logged still records that it was done
    if (!rows.length) rows.push([now, email, String(req.date || ''), String(req.week || ''), String(req.day || ''), '(workout done)', '', '', '', '', String(req.note || '').slice(0, 500), dayKey + '|done']);
    else if (req.note) rows[0][10] = String(req.note).slice(0, 500);
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, 12).setValues(rows);
    return { ok: true, saved: rows.length };
  } finally {
    lock.releaseLock();
  }
}
