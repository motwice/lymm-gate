/**
 * Lymm Gate: Google Sheet backend.
 * Paste this whole file into Extensions > Apps Script of the gate Google Sheet, then Deploy > New deployment > Web app.
 *
 * Tabs it uses (created automatically):
 *   Guests     one row per guest. The gate phones read this.
 *   Check-ins  a log of every scan from every phone, never edited.
 *   Settings   where Lymm's sheet is, and which columns mean what.
 */

var TZ = 'Asia/Riyadh';
var GUEST_HEADERS = ['Code', 'Name', 'Phone', 'Type', 'Approved', 'Paid', 'Gate status', 'Checked in', 'Checked in by',
  'Ticket link', 'WhatsApp link', 'Notes', 'Source key', 'In (ms)'];
var G = {}; GUEST_HEADERS.forEach(function (h, i) { G[h] = i; });
var LOG_HEADERS = ['Received', 'Scanned', 'Code', 'Name', 'Gate', 'Action', 'Result', 'Event id'];
var SETTINGS = [
  ['Lymm sheet link', '', 'Paste the link to Lymm\'s guest sheet (read only, this app never writes to it)'],
  ['Lymm sheet tab', '', 'Tab name in Lymm\'s sheet. Leave empty to use the first tab'],
  ['Header row', '1', 'Row number of the column titles in Lymm\'s sheet'],
  ['Name column', 'Name', 'Column title in Lymm\'s sheet (or two titles joined with +, e.g. First name+Last name)'],
  ['Phone column', 'Phone', 'Column title in Lymm\'s sheet'],
  ['Type column', '', 'Optional, e.g. Guest / Artist / Crew / Plus one'],
  ['Approved column', 'Approved', 'Column title. Leave empty if everyone on the sheet is approved'],
  ['Paid column', 'Paid', 'Column title. Leave empty if payment is not tracked'],
  ['Yes values', 'yes, y, true, approved, paid, done, ✓, ✅, 1', 'What counts as yes in the Approved and Paid columns'],
  ['Code prefix', 'LYM', 'Start of every ticket code'],
  ['Site link', 'https://motwice.github.io/lymm-gate/', 'Address of the gate website, ending with /'],
  ['Event name', 'NYE Marathon', 'Used in the WhatsApp message'],
  ['WhatsApp message', 'Hi {first}, you\'re on the list for {event}. This is your personal entry code, show it at the gate and take a screenshot in case there\'s no signal: {link}', 'Text sent with each ticket. {first}, {name}, {event}, {link} are filled in']
];

/* ---------------- Menu ---------------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Gate')
    .addItem('1. Set up this sheet', 'setup')
    .addItem('2. Set or change the gate PIN', 'setPin')
    .addItem('3. Import / update guests from Lymm\'s sheet', 'importGuests')
    .addSeparator()
    .addItem('Show check-in totals', 'showTotals')
    .addToUi();
}

function setup() {
  var ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(TZ);
  var g = sheet_('Guests', GUEST_HEADERS);
  g.hideColumns(G['Source key'] + 1, 2);
  sheet_('Check-ins', LOG_HEADERS);
  var s = ss.getSheetByName('Settings');
  if (!s) {
    s = ss.insertSheet('Settings');
    s.getRange(1, 1, 1, 3).setValues([['Setting', 'Value', 'What it is']]).setFontWeight('bold');
    s.getRange(2, 1, SETTINGS.length, 3).setValues(SETTINGS);
    s.setColumnWidth(1, 170); s.setColumnWidth(2, 380); s.setColumnWidth(3, 460);
    s.getRange(2, 2, SETTINGS.length, 1).setNumberFormat('@');
  }
  var def = ss.getSheetByName('Sheet1'); if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);
  toast_('Sheet is ready. Next: Gate > Set the gate PIN.');
}

function setPin() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('Gate PIN', 'Choose a PIN for security to sign in on their phones (at least 4 digits). Changing it signs every phone out.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var pin = r.getResponseText().trim();
  if (pin.length < 4) { ui.alert('Use at least 4 characters.'); return; }
  PropertiesService.getScriptProperties().setProperty('GATE_PIN', pin);
  toast_('PIN saved.');
}

// When Approved, Paid or Notes are changed by hand in Guests, refresh that row's status and links.
function onEdit(e) {
  var s = e.range.getSheet(); if (s.getName() !== 'Guests' || e.range.getRow() < 2) return;
  var c = e.range.getColumn(), watch = [G['Name'], G['Phone'], G['Approved'], G['Paid'], G['Notes']].map(function (x) { return x + 1; });
  var last = c + e.range.getNumColumns() - 1;
  if (!watch.some(function (w) { return w >= c && w <= last; })) return;
  var cfg = settings_(), rg = s.getRange(e.range.getRow(), 1, e.range.getNumRows(), GUEST_HEADERS.length), rows = rg.getValues();
  rows.forEach(function (r) { if (r[G['Code']]) fillLinks_(r, cfg); });
  rg.setValues(rows);
}

/* ---------------- Import from Lymm's sheet (read only) ---------------- */
function importGuests() {
  var cfg = settings_();
  if (!cfg['Lymm sheet link']) throw new Error('Paste the link to Lymm\'s guest sheet in the Settings tab first.');
  var src = SpreadsheetApp.openByUrl(cfg['Lymm sheet link']);
  var tab = cfg['Lymm sheet tab'] ? src.getSheetByName(cfg['Lymm sheet tab']) : src.getSheets()[0];
  if (!tab) throw new Error('Tab "' + cfg['Lymm sheet tab'] + '" not found in Lymm\'s sheet.');
  var values = tab.getDataRange().getDisplayValues();
  var hr = Math.max(1, parseInt(cfg['Header row'], 10) || 1) - 1;
  var head = values[hr].map(function (h) { return String(h).trim().toLowerCase(); });
  function col(title, required) {
    if (!title) return null;
    var parts = String(title).split('+').map(function (t) {
      var i = head.indexOf(t.trim().toLowerCase());
      if (i < 0 && required) throw new Error('Column "' + t.trim() + '" not found in Lymm\'s sheet. Columns there: ' + values[hr].filter(String).join(', '));
      return i;
    }).filter(function (i) { return i >= 0; });
    return parts.length ? parts : null;
  }
  var cName = col(cfg['Name column'], true), cPhone = col(cfg['Phone column'], false), cType = col(cfg['Type column'], false);
  var cAppr = col(cfg['Approved column'], true), cPaid = col(cfg['Paid column'], true);
  var yes = String(cfg['Yes values'] || '').toLowerCase().split(',').map(function (s) { return s.trim(); }).filter(String);
  function get(row, cols) { return cols ? cols.map(function (i) { return String(row[i] || '').trim(); }).filter(String).join(' ') : ''; }
  function isYes(v) { v = String(v).trim().toLowerCase(); return yes.indexOf(v) >= 0; }

  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var gs = SpreadsheetApp.getActive().getSheetByName('Guests');
    var data = gs.getLastRow() > 1 ? gs.getRange(2, 1, gs.getLastRow() - 1, GUEST_HEADERS.length).getValues() : [];
    var byKey = {}, codes = {};
    data.forEach(function (r, i) { if (r[G['Source key']]) byKey[r[G['Source key']]] = i; codes[r[G['Code']]] = 1; });
    var seen = {}, added = 0, updated = 0;
    for (var i = hr + 1; i < values.length; i++) {
      var row = values[i], name = get(row, cName);
      if (!name) continue;
      var phone = get(row, cPhone), key = phone ? 'p:' + intlPhone_(phone) : 'n:' + name.toLowerCase();
      if (seen[key]) key += '#' + i; // same phone twice: keep both
      seen[key] = 1;
      var appr = cAppr ? isYes(get(row, cAppr)) : true, paid = cPaid ? isYes(get(row, cPaid)) : true;
      var idx = byKey[key], r;
      if (idx == null) {
        r = GUEST_HEADERS.map(function () { return ''; });
        r[G['Code']] = newCode_(cfg['Code prefix'] || 'LYM', codes);
        r[G['Source key']] = key;
        data.push(r); byKey[key] = data.length - 1; added++;
      } else { r = data[idx]; updated++; }
      r[G['Name']] = name; r[G['Phone']] = phone; r[G['Type']] = get(row, cType);
      r[G['Approved']] = appr ? 'Yes' : 'No'; r[G['Paid']] = paid ? 'Yes' : 'No';
      if (String(r[G['Notes']]).indexOf('Removed from Lymm sheet') === 0) r[G['Notes']] = '';
    }
    var removed = 0;
    data.forEach(function (r) {
      if (r[G['Source key']] && !seen[r[G['Source key']]] && String(r[G['Notes']]).indexOf('Removed from Lymm sheet') !== 0) {
        r[G['Notes']] = 'Removed from Lymm sheet'; removed++;
      }
    });
    data.forEach(function (r) { fillLinks_(r, cfg); });
    if (data.length) {
      gs.getRange(2, 1, data.length, GUEST_HEADERS.length).setValues(data);
      gs.getRange(2, G['Phone'] + 1, data.length, 1).setNumberFormat('@');
    }
  } finally { lock.releaseLock(); }
  toast_(added + ' new, ' + updated + ' updated' + (removed ? ', ' + removed + ' no longer on Lymm\'s sheet (kept, marked in Notes)' : '') + '.');
}

function fillLinks_(r, cfg) {
  var st = status_(r);
  r[G['Gate status']] = { ok: 'Ready', unpaid: 'Not paid', unapproved: 'Not approved', cancelled: 'Cancelled' }[st];
  var site = String(cfg['Site link'] || '');
  if (st === 'ok' && site) {
    if (site.slice(-1) !== '/') site += '/';
    var link = site + 't.html#' + r[G['Code']] + '/' + encodeURIComponent(r[G['Name']]);
    r[G['Ticket link']] = link;
    var phone = intlPhone_(r[G['Phone']]);
    var msg = String(cfg['WhatsApp message'] || '{link}')
      .replace(/\{first\}/g, String(r[G['Name']]).split(' ')[0]).replace(/\{name\}/g, r[G['Name']])
      .replace(/\{event\}/g, cfg['Event name'] || '').replace(/\{link\}/g, link);
    r[G['WhatsApp link']] = phone ? 'https://wa.me/' + phone + '?text=' + encodeURIComponent(msg) : '';
  } else { r[G['Ticket link']] = ''; r[G['WhatsApp link']] = ''; }
}

function status_(r) {
  if (String(r[G['Notes']]).indexOf('Removed from Lymm sheet') === 0 || /^cancel/i.test(String(r[G['Notes']]))) return 'cancelled';
  if (String(r[G['Approved']]).toLowerCase() !== 'yes') return 'unapproved';
  if (String(r[G['Paid']]).toLowerCase() !== 'yes') return 'unpaid';
  return 'ok';
}

function intlPhone_(p) {
  var d = String(p || '').replace(/[^\d+]/g, '');
  if (d.indexOf('+') === 0) return d.slice(1);
  if (d.indexOf('00') === 0) return d.slice(2);
  if (/^05\d{8}$/.test(d)) return '966' + d.slice(1);
  if (/^5\d{8}$/.test(d)) return '966' + d;
  return d;
}

function newCode_(prefix, taken) {
  var A = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789', c;
  do {
    var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Math.random());
    c = String(prefix).toUpperCase() + '-';
    for (var i = 0; i < 7; i++) c += A.charAt((bytes[i] + 256) % A.length);
  } while (taken[c]);
  taken[c] = 1;
  return c;
}

/* ---------------- Web API for the gate phones ---------------- */
function doGet() { return json_({ ok: true, service: 'Lymm gate', time: new Date().toISOString() }); }

function doPost(e) {
  try {
    var req = JSON.parse(e.postData.contents);
    var pin = PropertiesService.getScriptProperties().getProperty('GATE_PIN');
    if (!pin) return json_({ ok: false, error: 'No gate PIN set yet. Use Gate > Set the gate PIN in the sheet.' });
    if (String(req.pin) !== pin) { Utilities.sleep(800); return json_({ ok: false, error: 'Wrong PIN.' }); }
    if (req.a === 'sync') return json_(sync_(req));
    return json_({ ok: false, error: 'Unknown request' });
  } catch (err) { return json_({ ok: false, error: String(err.message || err) }); }
}

function sync_(req) {
  var events = (req.events || []).slice(0, 500);
  var ss = SpreadsheetApp.getActive();
  var gs = ss.getSheetByName('Guests'), ls = ss.getSheetByName('Check-ins');
  var done = [], dupes = [];
  var lock = LockService.getScriptLock(); lock.waitLock(25000);
  try {
    var n = gs.getLastRow() - 1;
    var data = n > 0 ? gs.getRange(2, 1, n, GUEST_HEADERS.length).getValues() : [];
    if (events.length) {
      var byCode = {}; data.forEach(function (r, i) { byCode[String(r[G['Code']]).toUpperCase()] = i; });
      var ln = ls.getLastRow() - 1;
      var seenIds = {}; if (ln > 0) ls.getRange(2, 8, ln, 1).getValues().forEach(function (v) { seenIds[v[0]] = 1; });
      var log = [], changed = {}, now = new Date();
      events.forEach(function (ev) {
        if (!ev || !ev.id) return;
        done.push(ev.id);
        if (seenIds[ev.id]) return; // already received on an earlier sync
        seenIds[ev.id] = 1;
        var i = byCode[String(ev.c).toUpperCase()], r = i == null ? null : data[i], result;
        var gate = String(req.gate || ev.gate || '').slice(0, 60);
        if (!r) result = 'Code not on list';
        else if (ev.a === 'in') {
          if (!r[G['In (ms)']]) {
            r[G['In (ms)']] = ev.at; r[G['Checked in']] = fmt_(ev.at); r[G['Checked in by']] = ev.gate || gate;
            result = ev.override ? 'IN (let in anyway: ' + r[G['Gate status']] + ')' : 'IN'; changed[i] = 1;
          } else if (Number(r[G['In (ms)']]) === Number(ev.at)) result = 'IN (repeat)';
          else {
            result = 'DOUBLE SCAN: already in at ' + r[G['Checked in']] + ' by ' + r[G['Checked in by']];
            dupes.push({ c: ev.c, first: r[G['Checked in']], firstGate: r[G['Checked in by']] });
            if (String(r[G['Notes']]).indexOf('Double scan') < 0) { r[G['Notes']] = ('Double scan ' + fmt_(ev.at) + ' by ' + (ev.gate || gate) + '. ' + r[G['Notes']]).trim(); changed[i] = 1; }
          }
        } else if (ev.a === 'undo') {
          if (Number(r[G['In (ms)']]) === Number(ev.at0)) {
            r[G['In (ms)']] = ''; r[G['Checked in']] = ''; r[G['Checked in by']] = ''; result = 'UNDONE'; changed[i] = 1;
          } else result = 'Undo ignored (check-in was not from this scan)';
        } else result = 'Unknown action';
        log.push([now, fmt_(ev.at), ev.c, r ? r[G['Name']] : '', ev.gate || gate, ev.a, result, ev.id]);
      });
      Object.keys(changed).forEach(function (i) {
        i = Number(i);
        gs.getRange(i + 2, 1, 1, GUEST_HEADERS.length).setValues([data[i]]);
      });
      if (log.length) ls.getRange(ls.getLastRow() + 1, 1, log.length, LOG_HEADERS.length).setValues(log);
    }
  } finally { lock.releaseLock(); }
  var guests = data.filter(function (r) { return r[G['Code']] && r[G['Name']]; }).map(function (r) {
    return [String(r[G['Code']]).toUpperCase(), String(r[G['Name']]), String(r[G['Phone']]), String(r[G['Type']]), status_(r),
      Number(r[G['In (ms)']]) || 0, String(r[G['Checked in by']])];
  });
  return { ok: true, done: done, dupes: dupes, guests: guests, at: Date.now() };
}

/* ---------------- Helpers ---------------- */
function showTotals() {
  var gs = SpreadsheetApp.getActive().getSheetByName('Guests');
  var data = gs.getLastRow() > 1 ? gs.getRange(2, 1, gs.getLastRow() - 1, GUEST_HEADERS.length).getValues() : [];
  var ready = 0, inside = 0, notPaid = 0, notAppr = 0;
  data.forEach(function (r) { var s = status_(r); if (s === 'ok') ready++; if (s === 'unpaid') notPaid++; if (s === 'unapproved') notAppr++; if (r[G['In (ms)']]) inside++; });
  SpreadsheetApp.getUi().alert('Checked in: ' + inside + ' of ' + ready + ' ready guests\nNot paid: ' + notPaid + '\nNot approved: ' + notAppr);
}
function settings_() {
  var s = SpreadsheetApp.getActive().getSheetByName('Settings');
  if (!s) throw new Error('Run Gate > Set up this sheet first.');
  var o = {}; s.getRange(2, 1, Math.max(1, s.getLastRow() - 1), 2).getDisplayValues().forEach(function (r) { o[r[0]] = String(r[1]).trim(); });
  return o;
}
function sheet_(name, headers) {
  var ss = SpreadsheetApp.getActive(), s = ss.getSheetByName(name) || ss.insertSheet(name);
  if (s.getLastRow() === 0) {
    s.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    s.setFrozenRows(1);
  }
  return s;
}
function fmt_(ms) { return Utilities.formatDate(new Date(Number(ms)), TZ, 'EEE d MMM HH:mm'); }
function toast_(m) { SpreadsheetApp.getActive().toast(m, 'Gate', 8); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
