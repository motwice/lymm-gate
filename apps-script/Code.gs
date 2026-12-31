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
// Letter widths for the email lettering images in brand/g/ (printed by tools/make-glyphs.py).
var GLYPH_H = 23;
var GLYPHS = {"a":12,"b":12,"c":11,"d":12,"e":12,"f":10,"g":12,"h":12,"i":5,"j":5,"k":12,"l":7,"m":18,"n":12,"o":12,"p":12,"q":12,"r":9,"s":10,"t":10,"u":12,"v":11,"w":15,"x":12,"y":12,"z":11,"0":13,"1":7,"2":10,"3":10,"4":11,"5":10,"6":11,"7":10,"8":12,"9":11,"-":8,".":5,"'":4," ":4};
var GUEST_HEADERS = ['Code', 'Name', 'Phone', 'Type', 'Approved', 'Paid', 'Gate status', 'Checked in', 'Checked in by',
  'Ticket link', 'Notes', 'Source key', 'In (ms)', 'Email', 'Ticket emailed'];
var G = {}; GUEST_HEADERS.forEach(function (h, i) { G[h] = i; });
var LOG_HEADERS = ['Received', 'Scanned', 'Code', 'Name', 'Gate', 'Action', 'Result', 'Event id'];
var SETTINGS = [
  ['Lymm sheet link', '', 'Paste the link to Lymm\'s guest sheet. The app only reads it, apart from the Check-in column below'],
  ['Lymm sheet tab', '', 'Tab name in Lymm\'s sheet. Leave empty to use the first tab'],
  ['Header row', '1', 'Row number of the column titles in Lymm\'s sheet'],
  ['Name column', 'Name', 'Column title in Lymm\'s sheet (or two titles joined with +, e.g. First name+Last name)'],
  ['Phone column', 'Phone', 'Column title in Lymm\'s sheet'],
  ['Email column', 'Email', 'Column title in Lymm\'s sheet. Needed for ticket emails'],
  ['Type column', '', 'Optional, e.g. Guest / Artist / Crew / Plus one'],
  ['Approved column', 'Approved', 'Column title. Leave empty if everyone on the sheet is approved'],
  ['Paid column', 'Paid', 'Column title. Leave empty if payment is not tracked'],
  ['Yes values', 'yes, y, true, approved, paid, done, ✓, ✅, 1', 'What counts as yes in the Approved and Paid columns'],
  ['Check-in column', 'Check IN', 'Column title in Lymm\'s sheet where a scan at the gate writes the Check-in value. Leave empty to never write to Lymm\'s sheet'],
  ['Check-in value', 'YES', 'What is written in that column when a guest is scanned in (cleared again if the scan is undone)'],
  ['Code prefix', 'LYM', 'Start of every ticket code'],
  ['Site link', 'https://motwice.github.io/lymm-gate/', 'Address of the gate website, ending with /'],
  ['Event name', 'NYE Marathon', 'Used in the ticket email'],
  ['Event dates', '1 – 3 Jan 2027 · Riyadh', 'Shown in the ticket email'],
  ['Email tickets', 'Off', 'On = every Ready guest with an email gets their ticket automatically, once, from the "Send tickets from" time onwards. Off = nothing is emailed'],
  ['Send tickets from', '1 Jan 2027 10:00', 'No ticket email goes to guests before this date and time (Riyadh time), e.g. 1 Jan 2027 10:00. At that moment every Ready guest is emailed; anyone marked paid after that gets theirs within seconds'],
  ['Email sender name', 'Lymm', 'Name guests see as the sender'],
  ['Send from address', '', 'Optional. Lymm\'s address (e.g. info@lymm.co), only once it is set up and verified in this Gmail under Settings > Accounts > Send mail as. Empty = sends from this Google account. If it is filled in but not set up, no ticket is sent until it is fixed'],
  ['Reply-to address', '', 'Where guest replies go, e.g. Lymm\'s email'],
  ['Email subject', 'You\'re in! Your ticket for {event}', 'Subject line. {first}, {name}, {event} are filled in'],
  ['PDF attachment', '', 'Optional. Link to a PDF in the Google Drive of the account that runs this sheet (in Drive: Share > Copy link). It is attached to every ticket email. Empty = no attachment. If it can\'t be read, tickets still go out without it and a note appears on this cell']
];
// When this run started. Apps Script stops a run after 6 minutes, so a long send stops early and the next run continues.
var START_ = Date.now();
var SEND_BUDGET_MS = 4.5 * 60 * 1000;

/* ---------------- Menu ---------------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Gate')
    .addItem('1. Set up this sheet', 'setup')
    .addItem('2. Set or change the gate PIN', 'setPin')
    .addItem('3. Import / update guests from Lymm\'s sheet', 'importGuests')
    .addSeparator()
    .addItem('Send me a test ticket email', 'sendTestEmail')
    .addItem('Send ticket emails now', 'sendTicketsNow')
    .addItem('Send ticket to selected guest(s) now', 'sendSelectedNow')
    .addItem('Turn on automatic updates (instant + every 5 min)', 'autoOn')
    .addItem('Turn off automatic updates', 'autoOff')
    .addSeparator()
    .addItem('Show check-in totals', 'showTotals')
    .addToUi();
}

function setup() {
  var ss = SpreadsheetApp.getActive();
  PropertiesService.getScriptProperties().setProperty('GATE_SHEET_ID', ss.getId());
  ss.setSpreadsheetTimeZone(TZ);
  var g = sheet_('Guests', GUEST_HEADERS);
  g.getRange(1, 1, 1, GUEST_HEADERS.length).setValues([GUEST_HEADERS]).setFontWeight('bold');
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
  else addMissingSettings_(s);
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
  var L = lymmSheet_(cfg), values = L.values, hr = L.hr, col = L.col, get = L.get;
  var cName = col(cfg['Name column'], true), cPhone = col(cfg['Phone column'], false), cType = col(cfg['Type column'], false);
  var cEmail = col(cfg['Email column'], false);
  var emailWarn = cfg['Email column'] && !cEmail ? ' Email column "' + cfg['Email column'] + '" not found in Lymm\'s sheet, so no emails can be sent. Fix it in Settings.' : '';
  var cAppr = col(cfg['Approved column'], true), cPaid = col(cfg['Paid column'], true);
  var yes = String(cfg['Yes values'] || '').toLowerCase().split(',').map(function (s) { return s.trim(); }).filter(String);
  function isYes(v) { v = String(v).trim().toLowerCase(); return yes.indexOf(v) >= 0; }

  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var gs = gate_().getSheetByName('Guests');
    var data = gs.getLastRow() > 1 ? gs.getRange(2, 1, gs.getLastRow() - 1, GUEST_HEADERS.length).getValues() : [];
    var byKey = {}, codes = {};
    data.forEach(function (r, i) { if (r[G['Source key']]) byKey[r[G['Source key']]] = i; codes[r[G['Code']]] = 1; });
    var seen = {}, added = 0, updated = 0;
    for (var i = hr + 1; i < values.length; i++) {
      var row = values[i], key = sourceKey_(L, row, i, cName, cPhone, seen);
      if (!key) continue;
      var name = get(row, cName), phone = get(row, cPhone);
      var appr = cAppr ? isYes(get(row, cAppr)) : true, paid = cPaid ? isYes(get(row, cPaid)) : true;
      var idx = byKey[key], r;
      if (idx == null) {
        r = GUEST_HEADERS.map(function () { return ''; });
        r[G['Code']] = newCode_(cfg['Code prefix'] || 'LYM', codes);
        r[G['Source key']] = key;
        data.push(r); byKey[key] = data.length - 1; added++;
      } else { r = data[idx]; updated++; }
      r[G['Name']] = name; r[G['Phone']] = phone; r[G['Type']] = get(row, cType);
      if (cEmail) r[G['Email']] = get(row, cEmail).replace(/\s/g, '').toLowerCase();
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
  var mailed = String(cfg['Email tickets']).toLowerCase() === 'on' ? sendTickets_(cfg) : null;
  var msg = added + ' new, ' + updated + ' updated' + (removed ? ', ' + removed + ' no longer on Lymm\'s sheet (kept, marked in Notes)' : '') + '.'
    + (mailed ? ' ' + mailed : '') + emailWarn;
  toast_(msg);
  return msg;
}

// Lymm's sheet: its tab, values and a column finder. Used by the import and by the check-in write-back.
function lymmSheet_(cfg) {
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
  function get(row, cols) { return cols ? cols.map(function (i) { return String(row[i] || '').trim(); }).filter(String).join(' ') : ''; }
  return { tab: tab, values: values, hr: hr, col: col, get: get };
}

// What ties a row of Lymm's sheet to a guest: their phone number, or their name when there is no phone.
// The same phone twice keeps both rows (the second gets the row number added).
function sourceKey_(L, row, i, cName, cPhone, seen) {
  var name = L.get(row, cName); if (!name) return null;
  var phone = L.get(row, cPhone), key = phone ? 'p:' + intlPhone_(phone) : 'n:' + name.toLowerCase();
  if (seen[key]) key += '#' + i;
  seen[key] = 1;
  return key;
}

// After a scan, writes the check-in into Lymm's sheet ("Check-in column" in Settings), e.g. YES, or clears it on undo.
function markCheckIns_(cfg, marks) {
  if (!marks.length || !cfg['Check-in column'] || !cfg['Lymm sheet link']) return;
  var L = lymmSheet_(cfg), cIn = L.col(cfg['Check-in column'], false);
  if (!cIn) throw new Error('Check-in column "' + cfg['Check-in column'] + '" not found in Lymm\'s sheet.');
  var cName = L.col(cfg['Name column'], true), cPhone = L.col(cfg['Phone column'], false), seen = {}, rowOf = {};
  for (var i = L.hr + 1; i < L.values.length; i++) { var k = sourceKey_(L, L.values[i], i, cName, cPhone, seen); if (k) rowOf[k] = i + 1; }
  marks.forEach(function (m) {
    var r = rowOf[m.key];
    if (r) L.tab.getRange(r, cIn[0] + 1).setValue(m.on ? (cfg['Check-in value'] || 'YES') : '');
  });
}

/* ---------------- Ticket emails ---------------- */
function sendTicketsNow() {
  var cfg = settings_(), gate = sendWindow_(cfg);
  if (!gate.open) {
    var ui = SpreadsheetApp.getUi();
    if (ui.alert('Send tickets early?', gate.msg + '\n\nSend every Ready guest their ticket NOW anyway?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  }
  toast_(sendTickets_(cfg, true));
}

// Whether ticket emails may go out yet ("Send tickets from" in Settings). Empty = no hold.
function sendWindow_(cfg) {
  var raw = cfg._raw['Send tickets from'], txt = String(cfg['Send tickets from'] || '').trim();
  if (!txt) return { open: true, msg: '' };
  var when = raw instanceof Date ? raw : null;
  if (!when) {
    ['d MMM yyyy HH:mm', 'd MMMM yyyy HH:mm', 'd MMM yyyy', 'd MMMM yyyy', 'yyyy-MM-dd HH:mm', 'yyyy-MM-dd', 'd/M/yyyy HH:mm', 'd/M/yyyy'].some(function (f) {
      try { when = Utilities.parseDate(txt, TZ, f); } catch (e) { when = null; }
      return when && !isNaN(when.getTime());
    });
  }
  if (!when || isNaN(when.getTime())) return { open: false, msg: 'Ticket emails are on hold: "Send tickets from" in Settings (' + txt + ') is not a date I can read. Use e.g. 31 Dec 2026 12:00.' };
  if (Date.now() < when.getTime()) return { open: false, msg: 'Ticket emails are on hold until ' + Utilities.formatDate(when, TZ, 'EEE d MMM yyyy HH:mm') + ' (Riyadh time).' };
  return { open: true, msg: '' };
}

// For the door: email the selected guests right now, whatever the date, even if they were emailed before.
function sendSelectedNow() {
  // The selection only exists on the spreadsheet the menu was clicked in, not on one opened by id (gate_()).
  var ui = SpreadsheetApp.getUi(), cfg = settings_(), s = SpreadsheetApp.getActiveSheet(), rg = s.getActiveRange();
  if (s.getName() !== 'Guests' || !rg || rg.getRow() < 2) { ui.alert('Select the guest row(s) in the Guests tab first.'); return; }
  var problem = checkSender_(cfg); if (problem) { ui.alert(problem); return; }
  var first = rg.getRow(), rows = s.getRange(first, 1, rg.getNumRows(), GUEST_HEADERS.length).getValues();
  var sent = [], skipped = [];
  rows.forEach(function (r, k) {
    if (!r[G['Code']]) return;
    fillLinks_(r, cfg);
    var email = String(r[G['Email']]).trim();
    if (status_(r) !== 'ok') { skipped.push(r[G['Name']] + ' (' + r[G['Gate status']] + ')'); return; }
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) { skipped.push(r[G['Name']] + ' (no email)'); return; }
    sendTicketEmail_(cfg, r, email);
    s.getRange(first + k, G['Ticket emailed'] + 1).setValue(fmt_(Date.now()));
    sent.push(r[G['Name']]);
  });
  ui.alert((sent.length ? 'Sent to: ' + sent.join(', ') : 'Nothing sent.') + (skipped.length ? '\nSkipped: ' + skipped.join(', ') : '')
    + (sent.length && pdf_(cfg).warn ? '\n\n' + pdf_(cfg).warn : ''));
}

// Emails every Ready guest who has an email address and hasn't been emailed yet. Each guest is emailed once.
function sendTickets_(cfg, force) {
  if (!force) { var w = sendWindow_(cfg); if (!w.open) return w.msg; }
  // One sender at a time (manual click and the 10-minute timer can't both send).
  var mutex = LockService.getDocumentLock();
  if (!mutex.tryLock(1000)) return 'Ticket emails are already being sent.';
  try {
    var gs = gate_().getSheetByName('Guests');
    var n = gs.getLastRow() - 1; if (n < 1) return 'No guests yet.';
    var aliasProblem = checkSender_(cfg); if (aliasProblem) return 'No ticket emails sent: ' + aliasProblem;
    var data = gs.getRange(2, 1, n, GUEST_HEADERS.length).getValues();
    var sent = 0, failed = 0, waiting = 0, later = 0, quota = MailApp.getRemainingDailyQuota();
    var lock = LockService.getScriptLock();
    for (var i = 0; i < data.length; i++) {
      var r = data[i];
      if (status_(r) !== 'ok' || r[G['Ticket emailed']] || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(String(r[G['Email']]))) continue;
      if (sent >= quota) { waiting++; continue; }
      if (Date.now() - START_ > SEND_BUDGET_MS) { later++; continue; }
      var cell, note = null;
      try { sendTicketEmail_(cfg, r, String(r[G['Email']])); cell = fmt_(Date.now()); sent++; }
      catch (e) { cell = ''; note = 'Email failed: ' + e.message; failed++; }
      // Short lock per write so gate phones syncing at the same time are never held up.
      lock.waitLock(20000);
      try {
        gs.getRange(i + 2, G['Ticket emailed'] + 1).setValue(cell);
        if (note) gs.getRange(i + 2, G['Notes'] + 1).setValue(note);
      } finally { lock.releaseLock(); }
    }
  } finally { mutex.releaseLock(); }
  return sent + ' ticket emails sent' + (failed ? ', ' + failed + ' failed (see Notes)' : '')
    + (later ? ', ' + later + ' more go out in the next run (within 5 minutes)' : '')
    + (waiting ? ', ' + waiting + ' waiting for tomorrow (Google\'s daily email limit reached)' : '') + '.'
    + (sent && pdf_(cfg).warn ? ' ' + pdf_(cfg).warn : '');
}

function sendTestEmail() {
  var ui = SpreadsheetApp.getUi(), cfg = settings_();
  var r = ui.prompt('Test ticket email', 'Send a sample ticket to which email address?', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK || !r.getResponseText().trim()) return;
  var row = GUEST_HEADERS.map(function () { return ''; });
  row[G['Code']] = (cfg['Code prefix'] || 'LYM') + '-TEST123'; row[G['Name']] = 'Test Guest'; row[G['Type']] = 'Guest';
  row[G['Approved']] = 'Yes'; row[G['Paid']] = 'Yes';
  fillLinks_(row, cfg);
  sendTicketEmail_(cfg, row, r.getResponseText().trim());
  var pdf = pdf_(cfg);
  if (pdf.warn) ui.alert('Test email sent, but without the PDF.\n\n' + pdf.warn);
  else toast_('Test email sent' + (pdf.blob ? ' with ' + pdf.blob.getName() : '') + '. This test code will not open the gate.');
}

function sendTicketEmail_(cfg, r, to) {
  var name = String(r[G['Name']]), first = name.split(' ')[0], ev = cfg['Event name'] || '';
  var code = String(r[G['Code']]), link = r[G['Ticket link']];
  var fill = function (t) { return String(t).replace(/\{first\}/g, first).replace(/\{name\}/g, name).replace(/\{event\}/g, ev); };
  var qr = qrcode(0, 'M'); qr.addData(code); qr.make();
  var gif = Utilities.newBlob(Utilities.base64Decode(qr.createDataURL(6, 0).split(',')[1]), 'image/gif', 'ticket-qr.gif');
  var site = String(cfg['Site link'] || ''); if (site && site.slice(-1) !== '/') site += '/';
  var esc = function (s) { return String(s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); };
  // Lymm's poster (brand/mail7-*.jpg, made by tools/make-email-poster.py from their PDF), cut into slices so it holds together in every
  // email app. The middle slice is a background behind the guest's own QR and name. The poster is the ticket guests
  // screenshot, so it shows only the QR and the name; the message and the location are in the email body.
  // Older emails use brand/mail4-*: keep those files so emails already sent still show.
  var B = site + 'brand/';
  // Lymm's message, shown as text above the poster.
  var INTRO = 'You\'re in! Get ready for a night to remember.';
  var LEAD = ['This is your official entrance ticket. Please have it screenshotted and ready upon arrival.',
    'We ask you to please follow the guidelines below to ensure a smooth entry:'];
  var RULES = ['Your barcode is unique and valid for one-time use only.', 'Present your barcode at the entrance gate.',
    'A valid ID is required for entry.', 'Your ticket is personal and non-transferable.',
    'Sharing the event location or your barcode with anyone else will result in automatic blacklisting.'];
  var OUTRO = ['Respect the space, enjoy the music, embrace the vibe, and most importantly, HAVE FUN!', 'See you on the dance floor!'];
  var LOCATION = 'https://maps.app.goo.gl/SXgK2C3LaxhaaQ9t5?g_st=ipc';
  var F = 'font-family:Helvetica,Arial,sans-serif;';
  var R = 'font-family:\'Arial Rounded MT Bold\',\'Trebuchet MS\',Helvetica,Arial,sans-serif;font-weight:bold;color:#c9af97;';
  // Name, code and "link" in Lymm's font (DynaPuff). Email apps like Gmail can't load fonts, so each letter is a tiny
  // transparent image (brand/g/, made by tools/make-glyphs.py). A line with a character we have no image for
  // (e.g. Arabic) falls back to plain text.
  var glyph = function (ch, k) {
    var w = Math.max(1, Math.round(GLYPHS[ch] * k)), h = Math.round(GLYPH_H * k);
    return '<img src="' + B + 'g/' + ch.charCodeAt(0).toString(16) + '.png" width="' + w + '" height="' + h + '" alt="' + esc(ch) + '" style="display:inline-block;vertical-align:top;width:' + w + 'px;height:' + h + 'px;border:0">';
  };
  var line = function (text, gap) {
    var t = String(text).toLowerCase().replace(/\s+/g, ' ').trim();
    var ok = t.split('').every(function (ch) { return GLYPHS.hasOwnProperty(ch); });
    if (!ok) return '<div style="' + R + 'font-size:17px;line-height:' + GLYPH_H + 'px;margin-top:' + gap + 'px">' + esc(text) + '</div>';
    // Long names are drawn smaller so they stay on one line (or two at most) inside the 200px panel.
    var width = t.split('').reduce(function (n, ch) { return n + GLYPHS[ch]; }, 0), k = Math.max(0.62, Math.min(1, 186 / width));
    var g = function (ch) { return glyph(ch, k); };
    return '<div style="font-size:0;line-height:0;margin-top:' + gap + 'px">' +
      t.split(' ').map(function (w) { return '<span style="white-space:nowrap">' + w.split('').map(g).join('') + '</span>'; }).join(g(' ')) + '</div>';
  };
  // The QR row: widths of its three cells and their images (tools/make-email-poster.py).
  var COLS = [200, 200, 200], ROWIMG = 'mail7';
  var img = function (f, w, h, alt) { return '<img src="' + B + f + '" width="' + w + '" height="' + h + '" alt="' + esc(alt || '') + '" style="display:block;width:' + w + 'px;height:' + h + 'px;border:0">'; };
  var html =
    '<div style="background:#0d0d0d;padding:0;margin:0">' +
    '<table role="presentation" width="600" cellpadding="0" cellspacing="0" border="0" align="center" style="width:600px;background:#0d0d0d;border-collapse:collapse">' +
    '<tr><td colspan="3" style="padding:26px 24px 24px;' + F + 'color:#dccfb4;font-size:15px;line-height:1.55">' +
    '<div style="font-size:22px;font-weight:800;line-height:1.25;margin-bottom:12px">' + esc(INTRO) + ' &#129417;</div>' +
    LEAD.map(function (t) { return '<div style="margin-bottom:12px">' + esc(t) + '</div>'; }).join('') +
    '<ul style="margin:0 0 12px;padding:0 0 0 22px">' + RULES.map(function (t) { return '<li style="margin:0 0 6px">' + esc(t) + '</li>'; }).join('') + '</ul>' +
    OUTRO.map(function (t) { return '<div style="margin-bottom:12px">' + esc(t) + '</div>'; }).join('') +
    '<div style="margin-top:18px"><b>Location:</b> <a href="' + LOCATION + '" style="color:#e7d7b3;word-break:break-all">' + esc(LOCATION) + '</a></div>' +
    '</td></tr>' +
    // The screenshot reminder in Lymm's font (an image, because email apps can't load fonts), just above the ticket.
    '<tr><td colspan="3" align="center" style="padding:6px 0 18px;line-height:0;text-align:center"><img src="' + B + 'mail5-screenshot.png" width="312" height="42" alt="SCREENSHOT THIS IMAGE, THERE MAY BE NO SIGNAL AT THE ENTRANCE" style="display:inline-block;width:312px;height:42px;border:0"></td></tr>' +
    '<tr><td colspan="3" style="padding:0;line-height:0">' + img('mail7-top.jpg', 600, 136, 'Lymm') + '</td></tr>' +
    // Every cell in this row is exactly 280px tall with no padding, so the three pieces line up in Gmail too.
    '<tr>' +
    '<td width="' + COLS[0] + '" height="280" valign="top" bgcolor="#151515" style="width:' + COLS[0] + 'px;height:280px;padding:0;line-height:0;font-size:0">' + img(ROWIMG + '-left.jpg', COLS[0], 280) + '</td>' +
    '<td width="200" height="280" valign="top" align="center" bgcolor="#151515" background="' + B + ROWIMG + '-mid.jpg" style="width:200px;height:280px;padding:0;text-align:center;background:#151515 url(' + B + ROWIMG + '-mid.jpg) top left / 200px 280px no-repeat">' +
      '<div style="height:14px;line-height:14px;font-size:1px">&nbsp;</div>' +
      '<div style="background:#e7d7b3;padding:8px;display:inline-block;line-height:0"><img src="cid:qr" alt="' + esc(code) + '" width="135" height="135" style="display:block;width:135px;height:135px;border:0"></div>' +
      line(name, 12) +
    '</td>' +
    '<td width="' + COLS[2] + '" height="280" valign="top" bgcolor="#151515" style="width:' + COLS[2] + 'px;height:280px;padding:0;line-height:0;font-size:0">' + img(ROWIMG + '-right.jpg', COLS[2], 280) + '</td>' +
    '</tr>' +
    '<tr><td colspan="3" style="padding:0;line-height:0">' + img('mail7-bottom.jpg', 600, 334) + '</td></tr>' +
    '<tr><td colspan="3" align="center" style="padding:16px 24px 24px;' + F + 'color:#a89d88;font-size:13px;line-height:1.5;text-align:center">' +
    '<div style="line-height:0;margin-bottom:14px"><img src="' + B + 'mail4-onetime.png" width="169" height="18" alt="ONE TIME USE BARCODE" style="display:inline-block;width:169px;height:18px;border:0"></div>' +
    (link ? '<a href="' + link + '" style="color:#a89d88">Open your ticket in the browser</a>' : '') +
    '</td></tr></table></div>';
  var plain = INTRO + '\n\n' + LEAD.join('\n\n') + '\n\n' + RULES.map(function (t) { return '* ' + t; }).join('\n') + '\n\n' + OUTRO.join('\n\n') + '\n\nLocation: ' + LOCATION + '\n\nScreenshot your ticket, there may be no signal at the entrance.\nYour entry code: ' + code + ' (one-time use)\n' + (link ? 'Your ticket: ' + link + '\n' : '');
  var opts = { htmlBody: html, inlineImages: { qr: gif }, name: cfg['Email sender name'] || 'Lymm' };
  var pdf = pdf_(cfg); if (pdf.blob) opts.attachments = [pdf.blob];
  if (cfg['Reply-to address']) opts.replyTo = cfg['Reply-to address'];
  var from = String(cfg['Send from address'] || '').trim().toLowerCase();
  if (from && from !== ownAddress_()) {
    var problem = checkSender_(cfg); if (problem) throw new Error(problem);
    opts.from = from;
    GmailApp.sendEmail(to, fill(cfg['Email subject'] || 'Your ticket for {event}'), plain, opts);
  } else {
    MailApp.sendEmail(to, fill(cfg['Email subject'] || 'Your ticket for {event}'), plain, opts);
  }
}

// Returns why tickets can't be sent from the "Send from address", or '' when it's fine (or empty).
function checkSender_(cfg) {
  var from = String(cfg['Send from address'] || '').trim().toLowerCase();
  if (!from || from === ownAddress_()) return ''; // the account running the script needs no alias
  var aliases = GmailApp.getAliases().map(function (a) { return a.toLowerCase(); });
  return aliases.indexOf(from) >= 0 ? '' : '"' + from + '" is not set up in this Gmail under Settings > Accounts > Send mail as. Set it up, or empty "Send from address" in Settings.';
}

function ownAddress_() { try { return String(Session.getEffectiveUser().getEmail() || '').toLowerCase(); } catch (e) { return ''; } }

// The PDF from "PDF attachment" in Settings, read from Drive once per run. Returns { blob, warn }: blob is null when
// there is no PDF; warn says why a PDF that was set could not be attached (tickets then go out without it).
var PDF_;
function pdf_(cfg) {
  if (PDF_) return PDF_;
  var link = String(cfg['PDF attachment'] || '').trim();
  if (!link) return (PDF_ = { blob: null, warn: '' });
  var m = link.match(/\/d\/([-\w]{20,})/) || link.match(/[?&]id=([-\w]{20,})/) || link.match(/^([-\w]{20,})$/);
  var warn = '';
  try {
    if (!m) throw new Error('that is not a Google Drive link');
    var f = DriveApp.getFileById(m[1]);
    if (f.getSize() > 20 * 1024 * 1024) throw new Error('the file is over 20 MB, too big to email');
    var blob = f.getMimeType() === MimeType.PDF ? f.getBlob() : f.getAs(MimeType.PDF);
    blob.setName(String(f.getName()).replace(/\.pdf$/i, '') + '.pdf');
    PDF_ = { blob: blob, warn: '' };
  } catch (e) {
    warn = 'The PDF in Settings ("PDF attachment") could not be attached: ' + e.message + '. Check the link, and that the file is in this account\'s Drive.';
    PDF_ = { blob: null, warn: warn };
  }
  settingNote_('PDF attachment', warn ? fmt_(Date.now()) + ': ' + warn : '');
  return PDF_;
}
// Puts a note on a Settings value cell (or clears it), so a problem in an automatic run is visible in the sheet.
function settingNote_(name, note) {
  try {
    var s = gate_().getSheetByName('Settings'), names = s.getRange(1, 1, s.getLastRow(), 1).getValues();
    for (var i = 0; i < names.length; i++) if (names[i][0] === name) {
      var c = s.getRange(i + 1, 2);
      if (note || c.getNote()) c.setNote(note);
      return;
    }
  } catch (e) { Logger.log('settingNote_: ' + e.message); }
}

/* ---------------- Automatic updates ---------------- */
// Three triggers: an edit in Lymm's sheet (e.g. Paid ticked) pulls the list and emails the ticket at once;
// an edit in our Guests tab emails any guest who just became Ready; a 5-minute timer catches new form sign-ups
// and anything an edit trigger missed.
var AUTO_HANDLERS = ['autoRun', 'onAnyEdit'];
function autoOn() {
  autoOff_();
  var cfg = settings_(), ss = gate_();
  PropertiesService.getScriptProperties().setProperty('GATE_SHEET_ID', ss.getId());
  ScriptApp.newTrigger('autoRun').timeBased().everyMinutes(5).create();
  ScriptApp.newTrigger('onAnyEdit').forSpreadsheet(ss).onEdit().create();
  var instant = '';
  if (cfg['Lymm sheet link']) {
    try {
      var src = SpreadsheetApp.openByUrl(cfg['Lymm sheet link']);
      if (src.getId() !== ss.getId()) {
        ScriptApp.newTrigger('onAnyEdit').forSpreadsheet(src).onEdit().create();
        ScriptApp.newTrigger('autoRun').forSpreadsheet(src).onFormSubmit().create();
      }
      instant = ' Changes in Lymm\'s sheet are picked up instantly.';
    } catch (e) { instant = ' Could not watch Lymm\'s sheet live (' + e.message + '), so their changes arrive within 5 minutes.'; }
  }
  toast_('Automatic updates on: the sheet pulls Lymm\'s list every 5 minutes.' + instant
    + (String(cfg['Email tickets']).toLowerCase() === 'on' ? ' ' + (sendWindow_(cfg).msg || 'Tickets are emailed as soon as a guest is marked paid.') : ' Ticket emails are Off in Settings.'));
}
function autoOff() { autoOff_(); toast_('Automatic updates off.'); }
function autoOff_() { ScriptApp.getProjectTriggers().forEach(function (t) { if (AUTO_HANDLERS.indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t); }); }
function autoRun() { importGuests(); }

// Installable edit trigger (not the simple onEdit, which isn't allowed to send email).
function onAnyEdit(e) {
  var ss = e && e.source;
  if (!ss) return;
  if (ss.getId() !== gate_().getId()) { importGuests(); return; } // an edit in Lymm's sheet
  var s = e.range.getSheet(), cfg = settings_();
  if (cfg['Lymm sheet tab'] && s.getName() === cfg['Lymm sheet tab']) { importGuests(); return; } // test list kept in this file
  if (s.getName() !== 'Guests' || e.range.getRow() < 2) return;
  var c = e.range.getColumn(), last = c + e.range.getNumColumns() - 1;
  var watch = [G['Approved'], G['Paid'], G['Notes'], G['Email']].map(function (x) { return x + 1; });
  if (!watch.some(function (w) { return w >= c && w <= last; })) return;
  if (String(cfg['Email tickets']).toLowerCase() !== 'on') return;
  // Make sure the edited rows' status is up to date before sending (the simple onEdit may not have run yet).
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var rg = s.getRange(e.range.getRow(), 1, e.range.getNumRows(), GUEST_HEADERS.length), rows = rg.getValues();
    rows.forEach(function (r) { if (r[G['Code']]) fillLinks_(r, cfg); });
    rg.setValues(rows);
  } finally { lock.releaseLock(); }
  toast_(sendTickets_(cfg));
}
function addMissingSettings_(s) {
  var have = {}; s.getRange(1, 1, s.getLastRow(), 1).getValues().forEach(function (v) { have[v[0]] = 1; });
  var add = SETTINGS.filter(function (x) { return !have[x[0]]; });
  if (add.length) {
    var at = s.getLastRow() + 1;
    s.getRange(at, 2, add.length, 1).setNumberFormat('@'); // keep dates as typed
    s.getRange(at, 1, add.length, 3).setValues(add);
  }
}

function fillLinks_(r, cfg) {
  var st = status_(r);
  r[G['Gate status']] = { ok: 'Ready', unpaid: 'Not paid', unapproved: 'Not approved', cancelled: 'Cancelled' }[st];
  var site = String(cfg['Site link'] || '');
  if (st === 'ok' && site) {
    if (site.slice(-1) !== '/') site += '/';
    var link = site + 't.html#' + r[G['Code']] + '/' + encodeURIComponent(r[G['Name']]);
    r[G['Ticket link']] = link;
  } else { r[G['Ticket link']] = ''; }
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
  var ss = gate_();
  var gs = ss.getSheetByName('Guests'), ls = ss.getSheetByName('Check-ins');
  var done = [], dupes = [], marks = [];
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
            if (r[G['Source key']]) marks.push({ key: r[G['Source key']], on: true });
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
            if (r[G['Source key']]) marks.push({ key: r[G['Source key']], on: false });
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
  // Outside the lock, and never allowed to break a gate sync.
  try { markCheckIns_(settings_(), marks); } catch (err) { Logger.log('Check-in write-back failed: ' + err.message); }
  var guests = data.filter(function (r) { return r[G['Code']] && r[G['Name']]; }).map(function (r) {
    return [String(r[G['Code']]).toUpperCase(), String(r[G['Name']]), String(r[G['Phone']]), String(r[G['Type']]), status_(r),
      Number(r[G['In (ms)']]) || 0, String(r[G['Checked in by']])];
  });
  return { ok: true, done: done, dupes: dupes, guests: guests, at: Date.now() };
}

/* ---------------- Helpers ---------------- */
function showTotals() {
  var gs = gate_().getSheetByName('Guests');
  var data = gs.getLastRow() > 1 ? gs.getRange(2, 1, gs.getLastRow() - 1, GUEST_HEADERS.length).getValues() : [];
  var ready = 0, inside = 0, notPaid = 0, notAppr = 0;
  data.forEach(function (r) { var s = status_(r); if (s === 'ok') ready++; if (s === 'unpaid') notPaid++; if (s === 'unapproved') notAppr++; if (r[G['In (ms)']]) inside++; });
  SpreadsheetApp.getUi().alert('Checked in: ' + inside + ' of ' + ready + ' ready guests\nNot paid: ' + notPaid + '\nNot approved: ' + notAppr);
}
function settings_() {
  var s = gate_().getSheetByName('Settings');
  if (!s) throw new Error('Run Gate > Set up this sheet first.');
  addMissingSettings_(s);
  var rg = s.getRange(2, 1, Math.max(1, s.getLastRow() - 1), 2), raw = rg.getValues();
  var o = { _raw: {} }; rg.getDisplayValues().forEach(function (r, i) { o[r[0]] = String(r[1]).trim(); o._raw[r[0]] = raw[i][1]; });
  return o;
}
// The gate spreadsheet, also when a trigger from Lymm's sheet is running.
var GATE_SS_;
function gate_() {
  if (GATE_SS_) return GATE_SS_;
  var id = PropertiesService.getScriptProperties().getProperty('GATE_SHEET_ID');
  return (GATE_SS_ = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActive());
}
function sheet_(name, headers) {
  var ss = gate_(), s = ss.getSheetByName(name) || ss.insertSheet(name);
  if (s.getLastRow() === 0) {
    s.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    s.setFrozenRows(1);
  }
  return s;
}
function fmt_(ms) { return Utilities.formatDate(new Date(Number(ms)), TZ, 'EEE d MMM HH:mm'); }
function toast_(m) { try { gate_().toast(m, 'Gate', 8); } catch (e) { Logger.log(m); } }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }


/* ======== QR code library (qrcode-generator by Kazuhiko Arase, MIT licence). Do not edit. ======== */
//---------------------------------------------------------------------
//
// QR Code Generator for JavaScript
//
// Copyright (c) 2009 Kazuhiko Arase
//
// URL: http://www.d-project.com/
//
// Licensed under the MIT license:
//  http://www.opensource.org/licenses/mit-license.php
//
// The word 'QR Code' is registered trademark of
// DENSO WAVE INCORPORATED
//  http://www.denso-wave.com/qrcode/faqpatent-e.html
//
//---------------------------------------------------------------------

var qrcode = function() {

  //---------------------------------------------------------------------
  // qrcode
  //---------------------------------------------------------------------

  /**
   * qrcode
   * @param typeNumber 1 to 40
   * @param errorCorrectionLevel 'L','M','Q','H'
   */
  var qrcode = function(typeNumber, errorCorrectionLevel) {

    var PAD0 = 0xEC;
    var PAD1 = 0x11;

    var _typeNumber = typeNumber;
    var _errorCorrectionLevel = QRErrorCorrectionLevel[errorCorrectionLevel];
    var _modules = null;
    var _moduleCount = 0;
    var _dataCache = null;
    var _dataList = [];

    var _this = {};

    var makeImpl = function(test, maskPattern) {

      _moduleCount = _typeNumber * 4 + 17;
      _modules = function(moduleCount) {
        var modules = new Array(moduleCount);
        for (var row = 0; row < moduleCount; row += 1) {
          modules[row] = new Array(moduleCount);
          for (var col = 0; col < moduleCount; col += 1) {
            modules[row][col] = null;
          }
        }
        return modules;
      }(_moduleCount);

      setupPositionProbePattern(0, 0);
      setupPositionProbePattern(_moduleCount - 7, 0);
      setupPositionProbePattern(0, _moduleCount - 7);
      setupPositionAdjustPattern();
      setupTimingPattern();
      setupTypeInfo(test, maskPattern);

      if (_typeNumber >= 7) {
        setupTypeNumber(test);
      }

      if (_dataCache == null) {
        _dataCache = createData(_typeNumber, _errorCorrectionLevel, _dataList);
      }

      mapData(_dataCache, maskPattern);
    };

    var setupPositionProbePattern = function(row, col) {

      for (var r = -1; r <= 7; r += 1) {

        if (row + r <= -1 || _moduleCount <= row + r) continue;

        for (var c = -1; c <= 7; c += 1) {

          if (col + c <= -1 || _moduleCount <= col + c) continue;

          if ( (0 <= r && r <= 6 && (c == 0 || c == 6) )
              || (0 <= c && c <= 6 && (r == 0 || r == 6) )
              || (2 <= r && r <= 4 && 2 <= c && c <= 4) ) {
            _modules[row + r][col + c] = true;
          } else {
            _modules[row + r][col + c] = false;
          }
        }
      }
    };

    var getBestMaskPattern = function() {

      var minLostPoint = 0;
      var pattern = 0;

      for (var i = 0; i < 8; i += 1) {

        makeImpl(true, i);

        var lostPoint = QRUtil.getLostPoint(_this);

        if (i == 0 || minLostPoint > lostPoint) {
          minLostPoint = lostPoint;
          pattern = i;
        }
      }

      return pattern;
    };

    var setupTimingPattern = function() {

      for (var r = 8; r < _moduleCount - 8; r += 1) {
        if (_modules[r][6] != null) {
          continue;
        }
        _modules[r][6] = (r % 2 == 0);
      }

      for (var c = 8; c < _moduleCount - 8; c += 1) {
        if (_modules[6][c] != null) {
          continue;
        }
        _modules[6][c] = (c % 2 == 0);
      }
    };

    var setupPositionAdjustPattern = function() {

      var pos = QRUtil.getPatternPosition(_typeNumber);

      for (var i = 0; i < pos.length; i += 1) {

        for (var j = 0; j < pos.length; j += 1) {

          var row = pos[i];
          var col = pos[j];

          if (_modules[row][col] != null) {
            continue;
          }

          for (var r = -2; r <= 2; r += 1) {

            for (var c = -2; c <= 2; c += 1) {

              if (r == -2 || r == 2 || c == -2 || c == 2
                  || (r == 0 && c == 0) ) {
                _modules[row + r][col + c] = true;
              } else {
                _modules[row + r][col + c] = false;
              }
            }
          }
        }
      }
    };

    var setupTypeNumber = function(test) {

      var bits = QRUtil.getBCHTypeNumber(_typeNumber);

      for (var i = 0; i < 18; i += 1) {
        var mod = (!test && ( (bits >> i) & 1) == 1);
        _modules[Math.floor(i / 3)][i % 3 + _moduleCount - 8 - 3] = mod;
      }

      for (var i = 0; i < 18; i += 1) {
        var mod = (!test && ( (bits >> i) & 1) == 1);
        _modules[i % 3 + _moduleCount - 8 - 3][Math.floor(i / 3)] = mod;
      }
    };

    var setupTypeInfo = function(test, maskPattern) {

      var data = (_errorCorrectionLevel << 3) | maskPattern;
      var bits = QRUtil.getBCHTypeInfo(data);

      // vertical
      for (var i = 0; i < 15; i += 1) {

        var mod = (!test && ( (bits >> i) & 1) == 1);

        if (i < 6) {
          _modules[i][8] = mod;
        } else if (i < 8) {
          _modules[i + 1][8] = mod;
        } else {
          _modules[_moduleCount - 15 + i][8] = mod;
        }
      }

      // horizontal
      for (var i = 0; i < 15; i += 1) {

        var mod = (!test && ( (bits >> i) & 1) == 1);

        if (i < 8) {
          _modules[8][_moduleCount - i - 1] = mod;
        } else if (i < 9) {
          _modules[8][15 - i - 1 + 1] = mod;
        } else {
          _modules[8][15 - i - 1] = mod;
        }
      }

      // fixed module
      _modules[_moduleCount - 8][8] = (!test);
    };

    var mapData = function(data, maskPattern) {

      var inc = -1;
      var row = _moduleCount - 1;
      var bitIndex = 7;
      var byteIndex = 0;
      var maskFunc = QRUtil.getMaskFunction(maskPattern);

      for (var col = _moduleCount - 1; col > 0; col -= 2) {

        if (col == 6) col -= 1;

        while (true) {

          for (var c = 0; c < 2; c += 1) {

            if (_modules[row][col - c] == null) {

              var dark = false;

              if (byteIndex < data.length) {
                dark = ( ( (data[byteIndex] >>> bitIndex) & 1) == 1);
              }

              var mask = maskFunc(row, col - c);

              if (mask) {
                dark = !dark;
              }

              _modules[row][col - c] = dark;
              bitIndex -= 1;

              if (bitIndex == -1) {
                byteIndex += 1;
                bitIndex = 7;
              }
            }
          }

          row += inc;

          if (row < 0 || _moduleCount <= row) {
            row -= inc;
            inc = -inc;
            break;
          }
        }
      }
    };

    var createBytes = function(buffer, rsBlocks) {

      var offset = 0;

      var maxDcCount = 0;
      var maxEcCount = 0;

      var dcdata = new Array(rsBlocks.length);
      var ecdata = new Array(rsBlocks.length);

      for (var r = 0; r < rsBlocks.length; r += 1) {

        var dcCount = rsBlocks[r].dataCount;
        var ecCount = rsBlocks[r].totalCount - dcCount;

        maxDcCount = Math.max(maxDcCount, dcCount);
        maxEcCount = Math.max(maxEcCount, ecCount);

        dcdata[r] = new Array(dcCount);

        for (var i = 0; i < dcdata[r].length; i += 1) {
          dcdata[r][i] = 0xff & buffer.getBuffer()[i + offset];
        }
        offset += dcCount;

        var rsPoly = QRUtil.getErrorCorrectPolynomial(ecCount);
        var rawPoly = qrPolynomial(dcdata[r], rsPoly.getLength() - 1);

        var modPoly = rawPoly.mod(rsPoly);
        ecdata[r] = new Array(rsPoly.getLength() - 1);
        for (var i = 0; i < ecdata[r].length; i += 1) {
          var modIndex = i + modPoly.getLength() - ecdata[r].length;
          ecdata[r][i] = (modIndex >= 0)? modPoly.getAt(modIndex) : 0;
        }
      }

      var totalCodeCount = 0;
      for (var i = 0; i < rsBlocks.length; i += 1) {
        totalCodeCount += rsBlocks[i].totalCount;
      }

      var data = new Array(totalCodeCount);
      var index = 0;

      for (var i = 0; i < maxDcCount; i += 1) {
        for (var r = 0; r < rsBlocks.length; r += 1) {
          if (i < dcdata[r].length) {
            data[index] = dcdata[r][i];
            index += 1;
          }
        }
      }

      for (var i = 0; i < maxEcCount; i += 1) {
        for (var r = 0; r < rsBlocks.length; r += 1) {
          if (i < ecdata[r].length) {
            data[index] = ecdata[r][i];
            index += 1;
          }
        }
      }

      return data;
    };

    var createData = function(typeNumber, errorCorrectionLevel, dataList) {

      var rsBlocks = QRRSBlock.getRSBlocks(typeNumber, errorCorrectionLevel);

      var buffer = qrBitBuffer();

      for (var i = 0; i < dataList.length; i += 1) {
        var data = dataList[i];
        buffer.put(data.getMode(), 4);
        buffer.put(data.getLength(), QRUtil.getLengthInBits(data.getMode(), typeNumber) );
        data.write(buffer);
      }

      // calc num max data.
      var totalDataCount = 0;
      for (var i = 0; i < rsBlocks.length; i += 1) {
        totalDataCount += rsBlocks[i].dataCount;
      }

      if (buffer.getLengthInBits() > totalDataCount * 8) {
        throw 'code length overflow. ('
          + buffer.getLengthInBits()
          + '>'
          + totalDataCount * 8
          + ')';
      }

      // end code
      if (buffer.getLengthInBits() + 4 <= totalDataCount * 8) {
        buffer.put(0, 4);
      }

      // padding
      while (buffer.getLengthInBits() % 8 != 0) {
        buffer.putBit(false);
      }

      // padding
      while (true) {

        if (buffer.getLengthInBits() >= totalDataCount * 8) {
          break;
        }
        buffer.put(PAD0, 8);

        if (buffer.getLengthInBits() >= totalDataCount * 8) {
          break;
        }
        buffer.put(PAD1, 8);
      }

      return createBytes(buffer, rsBlocks);
    };

    _this.addData = function(data, mode) {

      mode = mode || 'Byte';

      var newData = null;

      switch(mode) {
      case 'Numeric' :
        newData = qrNumber(data);
        break;
      case 'Alphanumeric' :
        newData = qrAlphaNum(data);
        break;
      case 'Byte' :
        newData = qr8BitByte(data);
        break;
      case 'Kanji' :
        newData = qrKanji(data);
        break;
      default :
        throw 'mode:' + mode;
      }

      _dataList.push(newData);
      _dataCache = null;
    };

    _this.isDark = function(row, col) {
      if (row < 0 || _moduleCount <= row || col < 0 || _moduleCount <= col) {
        throw row + ',' + col;
      }
      return _modules[row][col];
    };

    _this.getModuleCount = function() {
      return _moduleCount;
    };

    _this.make = function() {
      if (_typeNumber < 1) {
        var typeNumber = 1;

        for (; typeNumber < 40; typeNumber++) {
          var rsBlocks = QRRSBlock.getRSBlocks(typeNumber, _errorCorrectionLevel);
          var buffer = qrBitBuffer();

          for (var i = 0; i < _dataList.length; i++) {
            var data = _dataList[i];
            buffer.put(data.getMode(), 4);
            buffer.put(data.getLength(), QRUtil.getLengthInBits(data.getMode(), typeNumber) );
            data.write(buffer);
          }

          var totalDataCount = 0;
          for (var i = 0; i < rsBlocks.length; i++) {
            totalDataCount += rsBlocks[i].dataCount;
          }

          if (buffer.getLengthInBits() <= totalDataCount * 8) {
            break;
          }
        }

        _typeNumber = typeNumber;
      }

      makeImpl(false, getBestMaskPattern() );
    };

    _this.createTableTag = function(cellSize, margin) {

      cellSize = cellSize || 2;
      margin = (typeof margin == 'undefined')? cellSize * 4 : margin;

      var qrHtml = '';

      qrHtml += '<table style="';
      qrHtml += ' border-width: 0px; border-style: none;';
      qrHtml += ' border-collapse: collapse;';
      qrHtml += ' padding: 0px; margin: ' + margin + 'px;';
      qrHtml += '">';
      qrHtml += '<tbody>';

      for (var r = 0; r < _this.getModuleCount(); r += 1) {

        qrHtml += '<tr>';

        for (var c = 0; c < _this.getModuleCount(); c += 1) {
          qrHtml += '<td style="';
          qrHtml += ' border-width: 0px; border-style: none;';
          qrHtml += ' border-collapse: collapse;';
          qrHtml += ' padding: 0px; margin: 0px;';
          qrHtml += ' width: ' + cellSize + 'px;';
          qrHtml += ' height: ' + cellSize + 'px;';
          qrHtml += ' background-color: ';
          qrHtml += _this.isDark(r, c)? '#000000' : '#ffffff';
          qrHtml += ';';
          qrHtml += '"/>';
        }

        qrHtml += '</tr>';
      }

      qrHtml += '</tbody>';
      qrHtml += '</table>';

      return qrHtml;
    };

    _this.createSvgTag = function(cellSize, margin, alt, title) {

      var opts = {};
      if (typeof arguments[0] == 'object') {
        // Called by options.
        opts = arguments[0];
        // overwrite cellSize and margin.
        cellSize = opts.cellSize;
        margin = opts.margin;
        alt = opts.alt;
        title = opts.title;
      }

      cellSize = cellSize || 2;
      margin = (typeof margin == 'undefined')? cellSize * 4 : margin;

      // Compose alt property surrogate
      alt = (typeof alt === 'string') ? {text: alt} : alt || {};
      alt.text = alt.text || null;
      alt.id = (alt.text) ? alt.id || 'qrcode-description' : null;

      // Compose title property surrogate
      title = (typeof title === 'string') ? {text: title} : title || {};
      title.text = title.text || null;
      title.id = (title.text) ? title.id || 'qrcode-title' : null;

      var size = _this.getModuleCount() * cellSize + margin * 2;
      var c, mc, r, mr, qrSvg='', rect;

      rect = 'l' + cellSize + ',0 0,' + cellSize +
        ' -' + cellSize + ',0 0,-' + cellSize + 'z ';

      qrSvg += '<svg version="1.1" xmlns="http://www.w3.org/2000/svg"';
      qrSvg += !opts.scalable ? ' width="' + size + 'px" height="' + size + 'px"' : '';
      qrSvg += ' viewBox="0 0 ' + size + ' ' + size + '" ';
      qrSvg += ' preserveAspectRatio="xMinYMin meet"';
      qrSvg += (title.text || alt.text) ? ' role="img" aria-labelledby="' +
          escapeXml([title.id, alt.id].join(' ').trim() ) + '"' : '';
      qrSvg += '>';
      qrSvg += (title.text) ? '<title id="' + escapeXml(title.id) + '">' +
          escapeXml(title.text) + '</title>' : '';
      qrSvg += (alt.text) ? '<description id="' + escapeXml(alt.id) + '">' +
          escapeXml(alt.text) + '</description>' : '';
      qrSvg += '<rect width="100%" height="100%" fill="white" cx="0" cy="0"/>';
      qrSvg += '<path d="';

      for (r = 0; r < _this.getModuleCount(); r += 1) {
        mr = r * cellSize + margin;
        for (c = 0; c < _this.getModuleCount(); c += 1) {
          if (_this.isDark(r, c) ) {
            mc = c*cellSize+margin;
            qrSvg += 'M' + mc + ',' + mr + rect;
          }
        }
      }

      qrSvg += '" stroke="transparent" fill="black"/>';
      qrSvg += '</svg>';

      return qrSvg;
    };

    _this.createDataURL = function(cellSize, margin) {

      cellSize = cellSize || 2;
      margin = (typeof margin == 'undefined')? cellSize * 4 : margin;

      var size = _this.getModuleCount() * cellSize + margin * 2;
      var min = margin;
      var max = size - margin;

      return createDataURL(size, size, function(x, y) {
        if (min <= x && x < max && min <= y && y < max) {
          var c = Math.floor( (x - min) / cellSize);
          var r = Math.floor( (y - min) / cellSize);
          return _this.isDark(r, c)? 0 : 1;
        } else {
          return 1;
        }
      } );
    };

    _this.createImgTag = function(cellSize, margin, alt) {

      cellSize = cellSize || 2;
      margin = (typeof margin == 'undefined')? cellSize * 4 : margin;

      var size = _this.getModuleCount() * cellSize + margin * 2;

      var img = '';
      img += '<img';
      img += '\u0020src="';
      img += _this.createDataURL(cellSize, margin);
      img += '"';
      img += '\u0020width="';
      img += size;
      img += '"';
      img += '\u0020height="';
      img += size;
      img += '"';
      if (alt) {
        img += '\u0020alt="';
        img += escapeXml(alt);
        img += '"';
      }
      img += '/>';

      return img;
    };

    var escapeXml = function(s) {
      var escaped = '';
      for (var i = 0; i < s.length; i += 1) {
        var c = s.charAt(i);
        switch(c) {
        case '<': escaped += '&lt;'; break;
        case '>': escaped += '&gt;'; break;
        case '&': escaped += '&amp;'; break;
        case '"': escaped += '&quot;'; break;
        default : escaped += c; break;
        }
      }
      return escaped;
    };

    var _createHalfASCII = function(margin) {
      var cellSize = 1;
      margin = (typeof margin == 'undefined')? cellSize * 2 : margin;

      var size = _this.getModuleCount() * cellSize + margin * 2;
      var min = margin;
      var max = size - margin;

      var y, x, r1, r2, p;

      var blocks = {
        '██': '█',
        '█ ': '▀',
        ' █': '▄',
        '  ': ' '
      };

      var blocksLastLineNoMargin = {
        '██': '▀',
        '█ ': '▀',
        ' █': ' ',
        '  ': ' '
      };

      var ascii = '';
      for (y = 0; y < size; y += 2) {
        r1 = Math.floor((y - min) / cellSize);
        r2 = Math.floor((y + 1 - min) / cellSize);
        for (x = 0; x < size; x += 1) {
          p = '█';

          if (min <= x && x < max && min <= y && y < max && _this.isDark(r1, Math.floor((x - min) / cellSize))) {
            p = ' ';
          }

          if (min <= x && x < max && min <= y+1 && y+1 < max && _this.isDark(r2, Math.floor((x - min) / cellSize))) {
            p += ' ';
          }
          else {
            p += '█';
          }

          // Output 2 characters per pixel, to create full square. 1 character per pixels gives only half width of square.
          ascii += (margin < 1 && y+1 >= max) ? blocksLastLineNoMargin[p] : blocks[p];
        }

        ascii += '\n';
      }

      if (size % 2 && margin > 0) {
        return ascii.substring(0, ascii.length - size - 1) + Array(size+1).join('▀');
      }

      return ascii.substring(0, ascii.length-1);
    };

    _this.createASCII = function(cellSize, margin) {
      cellSize = cellSize || 1;

      if (cellSize < 2) {
        return _createHalfASCII(margin);
      }

      cellSize -= 1;
      margin = (typeof margin == 'undefined')? cellSize * 2 : margin;

      var size = _this.getModuleCount() * cellSize + margin * 2;
      var min = margin;
      var max = size - margin;

      var y, x, r, p;

      var white = Array(cellSize+1).join('██');
      var black = Array(cellSize+1).join('  ');

      var ascii = '';
      var line = '';
      for (y = 0; y < size; y += 1) {
        r = Math.floor( (y - min) / cellSize);
        line = '';
        for (x = 0; x < size; x += 1) {
          p = 1;

          if (min <= x && x < max && min <= y && y < max && _this.isDark(r, Math.floor((x - min) / cellSize))) {
            p = 0;
          }

          // Output 2 characters per pixel, to create full square. 1 character per pixels gives only half width of square.
          line += p ? white : black;
        }

        for (r = 0; r < cellSize; r += 1) {
          ascii += line + '\n';
        }
      }

      return ascii.substring(0, ascii.length-1);
    };

    _this.renderTo2dContext = function(context, cellSize) {
      cellSize = cellSize || 2;
      var length = _this.getModuleCount();
      for (var row = 0; row < length; row++) {
        for (var col = 0; col < length; col++) {
          context.fillStyle = _this.isDark(row, col) ? 'black' : 'white';
          context.fillRect(col * cellSize, row * cellSize, cellSize, cellSize);
        }
      }
    }

    return _this;
  };

  //---------------------------------------------------------------------
  // qrcode.stringToBytes
  //---------------------------------------------------------------------

  qrcode.stringToBytesFuncs = {
    'default' : function(s) {
      var bytes = [];
      for (var i = 0; i < s.length; i += 1) {
        var c = s.charCodeAt(i);
        bytes.push(c & 0xff);
      }
      return bytes;
    }
  };

  qrcode.stringToBytes = qrcode.stringToBytesFuncs['default'];

  //---------------------------------------------------------------------
  // qrcode.createStringToBytes
  //---------------------------------------------------------------------

  /**
   * @param unicodeData base64 string of byte array.
   * [16bit Unicode],[16bit Bytes], ...
   * @param numChars
   */
  qrcode.createStringToBytes = function(unicodeData, numChars) {

    // create conversion map.

    var unicodeMap = function() {

      var bin = base64DecodeInputStream(unicodeData);
      var read = function() {
        var b = bin.read();
        if (b == -1) throw 'eof';
        return b;
      };

      var count = 0;
      var unicodeMap = {};
      while (true) {
        var b0 = bin.read();
        if (b0 == -1) break;
        var b1 = read();
        var b2 = read();
        var b3 = read();
        var k = String.fromCharCode( (b0 << 8) | b1);
        var v = (b2 << 8) | b3;
        unicodeMap[k] = v;
        count += 1;
      }
      if (count != numChars) {
        throw count + ' != ' + numChars;
      }

      return unicodeMap;
    }();

    var unknownChar = '?'.charCodeAt(0);

    return function(s) {
      var bytes = [];
      for (var i = 0; i < s.length; i += 1) {
        var c = s.charCodeAt(i);
        if (c < 128) {
          bytes.push(c);
        } else {
          var b = unicodeMap[s.charAt(i)];
          if (typeof b == 'number') {
            if ( (b & 0xff) == b) {
              // 1byte
              bytes.push(b);
            } else {
              // 2bytes
              bytes.push(b >>> 8);
              bytes.push(b & 0xff);
            }
          } else {
            bytes.push(unknownChar);
          }
        }
      }
      return bytes;
    };
  };

  //---------------------------------------------------------------------
  // QRMode
  //---------------------------------------------------------------------

  var QRMode = {
    MODE_NUMBER :    1 << 0,
    MODE_ALPHA_NUM : 1 << 1,
    MODE_8BIT_BYTE : 1 << 2,
    MODE_KANJI :     1 << 3
  };

  //---------------------------------------------------------------------
  // QRErrorCorrectionLevel
  //---------------------------------------------------------------------

  var QRErrorCorrectionLevel = {
    L : 1,
    M : 0,
    Q : 3,
    H : 2
  };

  //---------------------------------------------------------------------
  // QRMaskPattern
  //---------------------------------------------------------------------

  var QRMaskPattern = {
    PATTERN000 : 0,
    PATTERN001 : 1,
    PATTERN010 : 2,
    PATTERN011 : 3,
    PATTERN100 : 4,
    PATTERN101 : 5,
    PATTERN110 : 6,
    PATTERN111 : 7
  };

  //---------------------------------------------------------------------
  // QRUtil
  //---------------------------------------------------------------------

  var QRUtil = function() {

    var PATTERN_POSITION_TABLE = [
      [],
      [6, 18],
      [6, 22],
      [6, 26],
      [6, 30],
      [6, 34],
      [6, 22, 38],
      [6, 24, 42],
      [6, 26, 46],
      [6, 28, 50],
      [6, 30, 54],
      [6, 32, 58],
      [6, 34, 62],
      [6, 26, 46, 66],
      [6, 26, 48, 70],
      [6, 26, 50, 74],
      [6, 30, 54, 78],
      [6, 30, 56, 82],
      [6, 30, 58, 86],
      [6, 34, 62, 90],
      [6, 28, 50, 72, 94],
      [6, 26, 50, 74, 98],
      [6, 30, 54, 78, 102],
      [6, 28, 54, 80, 106],
      [6, 32, 58, 84, 110],
      [6, 30, 58, 86, 114],
      [6, 34, 62, 90, 118],
      [6, 26, 50, 74, 98, 122],
      [6, 30, 54, 78, 102, 126],
      [6, 26, 52, 78, 104, 130],
      [6, 30, 56, 82, 108, 134],
      [6, 34, 60, 86, 112, 138],
      [6, 30, 58, 86, 114, 142],
      [6, 34, 62, 90, 118, 146],
      [6, 30, 54, 78, 102, 126, 150],
      [6, 24, 50, 76, 102, 128, 154],
      [6, 28, 54, 80, 106, 132, 158],
      [6, 32, 58, 84, 110, 136, 162],
      [6, 26, 54, 82, 110, 138, 166],
      [6, 30, 58, 86, 114, 142, 170]
    ];
    var G15 = (1 << 10) | (1 << 8) | (1 << 5) | (1 << 4) | (1 << 2) | (1 << 1) | (1 << 0);
    var G18 = (1 << 12) | (1 << 11) | (1 << 10) | (1 << 9) | (1 << 8) | (1 << 5) | (1 << 2) | (1 << 0);
    var G15_MASK = (1 << 14) | (1 << 12) | (1 << 10) | (1 << 4) | (1 << 1);

    var _this = {};

    var getBCHDigit = function(data) {
      var digit = 0;
      while (data != 0) {
        digit += 1;
        data >>>= 1;
      }
      return digit;
    };

    _this.getBCHTypeInfo = function(data) {
      var d = data << 10;
      while (getBCHDigit(d) - getBCHDigit(G15) >= 0) {
        d ^= (G15 << (getBCHDigit(d) - getBCHDigit(G15) ) );
      }
      return ( (data << 10) | d) ^ G15_MASK;
    };

    _this.getBCHTypeNumber = function(data) {
      var d = data << 12;
      while (getBCHDigit(d) - getBCHDigit(G18) >= 0) {
        d ^= (G18 << (getBCHDigit(d) - getBCHDigit(G18) ) );
      }
      return (data << 12) | d;
    };

    _this.getPatternPosition = function(typeNumber) {
      return PATTERN_POSITION_TABLE[typeNumber - 1];
    };

    _this.getMaskFunction = function(maskPattern) {

      switch (maskPattern) {

      case QRMaskPattern.PATTERN000 :
        return function(i, j) { return (i + j) % 2 == 0; };
      case QRMaskPattern.PATTERN001 :
        return function(i, j) { return i % 2 == 0; };
      case QRMaskPattern.PATTERN010 :
        return function(i, j) { return j % 3 == 0; };
      case QRMaskPattern.PATTERN011 :
        return function(i, j) { return (i + j) % 3 == 0; };
      case QRMaskPattern.PATTERN100 :
        return function(i, j) { return (Math.floor(i / 2) + Math.floor(j / 3) ) % 2 == 0; };
      case QRMaskPattern.PATTERN101 :
        return function(i, j) { return (i * j) % 2 + (i * j) % 3 == 0; };
      case QRMaskPattern.PATTERN110 :
        return function(i, j) { return ( (i * j) % 2 + (i * j) % 3) % 2 == 0; };
      case QRMaskPattern.PATTERN111 :
        return function(i, j) { return ( (i * j) % 3 + (i + j) % 2) % 2 == 0; };

      default :
        throw 'bad maskPattern:' + maskPattern;
      }
    };

    _this.getErrorCorrectPolynomial = function(errorCorrectLength) {
      var a = qrPolynomial([1], 0);
      for (var i = 0; i < errorCorrectLength; i += 1) {
        a = a.multiply(qrPolynomial([1, QRMath.gexp(i)], 0) );
      }
      return a;
    };

    _this.getLengthInBits = function(mode, type) {

      if (1 <= type && type < 10) {

        // 1 - 9

        switch(mode) {
        case QRMode.MODE_NUMBER    : return 10;
        case QRMode.MODE_ALPHA_NUM : return 9;
        case QRMode.MODE_8BIT_BYTE : return 8;
        case QRMode.MODE_KANJI     : return 8;
        default :
          throw 'mode:' + mode;
        }

      } else if (type < 27) {

        // 10 - 26

        switch(mode) {
        case QRMode.MODE_NUMBER    : return 12;
        case QRMode.MODE_ALPHA_NUM : return 11;
        case QRMode.MODE_8BIT_BYTE : return 16;
        case QRMode.MODE_KANJI     : return 10;
        default :
          throw 'mode:' + mode;
        }

      } else if (type < 41) {

        // 27 - 40

        switch(mode) {
        case QRMode.MODE_NUMBER    : return 14;
        case QRMode.MODE_ALPHA_NUM : return 13;
        case QRMode.MODE_8BIT_BYTE : return 16;
        case QRMode.MODE_KANJI     : return 12;
        default :
          throw 'mode:' + mode;
        }

      } else {
        throw 'type:' + type;
      }
    };

    _this.getLostPoint = function(qrcode) {

      var moduleCount = qrcode.getModuleCount();

      var lostPoint = 0;

      // LEVEL1

      for (var row = 0; row < moduleCount; row += 1) {
        for (var col = 0; col < moduleCount; col += 1) {

          var sameCount = 0;
          var dark = qrcode.isDark(row, col);

          for (var r = -1; r <= 1; r += 1) {

            if (row + r < 0 || moduleCount <= row + r) {
              continue;
            }

            for (var c = -1; c <= 1; c += 1) {

              if (col + c < 0 || moduleCount <= col + c) {
                continue;
              }

              if (r == 0 && c == 0) {
                continue;
              }

              if (dark == qrcode.isDark(row + r, col + c) ) {
                sameCount += 1;
              }
            }
          }

          if (sameCount > 5) {
            lostPoint += (3 + sameCount - 5);
          }
        }
      };

      // LEVEL2

      for (var row = 0; row < moduleCount - 1; row += 1) {
        for (var col = 0; col < moduleCount - 1; col += 1) {
          var count = 0;
          if (qrcode.isDark(row, col) ) count += 1;
          if (qrcode.isDark(row + 1, col) ) count += 1;
          if (qrcode.isDark(row, col + 1) ) count += 1;
          if (qrcode.isDark(row + 1, col + 1) ) count += 1;
          if (count == 0 || count == 4) {
            lostPoint += 3;
          }
        }
      }

      // LEVEL3

      for (var row = 0; row < moduleCount; row += 1) {
        for (var col = 0; col < moduleCount - 6; col += 1) {
          if (qrcode.isDark(row, col)
              && !qrcode.isDark(row, col + 1)
              &&  qrcode.isDark(row, col + 2)
              &&  qrcode.isDark(row, col + 3)
              &&  qrcode.isDark(row, col + 4)
              && !qrcode.isDark(row, col + 5)
              &&  qrcode.isDark(row, col + 6) ) {
            lostPoint += 40;
          }
        }
      }

      for (var col = 0; col < moduleCount; col += 1) {
        for (var row = 0; row < moduleCount - 6; row += 1) {
          if (qrcode.isDark(row, col)
              && !qrcode.isDark(row + 1, col)
              &&  qrcode.isDark(row + 2, col)
              &&  qrcode.isDark(row + 3, col)
              &&  qrcode.isDark(row + 4, col)
              && !qrcode.isDark(row + 5, col)
              &&  qrcode.isDark(row + 6, col) ) {
            lostPoint += 40;
          }
        }
      }

      // LEVEL4

      var darkCount = 0;

      for (var col = 0; col < moduleCount; col += 1) {
        for (var row = 0; row < moduleCount; row += 1) {
          if (qrcode.isDark(row, col) ) {
            darkCount += 1;
          }
        }
      }

      var ratio = Math.abs(100 * darkCount / moduleCount / moduleCount - 50) / 5;
      lostPoint += ratio * 10;

      return lostPoint;
    };

    return _this;
  }();

  //---------------------------------------------------------------------
  // QRMath
  //---------------------------------------------------------------------

  var QRMath = function() {

    var EXP_TABLE = new Array(256);
    var LOG_TABLE = new Array(256);

    // initialize tables
    for (var i = 0; i < 8; i += 1) {
      EXP_TABLE[i] = 1 << i;
    }
    for (var i = 8; i < 256; i += 1) {
      EXP_TABLE[i] = EXP_TABLE[i - 4]
        ^ EXP_TABLE[i - 5]
        ^ EXP_TABLE[i - 6]
        ^ EXP_TABLE[i - 8];
    }
    for (var i = 0; i < 255; i += 1) {
      LOG_TABLE[EXP_TABLE[i] ] = i;
    }

    var _this = {};

    _this.glog = function(n) {

      if (n < 1) {
        throw 'glog(' + n + ')';
      }

      return LOG_TABLE[n];
    };

    _this.gexp = function(n) {

      while (n < 0) {
        n += 255;
      }

      while (n >= 256) {
        n -= 255;
      }

      return EXP_TABLE[n];
    };

    return _this;
  }();

  //---------------------------------------------------------------------
  // qrPolynomial
  //---------------------------------------------------------------------

  function qrPolynomial(num, shift) {

    if (typeof num.length == 'undefined') {
      throw num.length + '/' + shift;
    }

    var _num = function() {
      var offset = 0;
      while (offset < num.length && num[offset] == 0) {
        offset += 1;
      }
      var _num = new Array(num.length - offset + shift);
      for (var i = 0; i < num.length - offset; i += 1) {
        _num[i] = num[i + offset];
      }
      return _num;
    }();

    var _this = {};

    _this.getAt = function(index) {
      return _num[index];
    };

    _this.getLength = function() {
      return _num.length;
    };

    _this.multiply = function(e) {

      var num = new Array(_this.getLength() + e.getLength() - 1);

      for (var i = 0; i < _this.getLength(); i += 1) {
        for (var j = 0; j < e.getLength(); j += 1) {
          num[i + j] ^= QRMath.gexp(QRMath.glog(_this.getAt(i) ) + QRMath.glog(e.getAt(j) ) );
        }
      }

      return qrPolynomial(num, 0);
    };

    _this.mod = function(e) {

      if (_this.getLength() - e.getLength() < 0) {
        return _this;
      }

      var ratio = QRMath.glog(_this.getAt(0) ) - QRMath.glog(e.getAt(0) );

      var num = new Array(_this.getLength() );
      for (var i = 0; i < _this.getLength(); i += 1) {
        num[i] = _this.getAt(i);
      }

      for (var i = 0; i < e.getLength(); i += 1) {
        num[i] ^= QRMath.gexp(QRMath.glog(e.getAt(i) ) + ratio);
      }

      // recursive call
      return qrPolynomial(num, 0).mod(e);
    };

    return _this;
  };

  //---------------------------------------------------------------------
  // QRRSBlock
  //---------------------------------------------------------------------

  var QRRSBlock = function() {

    var RS_BLOCK_TABLE = [

      // L
      // M
      // Q
      // H

      // 1
      [1, 26, 19],
      [1, 26, 16],
      [1, 26, 13],
      [1, 26, 9],

      // 2
      [1, 44, 34],
      [1, 44, 28],
      [1, 44, 22],
      [1, 44, 16],

      // 3
      [1, 70, 55],
      [1, 70, 44],
      [2, 35, 17],
      [2, 35, 13],

      // 4
      [1, 100, 80],
      [2, 50, 32],
      [2, 50, 24],
      [4, 25, 9],

      // 5
      [1, 134, 108],
      [2, 67, 43],
      [2, 33, 15, 2, 34, 16],
      [2, 33, 11, 2, 34, 12],

      // 6
      [2, 86, 68],
      [4, 43, 27],
      [4, 43, 19],
      [4, 43, 15],

      // 7
      [2, 98, 78],
      [4, 49, 31],
      [2, 32, 14, 4, 33, 15],
      [4, 39, 13, 1, 40, 14],

      // 8
      [2, 121, 97],
      [2, 60, 38, 2, 61, 39],
      [4, 40, 18, 2, 41, 19],
      [4, 40, 14, 2, 41, 15],

      // 9
      [2, 146, 116],
      [3, 58, 36, 2, 59, 37],
      [4, 36, 16, 4, 37, 17],
      [4, 36, 12, 4, 37, 13],

      // 10
      [2, 86, 68, 2, 87, 69],
      [4, 69, 43, 1, 70, 44],
      [6, 43, 19, 2, 44, 20],
      [6, 43, 15, 2, 44, 16],

      // 11
      [4, 101, 81],
      [1, 80, 50, 4, 81, 51],
      [4, 50, 22, 4, 51, 23],
      [3, 36, 12, 8, 37, 13],

      // 12
      [2, 116, 92, 2, 117, 93],
      [6, 58, 36, 2, 59, 37],
      [4, 46, 20, 6, 47, 21],
      [7, 42, 14, 4, 43, 15],

      // 13
      [4, 133, 107],
      [8, 59, 37, 1, 60, 38],
      [8, 44, 20, 4, 45, 21],
      [12, 33, 11, 4, 34, 12],

      // 14
      [3, 145, 115, 1, 146, 116],
      [4, 64, 40, 5, 65, 41],
      [11, 36, 16, 5, 37, 17],
      [11, 36, 12, 5, 37, 13],

      // 15
      [5, 109, 87, 1, 110, 88],
      [5, 65, 41, 5, 66, 42],
      [5, 54, 24, 7, 55, 25],
      [11, 36, 12, 7, 37, 13],

      // 16
      [5, 122, 98, 1, 123, 99],
      [7, 73, 45, 3, 74, 46],
      [15, 43, 19, 2, 44, 20],
      [3, 45, 15, 13, 46, 16],

      // 17
      [1, 135, 107, 5, 136, 108],
      [10, 74, 46, 1, 75, 47],
      [1, 50, 22, 15, 51, 23],
      [2, 42, 14, 17, 43, 15],

      // 18
      [5, 150, 120, 1, 151, 121],
      [9, 69, 43, 4, 70, 44],
      [17, 50, 22, 1, 51, 23],
      [2, 42, 14, 19, 43, 15],

      // 19
      [3, 141, 113, 4, 142, 114],
      [3, 70, 44, 11, 71, 45],
      [17, 47, 21, 4, 48, 22],
      [9, 39, 13, 16, 40, 14],

      // 20
      [3, 135, 107, 5, 136, 108],
      [3, 67, 41, 13, 68, 42],
      [15, 54, 24, 5, 55, 25],
      [15, 43, 15, 10, 44, 16],

      // 21
      [4, 144, 116, 4, 145, 117],
      [17, 68, 42],
      [17, 50, 22, 6, 51, 23],
      [19, 46, 16, 6, 47, 17],

      // 22
      [2, 139, 111, 7, 140, 112],
      [17, 74, 46],
      [7, 54, 24, 16, 55, 25],
      [34, 37, 13],

      // 23
      [4, 151, 121, 5, 152, 122],
      [4, 75, 47, 14, 76, 48],
      [11, 54, 24, 14, 55, 25],
      [16, 45, 15, 14, 46, 16],

      // 24
      [6, 147, 117, 4, 148, 118],
      [6, 73, 45, 14, 74, 46],
      [11, 54, 24, 16, 55, 25],
      [30, 46, 16, 2, 47, 17],

      // 25
      [8, 132, 106, 4, 133, 107],
      [8, 75, 47, 13, 76, 48],
      [7, 54, 24, 22, 55, 25],
      [22, 45, 15, 13, 46, 16],

      // 26
      [10, 142, 114, 2, 143, 115],
      [19, 74, 46, 4, 75, 47],
      [28, 50, 22, 6, 51, 23],
      [33, 46, 16, 4, 47, 17],

      // 27
      [8, 152, 122, 4, 153, 123],
      [22, 73, 45, 3, 74, 46],
      [8, 53, 23, 26, 54, 24],
      [12, 45, 15, 28, 46, 16],

      // 28
      [3, 147, 117, 10, 148, 118],
      [3, 73, 45, 23, 74, 46],
      [4, 54, 24, 31, 55, 25],
      [11, 45, 15, 31, 46, 16],

      // 29
      [7, 146, 116, 7, 147, 117],
      [21, 73, 45, 7, 74, 46],
      [1, 53, 23, 37, 54, 24],
      [19, 45, 15, 26, 46, 16],

      // 30
      [5, 145, 115, 10, 146, 116],
      [19, 75, 47, 10, 76, 48],
      [15, 54, 24, 25, 55, 25],
      [23, 45, 15, 25, 46, 16],

      // 31
      [13, 145, 115, 3, 146, 116],
      [2, 74, 46, 29, 75, 47],
      [42, 54, 24, 1, 55, 25],
      [23, 45, 15, 28, 46, 16],

      // 32
      [17, 145, 115],
      [10, 74, 46, 23, 75, 47],
      [10, 54, 24, 35, 55, 25],
      [19, 45, 15, 35, 46, 16],

      // 33
      [17, 145, 115, 1, 146, 116],
      [14, 74, 46, 21, 75, 47],
      [29, 54, 24, 19, 55, 25],
      [11, 45, 15, 46, 46, 16],

      // 34
      [13, 145, 115, 6, 146, 116],
      [14, 74, 46, 23, 75, 47],
      [44, 54, 24, 7, 55, 25],
      [59, 46, 16, 1, 47, 17],

      // 35
      [12, 151, 121, 7, 152, 122],
      [12, 75, 47, 26, 76, 48],
      [39, 54, 24, 14, 55, 25],
      [22, 45, 15, 41, 46, 16],

      // 36
      [6, 151, 121, 14, 152, 122],
      [6, 75, 47, 34, 76, 48],
      [46, 54, 24, 10, 55, 25],
      [2, 45, 15, 64, 46, 16],

      // 37
      [17, 152, 122, 4, 153, 123],
      [29, 74, 46, 14, 75, 47],
      [49, 54, 24, 10, 55, 25],
      [24, 45, 15, 46, 46, 16],

      // 38
      [4, 152, 122, 18, 153, 123],
      [13, 74, 46, 32, 75, 47],
      [48, 54, 24, 14, 55, 25],
      [42, 45, 15, 32, 46, 16],

      // 39
      [20, 147, 117, 4, 148, 118],
      [40, 75, 47, 7, 76, 48],
      [43, 54, 24, 22, 55, 25],
      [10, 45, 15, 67, 46, 16],

      // 40
      [19, 148, 118, 6, 149, 119],
      [18, 75, 47, 31, 76, 48],
      [34, 54, 24, 34, 55, 25],
      [20, 45, 15, 61, 46, 16]
    ];

    var qrRSBlock = function(totalCount, dataCount) {
      var _this = {};
      _this.totalCount = totalCount;
      _this.dataCount = dataCount;
      return _this;
    };

    var _this = {};

    var getRsBlockTable = function(typeNumber, errorCorrectionLevel) {

      switch(errorCorrectionLevel) {
      case QRErrorCorrectionLevel.L :
        return RS_BLOCK_TABLE[(typeNumber - 1) * 4 + 0];
      case QRErrorCorrectionLevel.M :
        return RS_BLOCK_TABLE[(typeNumber - 1) * 4 + 1];
      case QRErrorCorrectionLevel.Q :
        return RS_BLOCK_TABLE[(typeNumber - 1) * 4 + 2];
      case QRErrorCorrectionLevel.H :
        return RS_BLOCK_TABLE[(typeNumber - 1) * 4 + 3];
      default :
        return undefined;
      }
    };

    _this.getRSBlocks = function(typeNumber, errorCorrectionLevel) {

      var rsBlock = getRsBlockTable(typeNumber, errorCorrectionLevel);

      if (typeof rsBlock == 'undefined') {
        throw 'bad rs block @ typeNumber:' + typeNumber +
            '/errorCorrectionLevel:' + errorCorrectionLevel;
      }

      var length = rsBlock.length / 3;

      var list = [];

      for (var i = 0; i < length; i += 1) {

        var count = rsBlock[i * 3 + 0];
        var totalCount = rsBlock[i * 3 + 1];
        var dataCount = rsBlock[i * 3 + 2];

        for (var j = 0; j < count; j += 1) {
          list.push(qrRSBlock(totalCount, dataCount) );
        }
      }

      return list;
    };

    return _this;
  }();

  //---------------------------------------------------------------------
  // qrBitBuffer
  //---------------------------------------------------------------------

  var qrBitBuffer = function() {

    var _buffer = [];
    var _length = 0;

    var _this = {};

    _this.getBuffer = function() {
      return _buffer;
    };

    _this.getAt = function(index) {
      var bufIndex = Math.floor(index / 8);
      return ( (_buffer[bufIndex] >>> (7 - index % 8) ) & 1) == 1;
    };

    _this.put = function(num, length) {
      for (var i = 0; i < length; i += 1) {
        _this.putBit( ( (num >>> (length - i - 1) ) & 1) == 1);
      }
    };

    _this.getLengthInBits = function() {
      return _length;
    };

    _this.putBit = function(bit) {

      var bufIndex = Math.floor(_length / 8);
      if (_buffer.length <= bufIndex) {
        _buffer.push(0);
      }

      if (bit) {
        _buffer[bufIndex] |= (0x80 >>> (_length % 8) );
      }

      _length += 1;
    };

    return _this;
  };

  //---------------------------------------------------------------------
  // qrNumber
  //---------------------------------------------------------------------

  var qrNumber = function(data) {

    var _mode = QRMode.MODE_NUMBER;
    var _data = data;

    var _this = {};

    _this.getMode = function() {
      return _mode;
    };

    _this.getLength = function(buffer) {
      return _data.length;
    };

    _this.write = function(buffer) {

      var data = _data;

      var i = 0;

      while (i + 2 < data.length) {
        buffer.put(strToNum(data.substring(i, i + 3) ), 10);
        i += 3;
      }

      if (i < data.length) {
        if (data.length - i == 1) {
          buffer.put(strToNum(data.substring(i, i + 1) ), 4);
        } else if (data.length - i == 2) {
          buffer.put(strToNum(data.substring(i, i + 2) ), 7);
        }
      }
    };

    var strToNum = function(s) {
      var num = 0;
      for (var i = 0; i < s.length; i += 1) {
        num = num * 10 + chatToNum(s.charAt(i) );
      }
      return num;
    };

    var chatToNum = function(c) {
      if ('0' <= c && c <= '9') {
        return c.charCodeAt(0) - '0'.charCodeAt(0);
      }
      throw 'illegal char :' + c;
    };

    return _this;
  };

  //---------------------------------------------------------------------
  // qrAlphaNum
  //---------------------------------------------------------------------

  var qrAlphaNum = function(data) {

    var _mode = QRMode.MODE_ALPHA_NUM;
    var _data = data;

    var _this = {};

    _this.getMode = function() {
      return _mode;
    };

    _this.getLength = function(buffer) {
      return _data.length;
    };

    _this.write = function(buffer) {

      var s = _data;

      var i = 0;

      while (i + 1 < s.length) {
        buffer.put(
          getCode(s.charAt(i) ) * 45 +
          getCode(s.charAt(i + 1) ), 11);
        i += 2;
      }

      if (i < s.length) {
        buffer.put(getCode(s.charAt(i) ), 6);
      }
    };

    var getCode = function(c) {

      if ('0' <= c && c <= '9') {
        return c.charCodeAt(0) - '0'.charCodeAt(0);
      } else if ('A' <= c && c <= 'Z') {
        return c.charCodeAt(0) - 'A'.charCodeAt(0) + 10;
      } else {
        switch (c) {
        case ' ' : return 36;
        case '$' : return 37;
        case '%' : return 38;
        case '*' : return 39;
        case '+' : return 40;
        case '-' : return 41;
        case '.' : return 42;
        case '/' : return 43;
        case ':' : return 44;
        default :
          throw 'illegal char :' + c;
        }
      }
    };

    return _this;
  };

  //---------------------------------------------------------------------
  // qr8BitByte
  //---------------------------------------------------------------------

  var qr8BitByte = function(data) {

    var _mode = QRMode.MODE_8BIT_BYTE;
    var _data = data;
    var _bytes = qrcode.stringToBytes(data);

    var _this = {};

    _this.getMode = function() {
      return _mode;
    };

    _this.getLength = function(buffer) {
      return _bytes.length;
    };

    _this.write = function(buffer) {
      for (var i = 0; i < _bytes.length; i += 1) {
        buffer.put(_bytes[i], 8);
      }
    };

    return _this;
  };

  //---------------------------------------------------------------------
  // qrKanji
  //---------------------------------------------------------------------

  var qrKanji = function(data) {

    var _mode = QRMode.MODE_KANJI;
    var _data = data;

    var stringToBytes = qrcode.stringToBytesFuncs['SJIS'];
    if (!stringToBytes) {
      throw 'sjis not supported.';
    }
    !function(c, code) {
      // self test for sjis support.
      var test = stringToBytes(c);
      if (test.length != 2 || ( (test[0] << 8) | test[1]) != code) {
        throw 'sjis not supported.';
      }
    }('\u53cb', 0x9746);

    var _bytes = stringToBytes(data);

    var _this = {};

    _this.getMode = function() {
      return _mode;
    };

    _this.getLength = function(buffer) {
      return ~~(_bytes.length / 2);
    };

    _this.write = function(buffer) {

      var data = _bytes;

      var i = 0;

      while (i + 1 < data.length) {

        var c = ( (0xff & data[i]) << 8) | (0xff & data[i + 1]);

        if (0x8140 <= c && c <= 0x9FFC) {
          c -= 0x8140;
        } else if (0xE040 <= c && c <= 0xEBBF) {
          c -= 0xC140;
        } else {
          throw 'illegal char at ' + (i + 1) + '/' + c;
        }

        c = ( (c >>> 8) & 0xff) * 0xC0 + (c & 0xff);

        buffer.put(c, 13);

        i += 2;
      }

      if (i < data.length) {
        throw 'illegal char at ' + (i + 1);
      }
    };

    return _this;
  };

  //=====================================================================
  // GIF Support etc.
  //

  //---------------------------------------------------------------------
  // byteArrayOutputStream
  //---------------------------------------------------------------------

  var byteArrayOutputStream = function() {

    var _bytes = [];

    var _this = {};

    _this.writeByte = function(b) {
      _bytes.push(b & 0xff);
    };

    _this.writeShort = function(i) {
      _this.writeByte(i);
      _this.writeByte(i >>> 8);
    };

    _this.writeBytes = function(b, off, len) {
      off = off || 0;
      len = len || b.length;
      for (var i = 0; i < len; i += 1) {
        _this.writeByte(b[i + off]);
      }
    };

    _this.writeString = function(s) {
      for (var i = 0; i < s.length; i += 1) {
        _this.writeByte(s.charCodeAt(i) );
      }
    };

    _this.toByteArray = function() {
      return _bytes;
    };

    _this.toString = function() {
      var s = '';
      s += '[';
      for (var i = 0; i < _bytes.length; i += 1) {
        if (i > 0) {
          s += ',';
        }
        s += _bytes[i];
      }
      s += ']';
      return s;
    };

    return _this;
  };

  //---------------------------------------------------------------------
  // base64EncodeOutputStream
  //---------------------------------------------------------------------

  var base64EncodeOutputStream = function() {

    var _buffer = 0;
    var _buflen = 0;
    var _length = 0;
    var _base64 = '';

    var _this = {};

    var writeEncoded = function(b) {
      _base64 += String.fromCharCode(encode(b & 0x3f) );
    };

    var encode = function(n) {
      if (n < 0) {
        // error.
      } else if (n < 26) {
        return 0x41 + n;
      } else if (n < 52) {
        return 0x61 + (n - 26);
      } else if (n < 62) {
        return 0x30 + (n - 52);
      } else if (n == 62) {
        return 0x2b;
      } else if (n == 63) {
        return 0x2f;
      }
      throw 'n:' + n;
    };

    _this.writeByte = function(n) {

      _buffer = (_buffer << 8) | (n & 0xff);
      _buflen += 8;
      _length += 1;

      while (_buflen >= 6) {
        writeEncoded(_buffer >>> (_buflen - 6) );
        _buflen -= 6;
      }
    };

    _this.flush = function() {

      if (_buflen > 0) {
        writeEncoded(_buffer << (6 - _buflen) );
        _buffer = 0;
        _buflen = 0;
      }

      if (_length % 3 != 0) {
        // padding
        var padlen = 3 - _length % 3;
        for (var i = 0; i < padlen; i += 1) {
          _base64 += '=';
        }
      }
    };

    _this.toString = function() {
      return _base64;
    };

    return _this;
  };

  //---------------------------------------------------------------------
  // base64DecodeInputStream
  //---------------------------------------------------------------------

  var base64DecodeInputStream = function(str) {

    var _str = str;
    var _pos = 0;
    var _buffer = 0;
    var _buflen = 0;

    var _this = {};

    _this.read = function() {

      while (_buflen < 8) {

        if (_pos >= _str.length) {
          if (_buflen == 0) {
            return -1;
          }
          throw 'unexpected end of file./' + _buflen;
        }

        var c = _str.charAt(_pos);
        _pos += 1;

        if (c == '=') {
          _buflen = 0;
          return -1;
        } else if (c.match(/^\s$/) ) {
          // ignore if whitespace.
          continue;
        }

        _buffer = (_buffer << 6) | decode(c.charCodeAt(0) );
        _buflen += 6;
      }

      var n = (_buffer >>> (_buflen - 8) ) & 0xff;
      _buflen -= 8;
      return n;
    };

    var decode = function(c) {
      if (0x41 <= c && c <= 0x5a) {
        return c - 0x41;
      } else if (0x61 <= c && c <= 0x7a) {
        return c - 0x61 + 26;
      } else if (0x30 <= c && c <= 0x39) {
        return c - 0x30 + 52;
      } else if (c == 0x2b) {
        return 62;
      } else if (c == 0x2f) {
        return 63;
      } else {
        throw 'c:' + c;
      }
    };

    return _this;
  };

  //---------------------------------------------------------------------
  // gifImage (B/W)
  //---------------------------------------------------------------------

  var gifImage = function(width, height) {

    var _width = width;
    var _height = height;
    var _data = new Array(width * height);

    var _this = {};

    _this.setPixel = function(x, y, pixel) {
      _data[y * _width + x] = pixel;
    };

    _this.write = function(out) {

      //---------------------------------
      // GIF Signature

      out.writeString('GIF87a');

      //---------------------------------
      // Screen Descriptor

      out.writeShort(_width);
      out.writeShort(_height);

      out.writeByte(0x80); // 2bit
      out.writeByte(0);
      out.writeByte(0);

      //---------------------------------
      // Global Color Map

      // black
      out.writeByte(0x00);
      out.writeByte(0x00);
      out.writeByte(0x00);

      // white
      out.writeByte(0xff);
      out.writeByte(0xff);
      out.writeByte(0xff);

      //---------------------------------
      // Image Descriptor

      out.writeString(',');
      out.writeShort(0);
      out.writeShort(0);
      out.writeShort(_width);
      out.writeShort(_height);
      out.writeByte(0);

      //---------------------------------
      // Local Color Map

      //---------------------------------
      // Raster Data

      var lzwMinCodeSize = 2;
      var raster = getLZWRaster(lzwMinCodeSize);

      out.writeByte(lzwMinCodeSize);

      var offset = 0;

      while (raster.length - offset > 255) {
        out.writeByte(255);
        out.writeBytes(raster, offset, 255);
        offset += 255;
      }

      out.writeByte(raster.length - offset);
      out.writeBytes(raster, offset, raster.length - offset);
      out.writeByte(0x00);

      //---------------------------------
      // GIF Terminator
      out.writeString(';');
    };

    var bitOutputStream = function(out) {

      var _out = out;
      var _bitLength = 0;
      var _bitBuffer = 0;

      var _this = {};

      _this.write = function(data, length) {

        if ( (data >>> length) != 0) {
          throw 'length over';
        }

        while (_bitLength + length >= 8) {
          _out.writeByte(0xff & ( (data << _bitLength) | _bitBuffer) );
          length -= (8 - _bitLength);
          data >>>= (8 - _bitLength);
          _bitBuffer = 0;
          _bitLength = 0;
        }

        _bitBuffer = (data << _bitLength) | _bitBuffer;
        _bitLength = _bitLength + length;
      };

      _this.flush = function() {
        if (_bitLength > 0) {
          _out.writeByte(_bitBuffer);
        }
      };

      return _this;
    };

    var getLZWRaster = function(lzwMinCodeSize) {

      var clearCode = 1 << lzwMinCodeSize;
      var endCode = (1 << lzwMinCodeSize) + 1;
      var bitLength = lzwMinCodeSize + 1;

      // Setup LZWTable
      var table = lzwTable();

      for (var i = 0; i < clearCode; i += 1) {
        table.add(String.fromCharCode(i) );
      }
      table.add(String.fromCharCode(clearCode) );
      table.add(String.fromCharCode(endCode) );

      var byteOut = byteArrayOutputStream();
      var bitOut = bitOutputStream(byteOut);

      // clear code
      bitOut.write(clearCode, bitLength);

      var dataIndex = 0;

      var s = String.fromCharCode(_data[dataIndex]);
      dataIndex += 1;

      while (dataIndex < _data.length) {

        var c = String.fromCharCode(_data[dataIndex]);
        dataIndex += 1;

        if (table.contains(s + c) ) {

          s = s + c;

        } else {

          bitOut.write(table.indexOf(s), bitLength);

          if (table.size() < 0xfff) {

            if (table.size() == (1 << bitLength) ) {
              bitLength += 1;
            }

            table.add(s + c);
          }

          s = c;
        }
      }

      bitOut.write(table.indexOf(s), bitLength);

      // end code
      bitOut.write(endCode, bitLength);

      bitOut.flush();

      return byteOut.toByteArray();
    };

    var lzwTable = function() {

      var _map = {};
      var _size = 0;

      var _this = {};

      _this.add = function(key) {
        if (_this.contains(key) ) {
          throw 'dup key:' + key;
        }
        _map[key] = _size;
        _size += 1;
      };

      _this.size = function() {
        return _size;
      };

      _this.indexOf = function(key) {
        return _map[key];
      };

      _this.contains = function(key) {
        return typeof _map[key] != 'undefined';
      };

      return _this;
    };

    return _this;
  };

  var createDataURL = function(width, height, getPixel) {
    var gif = gifImage(width, height);
    for (var y = 0; y < height; y += 1) {
      for (var x = 0; x < width; x += 1) {
        gif.setPixel(x, y, getPixel(x, y) );
      }
    }

    var b = byteArrayOutputStream();
    gif.write(b);

    var base64 = base64EncodeOutputStream();
    var bytes = b.toByteArray();
    for (var i = 0; i < bytes.length; i += 1) {
      base64.writeByte(bytes[i]);
    }
    base64.flush();

    return 'data:image/gif;base64,' + base64;
  };

  //---------------------------------------------------------------------
  // returns qrcode function.

  return qrcode;
}();

// multibyte support
!function() {

  qrcode.stringToBytesFuncs['UTF-8'] = function(s) {
    // http://stackoverflow.com/questions/18729405/how-to-convert-utf8-string-to-byte-array
    function toUTF8Array(str) {
      var utf8 = [];
      for (var i=0; i < str.length; i++) {
        var charcode = str.charCodeAt(i);
        if (charcode < 0x80) utf8.push(charcode);
        else if (charcode < 0x800) {
          utf8.push(0xc0 | (charcode >> 6),
              0x80 | (charcode & 0x3f));
        }
        else if (charcode < 0xd800 || charcode >= 0xe000) {
          utf8.push(0xe0 | (charcode >> 12),
              0x80 | ((charcode>>6) & 0x3f),
              0x80 | (charcode & 0x3f));
        }
        // surrogate pair
        else {
          i++;
          // UTF-16 encodes 0x10000-0x10FFFF by
          // subtracting 0x10000 and splitting the
          // 20 bits of 0x0-0xFFFFF into two halves
          charcode = 0x10000 + (((charcode & 0x3ff)<<10)
            | (str.charCodeAt(i) & 0x3ff));
          utf8.push(0xf0 | (charcode >>18),
              0x80 | ((charcode>>12) & 0x3f),
              0x80 | ((charcode>>6) & 0x3f),
              0x80 | (charcode & 0x3f));
        }
      }
      return utf8;
    }
    return toUTF8Array(s);
  };

}();

(function (factory) {
  if (typeof define === 'function' && define.amd) {
      define([], factory);
  } else if (typeof exports === 'object') {
      module.exports = factory();
  }
}(function () {
    return qrcode;
}));
