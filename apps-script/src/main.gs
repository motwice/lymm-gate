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
