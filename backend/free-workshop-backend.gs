/**
 * NISHLAB CREATIONS - Free Saturday Workshop
 * Form -> Google Sheet list -> 5 automatic emails -> next Saturday automatically.
 *
 * SETUP (once, logged in as nishad@nishlabcreations.com):
 *  1. script.google.com > New project. Paste this file in Code.gs.
 *  2. + > HTML > name it exactly  Index  > paste Index.html.
 *  3. Choose function "setup" > Run > allow permissions. The log shows the Sheet link.
 *  4. Run "sendTestMails" to get all 5 emails in your own inbox.
 *  5. Deploy > New deployment > Web app > Execute as: Me > Access: Anyone > Deploy.
 * After that everything is changed from the "Settings" tab of the Sheet, not from this code.
 */

var DEFAULTS = [
  ['Title', 'Nishlab Free Webinar (AutoCAD & SolidWorks)', 'Shown on the form and in every email'],
  ['First date', '2027-01-02', 'YYYY-MM-DD. Repeats every 7 days from this date'],
  ['Start time', '10:00', '24-hour, IST'],
  ['End time', '12:00', '24-hour, IST. After this the form moves to the next Saturday'],
  ['Meet link', 'MEET_LINK', 'Sent only by email, never shown on the form'],
  ['Phone dial-in', 'DIAL_IN', 'Leave empty to hide'],
  ['More phone numbers', 'MORE_NUMBERS', 'Leave empty to hide'],
  ['Same-day email time', '06:00', '24-hour, IST'],
  ['Skip dates', '', 'Saturdays with no workshop: 2027-01-16, 2027-03-06. No reminders go out for these'],
  ['WhatsApp', '919326427617', 'Help number in the emails'],
  ['Reply-to email', 'nishad@nishlabcreations.com', 'Student replies come here']
];
var HEAD = ['ID', 'Registered at', 'Workshop date', 'Name', 'WhatsApp', 'Email', 'College', 'Branch', 'Year', 'Status',
  'Mail 1: Confirmation', 'Mail 2: 1 day before', 'Mail 3: Same day', 'Mail 4: 3 hours before', 'Mail 5: 10 min before'];
var COL = { id: 0, at: 1, date: 2, name: 3, phone: 4, email: 5, college: 6, branch: 7, year: 8, status: 9, confirm: 10, day: 11, morning: 12, h3: 13, m10: 14 };
var LIST = 'Registrations', NEXT = 'This Saturday', SET = 'Settings';
var MIN = 60000, HOUR = 60 * MIN, DAY = 24 * HOUR;
var EARLY = 3 * MIN;            // the timer runs every 5 minutes, so a mail may leave up to 3 min early instead of 5 min late
var LOGO = 'https://payments.nishlabcreations.online/logo.jpg';

/* ---------- one-time setup ---------- */
function setup() {
  var p = PropertiesService.getScriptProperties(), id = p.getProperty('SHEET_ID'), ss;
  if (id) ss = SpreadsheetApp.openById(id);
  else { ss = SpreadsheetApp.create('NISHLAB Free Workshop - Registrations'); p.setProperty('SHEET_ID', ss.getId()); }

  var list = ss.getSheetByName(LIST) || ss.insertSheet(LIST);
  if (list.getLastRow() === 0) {
    list.getRange(1, 1, list.getMaxRows(), HEAD.length).setNumberFormat('@');
    list.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold').setBackground('#0e1114').setFontColor('#ffffff');
    list.setFrozenRows(1);
  }
  var set = ss.getSheetByName(SET) || ss.insertSheet(SET);
  if (set.getLastRow() === 0) {
    set.getRange(1, 1, DEFAULTS.length + 1, 3).setNumberFormat('@').setValues([['Setting', 'Value', 'Note']].concat(DEFAULTS));
    set.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#0e1114').setFontColor('#ffffff');
    set.setFrozenRows(1); set.setColumnWidth(1, 180); set.setColumnWidth(2, 380); set.setColumnWidth(3, 460);
  }
  if (!ss.getSheetByName(NEXT)) ss.insertSheet(NEXT);
  p.deleteProperty('NEXT_SHOWN');
  refreshNextTab_(ss, current_(settings_(ss), Date.now()));
  var blank = ss.getSheetByName('Sheet1'); if (blank && blank.getLastRow() === 0) ss.deleteSheet(blank);

  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'tick') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('tick').timeBased().everyMinutes(5).create();
  Logger.log('READY. Sheet: ' + ss.getUrl());
  Logger.log('Emails left today for this account: ' + MailApp.getRemainingDailyQuota());
}

/** Sends one sample of all 5 emails to the account that runs it. */
function sendTestMails() {
  var s = settings_(book_()), ses = current_(s, Date.now()), me = Session.getEffectiveUser().getEmail();
  ['confirm', 'day', 'morning', 'h3', 'm10'].forEach(function (k) { send_(k, { name: 'Test Student', email: me }, s, ses); });
  Logger.log('5 test emails sent to ' + me);
}

/* ---------- settings and dates ---------- */
function book_() {
  var id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw new Error('Run setup() first.');
  return SpreadsheetApp.openById(id);
}
function settings_(ss) {
  var o = {}; DEFAULTS.forEach(function (d) { o[d[0]] = d[1]; });
  ss.getSheetByName(SET).getDataRange().getDisplayValues().slice(1).forEach(function (r) { if (r[0] in o) o[r[0]] = String(r[1]).trim(); });
  ['Start time', 'End time', 'Same-day email time'].forEach(function (k) {
    var m = /^(\d{1,2}):(\d{2})/.exec(o[k]); if (!m) throw new Error('Settings: "' + k + '" must look like 10:00');
    o[k] = ('0' + m[1]).slice(-2) + ':' + m[2];
  });
  if (!/^\d{4}-\d{2}-\d{2}$/.test(o['First date'])) throw new Error('Settings: "First date" must look like 2027-01-02');
  return o;
}
function ist_(date, time) { return new Date(date + 'T' + time + ':00+05:30').getTime(); }
function istParts_(ms) { return new Date(ms + 5.5 * HOUR).toISOString(); }          // read as IST wall clock
function stamp_(ms) { return istParts_(ms).slice(0, 16).replace('T', ' '); }
function isSkipped_(s, date) { return s['Skip dates'].indexOf(date) !== -1; }
function session_(s, date) {
  var start = ist_(date, s['Start time']), end = ist_(date, s['End time']);
  return { date: date, start: start, end: end, dateText: dateText_(date), timeText: clock_(s['Start time']) + ' to ' + clock_(s['End time']) + ' IST' };
}
/** The workshop that is open for registration: the first one that has not ended yet. */
function current_(s, now) {
  var t = ist_(s['First date'], '00:00');
  for (var i = 0; i < 2000; i++, t += 7 * DAY) {
    var date = istParts_(t).slice(0, 10), ses = session_(s, date);
    if (ses.end > now && !isSkipped_(s, date)) return ses;
  }
  throw new Error('No upcoming workshop found. Check the Settings tab.');
}
function dateText_(d) {
  var x = new Date(d + 'T00:00:00Z');
  return ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'][x.getUTCDay()] + ', ' + x.getUTCDate() + ' ' +
    ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'][x.getUTCMonth()] + ' ' + x.getUTCFullYear();
}
function clock_(t) { var h = +t.slice(0, 2); return (h % 12 || 12) + ':' + t.slice(3) + (h < 12 ? ' am' : ' pm'); }

/* ---------- web app ---------- */
function info_() {
  var s = settings_(book_()), c = current_(s, Date.now());
  return { ok: true, title: s.Title, date: c.date, dateText: c.dateText, timeText: c.timeText, end: c.end };
}
function doGet(e) {
  if (e && e.parameter && e.parameter.info) return json_(info_());
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('NISHLAB Free Workshop')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
function doPost(e) {
  var req; try { req = JSON.parse(e.postData.contents); } catch (x) { return json_({ ok: false, error: 'Bad request.' }); }
  return json_(register(req));
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function getInfo() { return info_(); }
function getPageUrl() { return ScriptApp.getService().getUrl(); }

function clean_(v, n) { return String(v == null ? '' : v).replace(/[\u0000-\u001f<>]/g, ' ').replace(/\s+/g, ' ').trim().replace(/^[=+\-@]+/, '').slice(0, n); }
function phone_(v) {
  var d = String(v || '').replace(/\D/g, '');
  if (d.length === 11 && d[0] === '0') d = d.slice(1);
  if (d.length === 10) d = '91' + d;
  return d.length >= 11 && d.length <= 15 ? d : '';
}
function register(req) {
  req = req || {};
  if (req.website) return { ok: false, error: 'Could not register.' };               // hidden field: only bots fill it
  var r = { name: clean_(req.name, 80), phone: phone_(req.phone), email: String(req.email || '').trim().toLowerCase().slice(0, 120),
    college: clean_(req.college, 120), branch: clean_(req.branch, 40), year: clean_(req.year, 40) };
  if (r.name.length < 2) return { ok: false, error: 'Please enter your full name.' };
  if (!r.phone) return { ok: false, error: 'Please enter a valid WhatsApp number.' };
  if (!/^[a-z0-9._%+\-]+@[a-z0-9.\-]+\.[a-z]{2,}$/.test(r.email) || /^[+\-]/.test(r.email)) return { ok: false, error: 'Please enter a valid email address.' };
  if (r.college.length < 2) return { ok: false, error: 'Please enter your college name.' };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return { ok: false, error: 'Many students are registering right now. Please try again in a minute.' };
  var s, ses, sh, id, now = Date.now();
  try {
    var ss = book_(); s = settings_(ss); ses = current_(s, now); sh = ss.getSheetByName(LIST);
    var rows = sh.getDataRange().getDisplayValues(), dup = rows.some(function (x) {
      return x[COL.date] === ses.date && x[COL.email].toLowerCase() === r.email && x[COL.status] !== 'Cancelled'; });
    if (dup) return { ok: true, again: true, dateText: ses.dateText, timeText: ses.timeText };
    id = 'FW' + ses.date.replace(/-/g, '').slice(2) + '-' + Utilities.getUuid().slice(0, 6).toUpperCase();
    var row = [id, stamp_(now), ses.date, r.name, r.phone, r.email, r.college, r.branch, r.year, 'Registered', '', '', '', '', ''];
    var at = sh.getLastRow() + 1;
    if (at > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 200);
    sh.getRange(at, 1, 1, row.length).setNumberFormat('@').setValues([row]);
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  try { if (MailApp.getRemainingDailyQuota() > 0) { send_('confirm', r, s, ses); mark_(sh, id, COL.confirm, stamp_(Date.now())); } }
  catch (x) { console.error('Confirmation will be retried for ' + id + ': ' + x); }   // tick() retries it
  return { ok: true, dateText: ses.dateText, timeText: ses.timeText };
}

/* ---------- reminders: runs every 5 minutes ---------- */
function plan_(s, ses) {
  return [
    { k: 'day', due: ses.start - DAY },
    { k: 'morning', due: ist_(ses.date, s['Same-day email time']) },
    { k: 'h3', due: ses.start - 3 * HOUR },
    { k: 'm10', due: ses.start - 10 * MIN }
  ].sort(function (a, b) { return a.due - b.due; });
}
/** Which reminder is due now. A late timer never sends an old reminder once the next one is due. */
function dueNow_(s, ses, now) {
  if (now >= ses.start) return null;
  return plan_(s, ses).filter(function (x) { return x.due - EARLY <= now; }).pop() || null;
}
function tick() {
  var began = Date.now(), ss = book_(), s = settings_(ss), ses = current_(s, began);
  refreshNextTab_(ss, ses);
  var sh = ss.getSheetByName(LIST), rows = sh.getDataRange().getDisplayValues(), due = dueNow_(s, ses, began);
  var tight = due && tooTight_(rows, ses, due.k);
  for (var i = 1; i < rows.length; i++) {
    var x = rows[i]; if (x[COL.date] !== ses.date || x[COL.status] === 'Cancelled' || !x[COL.email]) continue;
    var reg = ist_(x[COL.at].slice(0, 10), x[COL.at].slice(11, 16)), kind = null;
    if (!x[COL.confirm]) { if (began - reg > 3 * MIN) kind = 'confirm'; }             // first attempt failed: retry
    else if (due && !x[COL[due.k]] && reg < due.due - EARLY) kind = due.k;             // registered after it was due: not needed
    if (!kind) continue;
    if (kind !== 'confirm' && tight) { mark_(sh, x[COL.id], COL[kind], 'Skipped: daily email limit', i + 1); continue; }
    if (Date.now() - began > 4.5 * MIN) return;                                       // the rest go in the next run
    if (MailApp.getRemainingDailyQuota() < 1) { console.error('Daily email limit reached. Unsent: from ' + x[COL.id]); return; }
    try { send_(kind, { name: x[COL.name], email: x[COL.email] }, s, ses); mark_(sh, x[COL.id], COL[kind], stamp_(Date.now()), i + 1); }
    catch (err) { console.error(kind + ' failed for ' + x[COL.id] + ': ' + err); if (/invalid email/i.test(String(err))) mark_(sh, x[COL.id], COL[kind], 'Failed: invalid email', i + 1); }
  }
}
/** On workshop day: if today's email limit cannot cover this mail AND the later ones, skip this one so the 10-minute mail still goes. */
function tooTight_(rows, ses, k) {
  var later = { morning: 2, h3: 1 }[k]; if (!later) return false;
  var all = rows.filter(function (x) { return x[COL.date] === ses.date && x[COL.status] !== 'Cancelled'; });
  var need = all.filter(function (x) { return !x[COL[k]]; }).length + all.length * later;
  return need > MailApp.getRemainingDailyQuota();
}
function mark_(sh, id, col, text, row) {
  if (!row || String(sh.getRange(row, 1).getValue()) !== id) {                        // list was sorted meanwhile: find it again
    var ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues(); row = 0;
    for (var i = ids.length - 1; i > 0; i--) if (ids[i][0] === id) { row = i + 1; break; }
    if (!row) return;
  }
  sh.getRange(row, col + 1).setValue(text);
}
/** "This Saturday" tab: always only the coming workshop's students. */
function refreshNextTab_(ss, ses) {
  var p = PropertiesService.getScriptProperties(); if (p.getProperty('NEXT_SHOWN') === ses.date) return;
  var t = ss.getSheetByName(NEXT); if (!t) return;
  t.clear();
  t.getRange(1, 1, 1, 4).setNumberFormat('@').setValues([['Workshop', ses.date, ses.dateText, 'Registered:']]).setFontWeight('bold');
  t.getRange(1, 5).setNumberFormat('0').setFormula("=COUNTIFS('" + LIST + "'!C2:C,B1,'" + LIST + "'!J2:J,\"<>Cancelled\")");
  t.getRange(2, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold').setBackground('#0e1114').setFontColor('#ffffff');
  t.getRange(3, 1).setFormula("=IFERROR(FILTER('" + LIST + "'!A2:O,'" + LIST + "'!C2:C=B1),\"No registrations yet\")");
  t.setFrozenRows(2);
  p.setProperty('NEXT_SHOWN', ses.date);
}

/* ---------- emails ---------- */
function esc_(v) { return String(v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
function send_(kind, r, s, ses) {
  var m = mail_(kind, r, s, ses);
  MailApp.sendEmail({ to: r.email, subject: m.subject, body: m.text, htmlBody: m.html, name: 'NISHLAB CREATIONS', replyTo: s['Reply-to email'] });
}
function mail_(kind, r, s, ses) {
  var first = r.name.split(' ')[0], st = clock_(s['Start time']), dt = ses.dateText, short = dt.split(', ')[1].replace(/ \d{4}$/, '');
  var T = {
    confirm: ['Seat confirmed: free AutoCAD & SolidWorks workshop, ' + short, 'Your seat is confirmed',
      'Thank you for registering. Here is everything you need to join. Keep this email, the joining link below is the one you will use on the day.'],
    day: ['Workshop is on ' + short + ' at ' + st, 'One day to go',
      'A quick reminder about your free workshop. If you can, join from a laptop or PC so the drawing area is easy to see, and check that your internet and audio work.'],
    morning: ['Today at ' + st + ': your free AutoCAD & SolidWorks workshop', 'Your workshop is today',
      'Good morning! We are looking forward to seeing you today. Your joining link is below.'],
    h3: ['3 hours to go: workshop starts at ' + st, 'Starting in 3 hours',
      'Your workshop starts at ' + st + '. Keep a notebook ready, and write down any AutoCAD or SolidWorks doubt you want to ask.'],
    m10: ['Starting in 10 minutes: join now', 'We start in 10 minutes', 'Please join now so you do not miss the beginning.']
  }[kind];
  var g = function (ms) { return new Date(ms).toISOString().replace(/[-:]|\.\d{3}/g, ''); };
  var cal = 'https://calendar.google.com/calendar/render?action=TEMPLATE&text=' + encodeURIComponent(s.Title) + '&dates=' + g(ses.start) + '/' + g(ses.end) +
    '&location=' + encodeURIComponent(s['Meet link']) + '&details=' + encodeURIComponent('Join: ' + s['Meet link']);
  var wa = 'https://wa.me/' + s.WhatsApp, dial = s['Phone dial-in'], more = s['More phone numbers'];
  var line = function (a, b) { return '<tr><td style="padding:10px 0;border-top:1px solid #e4e7ea;color:#5d6873;width:84px;vertical-align:top">' + a + '</td><td style="padding:10px 0;border-top:1px solid #e4e7ea;color:#14181c;font-weight:600">' + b + '</td></tr>'; };
  var html = '<div style="background:#eef0f2;padding:24px 12px;font-family:Arial,Helvetica,sans-serif;font-size:16px;line-height:1.55;color:#14181c">' +
    '<div style="max-width:560px;margin:0 auto;background:#ffffff;border-radius:12px;overflow:hidden">' +
    '<div style="background:#0e1114;padding:18px 28px"><img src="' + LOGO + '" width="36" height="36" alt="" style="border-radius:8px;vertical-align:middle"><span style="color:#ffffff;font-weight:bold;margin-left:12px;vertical-align:middle">NISHLAB CREATIONS</span></div>' +
    '<div style="padding:28px"><h1 style="font-size:26px;line-height:1.2;margin:0 0 14px">' + esc_(T[1]) + '</h1>' +
    '<p style="margin:0 0 12px">Hi ' + esc_(first) + ',</p><p style="margin:0 0 20px">' + esc_(T[2]) + '</p>' +
    '<p style="margin:0 0 22px"><a href="' + esc_(s['Meet link']) + '" style="display:inline-block;background:#ff6a1a;color:#140800;font-weight:bold;text-decoration:none;padding:14px 26px;border-radius:999px">Join on Google Meet</a></p>' +
    '<table role="presentation" cellpadding="0" cellspacing="0" style="width:100%;font-size:15px;border-collapse:collapse">' +
    line('Workshop', esc_(s.Title)) + line('Date', esc_(dt)) + line('Time', esc_(ses.timeText)) +
    line('Link', '<a href="' + esc_(s['Meet link']) + '" style="color:#b34100">' + esc_(s['Meet link']) + '</a>') +
    (dial ? line('By phone', '<span style="font-weight:normal">' + esc_(dial) + (more ? '<br><a href="' + esc_(more) + '" style="color:#b34100">More phone numbers</a>' : '') + '</span>') : '') + '</table>' +
    (kind === 'confirm' ? '<p style="margin:20px 0 0"><a href="' + esc_(cal) + '" style="color:#b34100;font-weight:bold">Add to Google Calendar</a></p><p style="margin:14px 0 0;color:#5d6873;font-size:14px">We will also email you reminders before the workshop.</p>' : '') +
    '<p style="margin:22px 0 0">Need help? <a href="' + wa + '" style="color:#b34100">Message us on WhatsApp</a> or reply to this email.</p><p style="margin:18px 0 0">Nishad<br>NISHLAB CREATIONS</p></div>' +
    '<div style="padding:16px 28px;background:#f6f7f8;color:#5d6873;font-size:13px">You get this automatic email because you registered for the free workshop. Cannot attend? Reply and we will stop the reminders.<br>C.G.S. Colony, Sector 7, Antop Hill, Mumbai 400037</div></div></div>';
  var text = T[1] + '\n\nHi ' + first + ',\n\n' + T[2] + '\n\n' + s.Title + '\n' + dt + '\n' + ses.timeText + '\n\nJoin: ' + s['Meet link'] + (dial ? '\nBy phone: ' + dial : '') + (more ? '\nMore phone numbers: ' + more : '') +
    '\n\nHelp on WhatsApp: ' + wa + '\n\nNishad\nNISHLAB CREATIONS';
  return { subject: T[0], html: html, text: text };
}
