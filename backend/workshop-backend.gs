/**
 * NISHLAB Workshop backend (Google Apps Script web app).
 * Creates the PayU order for the Rs 750 workshop, receives PayU's redirect, confirms the payment with PayU directly,
 * records it in a Google Sheet and emails the receipt.  Deploy: Execute as me (nishad@nishlabcreations.com), access Anyone.
 *
 * Script properties (Project Settings > Script properties):
 *   PAYU_KEY, PAYU_SALT       from PayU dashboard > Settings > Account Details > Website & App > Key & Salt
 *   PAYU_MODE                 leave unset for live; set to "test" only while testing with test keys
 *   SHEET_ID                  optional; if unset a sheet "NISHLAB Workshop Payments" is created on first order
 * After saving the properties run setupWorkshop() once from the editor.
 */
var W = {
  FEE: '750.00',
  PRODUCT: 'NISHLAB 2-Day AutoCAD and SolidWorks Workshop 19-20 Dec 2026',
  SITE: 'https://workshop.nishlabcreations.online',
  FROM_NAME: 'NISHLAB CREATIONS',
  REPLY_TO: 'nishad@nishlabcreations.com',
  SHEET: 'NISHLAB Workshop Payments',
  HEAD: ['txnid', 'createdAt', 'name', 'phone', 'email', 'status', 'amount', 'payuId', 'mode', 'verifiedAt', 'receiptSent', 'utm']
};

function cfg_() {
  var p = PropertiesService.getScriptProperties(), key = p.getProperty('PAYU_KEY'), salt = p.getProperty('PAYU_SALT');
  if (!key || !salt) return null;
  var test = p.getProperty('PAYU_MODE') === 'test';
  return { key: key, salt: salt, test: test,
    payUrl: test ? 'https://test.payu.in/_payment' : 'https://secure.payu.in/_payment',
    verifyUrl: test ? 'https://test.payu.in/merchant/postservice.php?form=2' : 'https://info.payu.in/merchant/postservice.php?form=2' };
}
function sha512_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_512, s, Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + ((b < 0 ? b + 256 : b)).toString(16)).slice(-2); }).join('');
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function sheet_() {
  var p = PropertiesService.getScriptProperties(), id = p.getProperty('SHEET_ID'), ss;
  if (id) ss = SpreadsheetApp.openById(id);
  else { ss = SpreadsheetApp.create(W.SHEET); p.setProperty('SHEET_ID', ss.getId()); }
  var sh = ss.getSheets()[0];
  if (sh.getLastRow() === 0) { sh.appendRow(W.HEAD); sh.setFrozenRows(1); }
  return sh;
}
function digits_(p) { var d = String(p || '').replace(/\D/g, ''); if (d.length === 10) d = '91' + d; return d.length >= 11 && d.length <= 15 ? d : ''; }
function clean_(s, n) { return String(s || '').replace(/[<>|&"']/g, ' ').replace(/\s+/g, ' ').trim().slice(0, n); }

/** Run once after adding PAYU_KEY and PAYU_SALT. */
function setupWorkshop() {
  var c = cfg_(); if (!c) throw new Error('Add PAYU_KEY and PAYU_SALT in Script properties first.');
  sheet_(); UrlFetchApp.fetch('https://info.payu.in/', { muteHttpExceptions: true });
  Logger.log('Ready (' + (c.test ? 'TEST' : 'LIVE') + ' mode). Web app URL: ' + ScriptApp.getService().getUrl());
}

function doGet() { return json_({ ok: true, service: 'nishlab-workshop' }); }

function doPost(e) {
  // PayU redirects the student's browser here with form fields (txnid, status, hash ...)
  if (e && e.parameter && e.parameter.txnid && e.parameter.mihpayid !== undefined) return payuReturn_(e);
  var req; try { req = JSON.parse(e.postData.contents); } catch (x) { return json_({ ok: false, error: 'Bad request.' }); }
  if (req.action === 'workshop_order') return order_(req);
  return json_({ ok: false, error: 'Unknown action.' });
}

function order_(req) {
  var c = cfg_(); if (!c) return json_({ ok: false, error: 'Online payment is not switched on yet.' });
  var phone = digits_(req.phone), name = clean_(req.name, 60), email = clean_(req.email, 100);
  if (!phone || name.length < 2 || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return json_({ ok: false, error: 'Please check your name, mobile number and email.' });
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var txnid = 'WS' + Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyMMddHHmmss') + Math.floor(Math.random() * 900 + 100);
    var back = ScriptApp.getService().getUrl();
    var f = { key: c.key, txnid: txnid, amount: W.FEE, productinfo: W.PRODUCT, firstname: name.split(' ')[0], email: email, phone: phone.slice(-10),
      surl: back, furl: back, udf1: phone, udf2: '', udf3: '', udf4: '', udf5: '' };
    // PayU request hash: key|txnid|amount|productinfo|firstname|email|udf1..udf5||||||salt. The amount is fixed here, never taken from the browser.
    f.hash = sha512_([f.key, f.txnid, f.amount, f.productinfo, f.firstname, f.email, f.udf1, f.udf2, f.udf3, f.udf4, f.udf5, '', '', '', '', '', c.salt].join('|'));
    sheet_().appendRow([txnid, new Date(), name, phone, email, 'Pending', W.FEE, '', c.test ? 'test' : 'live', '', '', JSON.stringify(req.utm || {})]);
    return json_({ ok: true, payu: { action: c.payUrl, fields: f } });
  } finally { lock.releaseLock(); }
}

function payuVerify_(c, txnid) {
  try {
    var cmd = 'verify_payment';
    var res = UrlFetchApp.fetch(c.verifyUrl, { method: 'post', muteHttpExceptions: true, payload: { key: c.key, command: cmd, var1: txnid, hash: sha512_([c.key, cmd, txnid, c.salt].join('|')) } });
    var j = JSON.parse(res.getContentText()), t = j && j.transaction_details && j.transaction_details[txnid];
    return t ? { status: String(t.status || ''), amount: Number(t.amt || t.transaction_amount || 0), payuId: t.mihpayid || '' } : { status: 'unknown', amount: 0, payuId: '' };
  } catch (err) { return null; }
}

function payuReturn_(e) {
  var c = cfg_(), p = e.parameter, txnid = clean_(p.txnid, 40);
  if (!c) return page_('Payment', 'Online payment is not switched on yet.', false);
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = sheet_(), vals = sh.getDataRange().getValues(), row = -1;
    for (var i = 1; i < vals.length; i++) if (vals[i][0] === txnid) { row = i + 1; break; }
    if (row < 0) return page_('Payment', 'We could not find this payment. Please message us on WhatsApp with your transaction ID: ' + txnid, false);
    var v = payuVerify_(c, txnid);                 // PayU is asked directly; the browser redirect alone is never trusted
    if (!v) return page_('Payment', 'We could not confirm your payment right now. If money was deducted, it is safe, and we will confirm it on WhatsApp. Reference: ' + txnid, false);
    var ok = v.status === 'success' && v.amount === Number(W.FEE);
    var mismatch = v.status === 'success' && !ok;
    var r = sh.getRange(row, 1, 1, W.HEAD.length).getValues()[0];
    sh.getRange(row, 6).setValue(mismatch ? 'Mismatch' : ok ? 'Paid' : (v.status === 'pending' ? 'Pending' : 'Failed'));
    sh.getRange(row, 8).setValue(v.payuId); sh.getRange(row, 10).setValue(new Date());
    if (ok && !r[10]) {                            // idempotent: one receipt per payment
      sh.getRange(row, 11).setValue('yes');
      try {
        MailApp.sendEmail({ to: r[4], name: W.FROM_NAME, replyTo: W.REPLY_TO, subject: 'Payment received: NISHLAB 2-Day AutoCAD & SolidWorks Workshop',
          body: 'Hi ' + String(r[2]).split(' ')[0] + ',\n\nWe have received your payment of Rs ' + W.FEE + ' for the NISHLAB CREATIONS 2-Day Practical AutoCAD & SolidWorks Workshop (19-20 December 2026, live online).\n\nReference: ' + txnid + '\nPayU ID: ' + v.payuId +
            '\n\nPayU has confirmed your payment, so your seat is booked. Joining details and the schedule will follow on email and WhatsApp.\n\nNISHLAB CREATIONS\nC.G.S. Colony, Sector 7, Antop Hill, Mumbai 400037\n+91 84240 99617 | nishad@nishlabcreations.com' });
      } catch (m) {}
    }
    return ok ? page_('', '', true, txnid, 'paid') : (mismatch || v.status === 'pending' ? page_('', '', true, txnid, 'check') : page_('', '', false, txnid));
  } finally { lock.releaseLock(); }
}

/** The student's browser is inside Apps Script's frame, so send the top window to the site's own pages. */
function page_(title, msg, ok, ref, st) {
  var dest = ref ? (ok ? W.SITE + '/thanks?ref=' + encodeURIComponent(ref) + '&s=' + (st || 'check') : W.SITE + '/failed?ref=' + encodeURIComponent(ref)) : '';
  var html = '<!DOCTYPE html><html><head><meta charset="utf-8"><base target="_top"></head><body style="font-family:Arial;padding:24px">' +
    (dest ? '<p>Please wait…</p><script>window.top.location.href=' + JSON.stringify(dest) + ';</script><noscript><a href="' + dest + '">Continue</a></noscript>' : '<h2>' + title + '</h2><p>' + msg + '</p><p><a href="' + W.SITE + '">Back to the workshop page</a></p>') + '</body></html>';
  return HtmlService.createHtmlOutput(html).setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
