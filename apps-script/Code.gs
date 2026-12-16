/**
 * Candler Park Golf Trust: back deck pledge collector.
 * Bound to the "CPGT Back Deck Pledges" Google Sheet. Deployed as a web app
 * (execute as owner, access: anyone). The pledge page posts here and reads the total.
 *
 * Columns: Submitted, Name, Email, Phone, Amount, Recognition, Committees, Note,
 * Counted, Status, Source page. Set Counted to FALSE to leave a row out of the meter.
 *
 * The homepage Get Involved form posts here too, with kind 'interest' (volunteers and
 * working groups) or 'meeting' (businesses asking to meet the board). Those rows go to
 * the "Interest" tab (created on first use) and each one emails NOTIFY_EMAILS.
 */
var SHEET_NAME = 'Pledges';
var INTEREST_SHEET = 'Interest';
var INTEREST_HEADERS = ['Submitted', 'Type', 'Name', 'Email', 'Phone', 'Organization', 'Role', 'Interests', 'Note', 'Status', 'Owner', 'Source page'];
// Who gets an email for each new sign-up or meeting request. Add board members' addresses here.
var NOTIFY_EMAILS = ['candlerparkgolftrust@gmail.com'];
var GOAL = 50000;
var MAX_AMOUNT = 10000000;

function doGet(e) {
  return json_(totals_());
}

function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents || '{}');
    if (data.kind === 'interest' || data.kind === 'meeting') return interest_(data);
    if (data.website) { var h = totals_(); return json_({ ok: true, total: h.total, count: h.count }); } // honeypot
    var name = clean_(data.name, 120);
    var email = clean_(data.email, 200);
    var amount = Number(data.amount);
    if (!name || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return json_({ ok: false, error: 'missing name or email' });
    if (!(amount >= 1 && amount <= MAX_AMOUNT)) return json_({ ok: false, error: 'invalid amount' });

    var cache = CacheService.getScriptCache();
    var key = 'p_' + Utilities.base64EncodeWebSafe(email.toLowerCase()).slice(0, 200);
    if (cache.get(key)) return json_({ ok: false, error: 'please wait a minute before pledging again' });
    cache.put(key, '1', 60);

    var lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      sheet_().appendRow([
        new Date(),
        name,
        email,
        clean_(data.phone, 40),
        Math.round(amount * 100) / 100,
        clean_(data.recognition, 40) || 'Name OK',
        (data.committees || []).map(function (c) { return clean_(c, 60); }).join(', '),
        clean_(data.note, 2000),
        true,
        'New',
        clean_(data.page, 300)
      ]);
    } finally {
      lock.releaseLock();
    }
    var t = totals_();
    return json_({ ok: true, total: t.total, count: t.count });
  } catch (err) {
    return json_({ ok: false, error: 'server error' });
  }
}

function interest_(data) {
  if (data.website) return json_({ ok: true }); // honeypot
  var kind = data.kind === 'meeting' ? 'Meeting request' : 'Get involved';
  var name = clean_(data.name, 120);
  var email = clean_(data.email, 200);
  if (!name || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return json_({ ok: false, error: 'missing name or email' });

  var cache = CacheService.getScriptCache();
  var key = 'i_' + Utilities.base64EncodeWebSafe(email.toLowerCase()).slice(0, 200);
  if (cache.get(key)) return json_({ ok: false, error: 'please wait a minute before sending again' });
  cache.put(key, '1', 60);

  var row = {
    phone: clean_(data.phone, 40),
    org: clean_(data.org, 200),
    title: clean_(data.title, 120),
    interests: (data.interests || []).slice(0, 12).map(function (c) { return clean_(c, 80); }).join(', '),
    note: clean_(data.note, 3000),
    page: clean_(data.page, 300)
  };

  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    interestSheet_().appendRow([new Date(), kind, name, email, row.phone, row.org, row.title, row.interests, row.note, 'New', '', row.page]);
  } finally {
    lock.releaseLock();
  }

  try {
    var subject = kind === 'Meeting request'
      ? 'CPGT meeting request: ' + (row.org || name)
      : 'CPGT get involved: ' + name + (row.interests ? ' (' + row.interests + ')' : '');
    var body = [
      kind + ' from the website',
      '',
      'Name: ' + name,
      'Email: ' + email,
      row.phone ? 'Phone: ' + row.phone : '',
      row.org ? 'Organization: ' + row.org + (row.title ? ' (' + row.title + ')' : '') : '',
      'Interested in: ' + row.interests,
      row.note ? '\nNote:\n' + row.note : '',
      '',
      'Reply to this email to answer them directly. All sign-ups: ' + SpreadsheetApp.getActiveSpreadsheet().getUrl()
    ].filter(function (l) { return l !== ''; }).join('\n');
    MailApp.sendEmail({ to: NOTIFY_EMAILS.join(','), replyTo: email, subject: subject, body: body });
  } catch (mailErr) {
    // The row is saved even if the email fails (for example, the daily mail quota).
  }
  return json_({ ok: true });
}

function interestSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(INTEREST_SHEET);
  if (!sh) {
    sh = ss.insertSheet(INTEREST_SHEET);
    sh.appendRow(INTEREST_HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, INTEREST_HEADERS.length).setFontWeight('bold');
  }
  return sh;
}

function totals_() {
  var values = sheet_().getDataRange().getValues();
  var total = 0, count = 0;
  for (var i = 1; i < values.length; i++) {
    var amount = Number(values[i][4]);
    var counted = values[i][8];
    if (counted === false || String(counted).toUpperCase() === 'FALSE') continue;
    if (amount > 0) { total += amount; count++; }
  }
  return { total: total, count: count, goal: GOAL };
}

function sheet_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
}

function clean_(v, max) {
  // Strip leading formula characters so a pledge can never inject a spreadsheet formula.
  return String(v == null ? '' : v).replace(/^[=+\-@]+/, '').trim().slice(0, max);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
