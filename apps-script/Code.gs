/**
 * Candler Park Golf Trust: back deck pledge collector.
 * Bound to the "CPGT Back Deck Pledges" Google Sheet. Deployed as a web app
 * (execute as owner, access: anyone). The pledge page posts here and reads the total.
 *
 * Columns: Submitted, Name, Email, Phone, Amount, Recognition, Committees, Note,
 * Counted, Status, Source page. Set Counted to FALSE to leave a row out of the meter.
 */
var SHEET_NAME = 'Pledges';
var GOAL = 50000;
var MAX_AMOUNT = 10000000;

function doGet(e) {
  return json_(totals_());
}

function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents || '{}');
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
