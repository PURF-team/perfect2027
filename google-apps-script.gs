/**
 * PURF 2027 responses: receives ideas from the real site (perfect2027)
 * and writes one row per person into the tab "Responses" of this Google Sheet.
 * Paste this whole file into Extensions > Apps Script (replace what's there),
 * then Deploy > Manage deployments > pencil > Version: New version > Deploy.
 */
const TAB = 'Responses';
const NOTIFY_EMAIL = '';           // optional: put your email here to get a note for every new idea
const HEADERS = ['No.', 'Submitted at', 'Your name', 'Your brand',
                 'Your first idea or anything we can help', 'Page', 'Device'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (data.website) return json_({ ok: true, id: 0 });            // spam bot filled the hidden field
    const idea = clean_(data.idea, 500);
    if (idea.length < 3) return json_({ ok: false, error: 'empty idea' });
    const name = clean_(data.yourName != null ? data.yourName : data.name, 80);
    const brand = clean_(data.brand, 80);
    const page = clean_(data.page, 300);

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(TAB) || ss.insertSheet(TAB);
    if (sh.getLastRow() === 0) {
      sh.appendRow(HEADERS);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
      sh.setColumnWidth(5, 420);
    }
    const id = sh.getLastRow();                                      // row 1 is the header, so the first idea is No. 1
    sh.appendRow([id, new Date(), name, brand, idea, page, clean_(data.ua, 200)]);

    if (NOTIFY_EMAIL) {
      MailApp.sendEmail(NOTIFY_EMAIL, 'New PURF 2027 idea #' + id + ' from ' + (name || 'someone') +
        (brand ? ' (' + brand + ')' : ''), idea);
    }
    return json_({ ok: true, id: id });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// Visit the web app URL in a browser to check it's live.
function doGet() {
  return json_({ ok: true, message: 'PURF 2027 responses inbox is live' });
}

function clean_(v, max) {
  // trim, cap length, and stop text starting with = + - @ from being read as a formula
  return String(v == null ? '' : v).trim().slice(0, max).replace(/^[=+\-@]/, "'$&");
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
