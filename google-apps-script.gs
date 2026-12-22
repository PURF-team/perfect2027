/**
 * PURF 2027 idea inbox: receives submissions from the website and
 * writes one row per person into this Google Sheet (tab "Ideas 2027").
 * Paste this whole file into Extensions > Apps Script (replace what's there),
 * then Deploy > Manage deployments > pencil > Version: New version > Deploy.
 */
const SHEET_NAME = 'Ideas 2027';
const NOTIFY_EMAIL = '';   // optional: put your email here to get a note for every new idea
const HEADERS = ['Idea #', 'Timestamp', 'Name', 'Idea', 'Page', 'Device'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (data.website) return json_({ ok: true, id: 0 });            // spam bot filled the hidden field
    const idea = clean_(data.idea, 500);
    const name = clean_(data.name, 80);
    if (idea.length < 3) return json_({ ok: false, error: 'empty idea' });

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    if (sh.getLastRow() === 0) {
      sh.appendRow(HEADERS);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    }
    const id = sh.getLastRow();                                      // row 1 is the header, so the first idea is #1
    sh.appendRow([id, new Date(), name, idea, clean_(data.page, 300), clean_(data.ua, 200)]);

    if (NOTIFY_EMAIL) {
      MailApp.sendEmail(NOTIFY_EMAIL, 'New PURF 2027 idea #' + id + ' from ' + (name || 'someone'), idea);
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
  return json_({ ok: true, message: 'PURF idea inbox is live' });
}

function clean_(v, max) {
  // trim, cap length, and stop text starting with = + - @ from being read as a formula
  return String(v == null ? '' : v).trim().slice(0, max).replace(/^[=+\-@]/, "'$&");
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
