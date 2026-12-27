/**
 * Saves landing-page RSVPs into the Google Sheet this script is attached to.
 *
 * 1. Create a Google Sheet, then open Extensions > Apps Script.
 * 2. Replace the code there with this file and save.
 * 3. Deploy > New deployment > Web app.
 *    Execute as: Me.  Who has access: Anyone.
 * 4. Authorise it, then copy the Web app URL (it ends in /exec).
 * 5. Paste that URL into RSVP_ENDPOINT near the bottom of index.html.
 *
 * After changing this script, use Deploy > Manage deployments > Edit >
 * New version, so the URL stays the same.
 */
const SHEET_NAME = 'RSVP';
const HEADERS = ['Submitted at', 'Full name', 'Community role', 'Attendees', 'Notes'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const p = (e && e.parameter) || {};
    const name = clean(p.guestName, 120);
    if (!name) return reply({ ok: false, error: 'Name is required' });

    const book = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = book.getSheetByName(SHEET_NAME) || book.insertSheet(SHEET_NAME);
    if (sheet.getLastRow() === 0) sheet.appendRow(HEADERS);
    sheet.appendRow([new Date(), name, clean(p.guestRole, 60), clean(p.guestCount, 5), clean(p.guestNotes, 500)]);
    return reply({ ok: true });
  } catch (error) {
    return reply({ ok: false, error: String(error) });
  } finally {
    lock.releaseLock();
  }
}

// Stops a typed entry such as "=IMPORTXML(...)" from running as a formula.
function clean(value, max) {
  const text = String(value || '').trim().slice(0, max);
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}

function reply(body) {
  return ContentService.createTextOutput(JSON.stringify(body)).setMimeType(ContentService.MimeType.JSON);
}
