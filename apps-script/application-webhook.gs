// Application webhook for thyrocarejobs.in (index.html → GOOGLE_SHEET_WEBHOOK_URL).
// Apps Script project "Untitled project" bound to sheet "Phlebo Applications", owned by
// secondmedic.official@gmail.com. After editing: Deploy → Manage deployments → Edit → New version.
//
// hiringphlebo.thyrocarejobs.in (and /hiringphlebo/) → tab "📋 Raw Data"
// thyrocarejobs.in                                    → tab "Meta Leads app"
// Tabs are found by id (the gid in the sheet URL) so renaming them doesn't break this.
//
// The form-first (Google) page posts twice per applicant, same application_id:
//   stage "Form submitted"  – pincode blank
//   stage "Pincode checked" – pincode filled in (once per pincode the applicant tries)
// Later posts for the same applicant replace their row in place instead of adding another, so
// each applicant ends up as one row holding their latest details and pincode. Replacing in place (not
// deleting + appending) keeps the formula columns after H on "📋 Raw Data" intact.
//
// The page treats any reply other than exactly "OK" as a failed save (and then fires no
// Google Ads conversion), so doPost must keep replying "OK" on success.
const RAW_DATA_GID = 1573469634;
const META_LEADS_APP_GID = 929838896;
const COL_PINCODE = 2;      // B
const COL_PHONE = 4;        // D
const SEARCH_ROWS = 500;    // how far back to look for the applicant's earlier row
const ROW_CACHE_SECONDS = 6 * 60 * 60;

function doGet() {
  return ContentService.createTextOutput("✅ Web App is online.");
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const data = JSON.parse(e.postData.contents);
    // index.html sends page; pages cached from before that change only send source ("Google" on the Google page).
    const google = data.page ? data.page === 'google' : data.source === 'Google';
    const gid = google ? RAW_DATA_GID : META_LEADS_APP_GID;
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    // If the tab was deleted, keep the lead in the first tab instead of losing it.
    const sheet = ss.getSheets().find((s) => s.getSheetId() === gid) || ss.getSheets()[0];

    // Columns A–H, in the exact order of the headers. Never write more than 8 values.
    const values = [
      data.timestamp,
      data.pincode,
      data.name,
      data.phone,
      data.experience_years,
      data.vacutainer_experience,
      data.qualification,
      data.equipment
    ];

    lock.waitLock(20000);
    let row = findRowToReplace(sheet, data);
    if (row) {
      sheet.getRange(row, 1, 1, values.length).setValues([values]);
    } else {
      sheet.appendRow(values);
      row = sheet.getLastRow();
    }
    SpreadsheetApp.flush();
    rememberRow(sheet, data.application_id, row);

    return ContentService.createTextOutput("OK");
  } catch (err) {
    console.error(err);
    return ContentService.createTextOutput("Error: " + err.message);
  } finally {
    lock.releaseLock();
  }
}

// Row this applicant's pincode should go into, or 0 to append a new row:
//  1. the row written earlier for the same application_id (remembered for 6 hours), or
//  2. failing that, and only when this post has a pincode, the latest row in the last SEARCH_ROWS
//     rows with the same phone and a blank pincode.
// Either way the row's phone must still match, so a moved or deleted row is never overwritten.
function findRowToReplace(sheet, data) {
  const phone = digits(data.phone);
  if (!phone) return 0;
  const last = sheet.getLastRow();
  if (last < 1) return 0;

  const cached = Number(CacheService.getScriptCache().get(rowKey(sheet, data.application_id)) || 0);
  if (cached >= 1 && cached <= last &&
      digits(sheet.getRange(cached, COL_PHONE).getDisplayValue()) === phone) {
    return cached;
  }
  if (!String(data.pincode || '').trim()) return 0;

  const first = Math.max(1, last - SEARCH_ROWS + 1);
  const block = sheet.getRange(first, COL_PINCODE, last - first + 1, COL_PHONE - COL_PINCODE + 1).getDisplayValues();
  for (let i = block.length - 1; i >= 0; i--) {
    const pincode = String(block[i][0]).trim();
    const rowPhone = digits(block[i][COL_PHONE - COL_PINCODE]);
    if (rowPhone === phone && pincode === '') return first + i;
  }
  return 0;
}

function rememberRow(sheet, applicationId, row) {
  if (!applicationId) return;
  CacheService.getScriptCache().put(rowKey(sheet, applicationId), String(row), ROW_CACHE_SECONDS);
}

function rowKey(sheet, applicationId) {
  return 'row:' + sheet.getSheetId() + ':' + applicationId;
}

function digits(v) {
  return String(v == null ? '' : v).replace(/\D/g, '').slice(-10);
}
