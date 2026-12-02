// Application webhook for thyrocarejobs.in (index.html → GOOGLE_SHEET_WEBHOOK_URL).
// Apps Script project "Untitled project" bound to sheet "Phlebo Applications", owned by
// secondmedic.official@gmail.com. After editing: Deploy → Manage deployments → Edit → New version.
//
// hiringphlebo.thyrocarejobs.in (and /hiringphlebo/) → tab "📋 Raw Data"
// thyrocarejobs.in                                    → tab "Meta Leads app"
// Tabs are found by id (the gid in the sheet URL) so renaming them doesn't break this.
const RAW_DATA_GID = 1573469634;
const META_LEADS_APP_GID = 929838896;

function doGet() {
  return ContentService.createTextOutput("✅ Web App is online.");
}

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    // index.html sends page; pages cached from before that change only send source ("Google" on the Google page).
    const google = data.page ? data.page === 'google' : data.source === 'Google';
    const gid = google ? RAW_DATA_GID : META_LEADS_APP_GID;
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    // If the tab was deleted, keep the lead in the first tab instead of losing it.
    const sheet = ss.getSheets().find((s) => s.getSheetId() === gid) || ss.getSheets()[0];

    // Append row in the exact order of your headers
    sheet.appendRow([
      data.timestamp,
      data.pincode,
      data.name,
      data.phone,
      data.experience_years,
      data.vacutainer_experience,
      data.qualification,
      data.equipment
    ]);

    return ContentService.createTextOutput("OK");
  } catch (err) {
    console.error(err);
    return ContentService.createTextOutput("Error: " + err.message);
  }
}
