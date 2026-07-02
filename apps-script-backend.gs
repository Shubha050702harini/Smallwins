/**
 * SETUP INSTRUCTIONS
 * 1. Go to sheets.google.com, create a new blank Google Sheet.
 *    Name it whatever you like, e.g. "Savings Challenge Data".
 * 2. In the sheet, go to Extensions > Apps Script.
 * 3. Delete any starter code in the editor, and paste this whole file in.
 * 4. Click the Save icon (floppy disk).
 * 5. Click "Deploy" (top right) > "New deployment".
 * 6. Click the gear icon next to "Select type" and choose "Web app".
 * 7. Set:
 *      Execute as: Me
 *      Who has access: Anyone
 * 8. Click "Deploy". Authorize the permissions when Google asks.
 * 9. Copy the "Web app URL" it gives you — looks like:
 *      https://script.google.com/macros/s/XXXXXXX/exec
 * 10. Paste that URL into the app's index.html where it says
 *     SCRIPT_URL = 'PASTE_YOUR_APPS_SCRIPT_URL_HERE'
 *
 * That's it — this script just stores one JSON blob in cell A1 of a
 * sheet called "Data" (it creates that sheet automatically) and lets
 * the app read/write it.
 */

function doGet(e) {
  const sheet = getDataSheet();
  const json = sheet.getRange('A1').getValue();
  return ContentService
    .createTextOutput(json && json.toString().trim() ? json : '{}')
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const sheet = getDataSheet();
  const body = e.postData && e.postData.contents ? e.postData.contents : '{}';
  sheet.getRange('A1').setValue(body);
  return ContentService
    .createTextOutput(JSON.stringify({ status: 'ok' }))
    .setMimeType(ContentService.MimeType.JSON);
}

function getDataSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('Data');
  if (!sheet) {
    sheet = ss.insertSheet('Data');
  }
  return sheet;
}
