/**
 * Big Fruit Loop — phone sign-up receiver
 * Paste into Apps Script (replace everything), Save, then:
 * Deploy > Manage deployments > pencil icon > Version: "New version" > Deploy
 * (that keeps the same /exec URL the website already uses)
 */
var SHEET_ID = '1VnEcY_s94OCli4E5sfCKixkfDTgPBbG42CXgTn0NZrk';
var HEADERS = ['Submitted (Eastern)', 'Phone', 'Agreed to texts', 'Page', 'Device'];

function getSheet_() {
  var sheet = SpreadsheetApp.openById(SHEET_ID).getSheets()[0];
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var p = (e && e.parameter) || {};
    var phone = String(p.phone || '').slice(0, 40);
    if (phone.replace(/\D/g, '').length < 10) return ContentService.createTextOutput('bad');
    var when = Utilities.formatDate(new Date(), 'America/New_York', 'MMM d, yyyy  h:mm:ss a');
    getSheet_().appendRow([
      when,
      "'" + phone,                      // apostrophe keeps Sheets from mangling the number
      p.consent === 'yes' ? 'YES' : 'NO',
      String(p.page || '').slice(0, 200),
      String(p.ua || '').slice(0, 300)
    ]);
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}

// Open the /exec URL in a browser to check the deployment is live (adds nothing to the sheet).
function doGet() {
  getSheet_();
  return ContentService.createTextOutput('Big Fruit Loop sign-up endpoint is live.');
}

// Run this once from the editor (select "testRow" > Run) to grant access and see a test row appear.
function testRow() {
  doPost({ parameter: { phone: '555-555-0100 TEST', consent: 'yes', page: '/editor-test', ua: 'Apps Script editor' } });
}
