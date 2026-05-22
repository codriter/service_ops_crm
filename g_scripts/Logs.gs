/**
 * Logging and safe placeholder helpers.
 */

function writeLog(action, entityType, entityId, status, message) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  writeLog_(ss, action, entityType, entityId, status, message);
}

function writeLog_(ss, action, entityType, entityId, status, message) {
  if (!ss) {
    return;
  }

  var sheet = getOrCreateSheet_(ss, SERVICEOPS.SHEETS.LOGS);
  applyHeader_(sheet, SERVICEOPS.HEADERS.Logs);
  applyBaseFormatting_(sheet, SERVICEOPS.HEADERS.Logs);

  sheet.appendRow([
    new Date(),
    action || '',
    entityType || '',
    entityId || '',
    status || '',
    message || '',
    getActiveUserEmail_()
  ]);

  var lastRow = sheet.getLastRow();
  sheet.getRange(lastRow, 1).setNumberFormat('yyyy-mm-dd hh:mm');
  sheet.getRange(lastRow, 6).setWrap(true);
}

function showNotImplemented_(action, message) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  writeLog_(
    ss,
    action,
    'Menu Item',
    '',
    SERVICEOPS.LOG_STATUS.SKIPPED,
    message
  );
  showAlert_(action, message);
}
