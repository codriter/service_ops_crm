/**
 * Shared sheet, settings, formatting, and low-level helper functions.
 */

function getSetting(key) {
  return getSetting_(SpreadsheetApp.getActiveSpreadsheet(), key);
}

function setSetting(key, value) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  setSetting_(ss, key, value, '');
  writeLog_(
    ss,
    'Set Setting',
    'Setting',
    key,
    SERVICEOPS.LOG_STATUS.SUCCESS,
    'Setting updated.'
  );
}

function getOrCreateSheet_(ss, sheetName) {
  var existing = ss.getSheetByName(sheetName);
  if (existing) {
    return existing;
  }

  var firstSheet = ss.getSheets()[0];
  if (
    sheetName === SERVICEOPS.SHEETS.DASHBOARD &&
    ss.getSheets().length === 1 &&
    firstSheet &&
    !isRequiredSheetName_(firstSheet.getName()) &&
    isSheetBlank_(firstSheet)
  ) {
    firstSheet.setName(sheetName);
    return firstSheet;
  }

  return ss.insertSheet(sheetName);
}

function orderSheets_(ss) {
  SERVICEOPS.SHEET_ORDER.forEach(function (sheetName, index) {
    var sheet = ss.getSheetByName(sheetName);
    if (sheet) {
      ss.setActiveSheet(sheet);
      ss.moveActiveSheet(index + 1);
    }
  });
}

function applyHeader_(sheet, headers) {
  if (!headers || headers.length === 0) {
    return;
  }

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
}

function applyBaseFormatting_(sheet, headers) {
  if (!headers || headers.length === 0) {
    return;
  }

  var headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange
    .setFontWeight('bold')
    .setBackground('#f1f3f4')
    .setFontColor('#202124')
    .setWrap(true);

  sheet.setFrozenRows(1);

  if (shouldHaveFilter_(sheet.getName()) && !sheet.getFilter()) {
    sheet.getRange(1, 1, Math.max(2, sheet.getMaxRows()), headers.length).createFilter();
  }
}

function applyNumberFormats_(sheetName, sheet, headers) {
  var dateColumns = {
    Requests: ['Preferred Date', 'Next Follow-up Date'],
    Clients: ['First Request Date'],
    Jobs: ['Scheduled Date'],
    FollowUps: ['Due Date'],
    Payments: ['Due Date', 'Paid Date'],
    FormResponses: ['Preferred Service Date']
  };
  var dateTimeColumns = {
    Requests: ['Created At', 'Last Contacted At'],
    Clients: ['Last Contacted At'],
    FollowUps: ['Completed At'],
    Logs: ['Timestamp'],
    FormResponses: ['Timestamp']
  };
  var currencyColumns = {
    Requests: ['Quote Amount'],
    Clients: ['Total Revenue'],
    Payments: ['Amount']
  };
  var timeColumns = {
    Jobs: ['Start Time', 'End Time']
  };
  var numberColumns = {
    Clients: ['Total Requests'],
    Jobs: ['Estimated Hours', 'Actual Hours'],
    Technicians: ['Max Jobs Per Day', 'Current Open Jobs']
  };
  var wrapColumns = {
    Requests: ['Address', 'Description', 'Quote PDF URL', 'Notes'],
    Clients: ['Address', 'Notes'],
    Jobs: ['Job Notes'],
    Technicians: ['Skills', 'Notes'],
    FollowUps: ['Notes'],
    Payments: ['Payment Link', 'Notes'],
    EmailTemplates: ['Body'],
    Logs: ['Message'],
    ReadMe: ['Details']
  };

  applyFormatByHeader_(sheet, headers, dateColumns[sheetName], 'yyyy-mm-dd');
  applyFormatByHeader_(sheet, headers, dateTimeColumns[sheetName], 'yyyy-mm-dd hh:mm');
  applyFormatByHeader_(sheet, headers, currencyColumns[sheetName], '$#,##0.00');
  applyFormatByHeader_(sheet, headers, timeColumns[sheetName], 'hh:mm');
  applyFormatByHeader_(sheet, headers, numberColumns[sheetName], '0');
  applyWrapByHeader_(sheet, headers, wrapColumns[sheetName]);
}

function applyColumnWidths_(sheetName, sheet, headers) {
  if (!headers || headers.length === 0) {
    return;
  }

  for (var i = 1; i <= headers.length; i += 1) {
    sheet.setColumnWidth(i, 145);
  }

  var wideColumns = {
    Requests: {
      'Client Name': 190,
      Email: 230,
      Address: 260,
      Description: 420,
      'Quote PDF URL': 320,
      Notes: 320
    },
    Clients: {
      'Client Name': 210,
      Email: 230,
      Address: 300,
      Notes: 320
    },
    Jobs: {
      'Assigned Technician': 210,
      'Job Notes': 340
    },
    Technicians: {
      Email: 230,
      Skills: 320,
      Notes: 320
    },
    FollowUps: {
      'Client Name': 210,
      Owner: 220,
      Notes: 360
    },
    Payments: {
      'Payment Link': 320,
      Notes: 320
    },
    Logs: {
      Action: 230,
      Message: 620,
      User: 230
    },
    FormResponses: {
      'Client Name': 210,
      Email: 230,
      Address: 300,
      'Request Description': 420
    },
    ReadMe: {
      Section: 260,
      Details: 760
    }
  };

  var widths = wideColumns[sheetName] || {};
  Object.keys(widths).forEach(function (headerName) {
    var column = columnIndex_(headers, headerName);
    if (column > 0) {
      sheet.setColumnWidth(column, widths[headerName]);
    }
  });
}

function writeSettingsLists_(sheet) {
  SERVICEOPS.SETTINGS_LIST_COLUMNS.forEach(function (listConfig) {
    var values = mergeSettingsListValues_(sheet, listConfig.column, SERVICEOPS.LISTS[listConfig.key]);
    sheet.getRange(1, listConfig.column).setValue(listConfig.title);
    sheet.getRange(1, listConfig.column).setFontWeight('bold').setBackground('#f1f3f4');

    if (values.length > 0) {
      sheet.getRange(2, listConfig.column, values.length, 1).setValues(values.map(toSingleCellRow_));
    }

    sheet.setColumnWidth(listConfig.column, 210);
  });
}

function mergeSettingsListValues_(sheet, column, defaults) {
  var existing = getNonEmptyColumnValues_(sheet, column, 2);
  var merged = existing.slice();

  (defaults || []).forEach(function (value) {
    if (merged.indexOf(value) === -1) {
      merged.push(value);
    }
  });

  return merged;
}

function upsertSetting_(ss, key, value, note, forceValue) {
  var sheet = getOrCreateSheet_(ss, SERVICEOPS.SHEETS.SETTINGS);
  var row = findFirstValueRow_(sheet, 1, key);

  if (row === -1) {
    sheet.appendRow([key, value, note || '']);
    setProperty_(key, value);
    return;
  }

  var valueCell = sheet.getRange(row, 2);
  var existingValue = valueCell.getValue();

  if (forceValue || existingValue === '' || existingValue === null) {
    valueCell.setValue(value);
  }

  var noteCell = sheet.getRange(row, 3);
  if (!noteCell.getValue() && note) {
    noteCell.setValue(note);
  }

  setProperty_(key, String(valueCell.getValue()));
}

function setSetting_(ss, key, value, note) {
  upsertSetting_(ss, key, value, note || '', true);
}

function getSetting_(ss, key) {
  var sheet = ss.getSheetByName(SERVICEOPS.SHEETS.SETTINGS);
  if (!sheet) {
    return '';
  }

  var row = findFirstValueRow_(sheet, 1, key);
  if (row === -1) {
    return '';
  }

  return String(sheet.getRange(row, 2).getValue() || '');
}

function upsertEmailTemplate_(sheet, key, subject, body) {
  var row = findFirstValueRow_(sheet, 1, key);

  if (row === -1) {
    sheet.appendRow([key, subject, body]);
    return;
  }

  if (!sheet.getRange(row, 2).getValue()) {
    sheet.getRange(row, 2).setValue(subject);
  }

  if (!sheet.getRange(row, 3).getValue()) {
    sheet.getRange(row, 3).setValue(body);
  }
}

function applyValidationFromSettings_(ss, sheetName, headerName, listRange) {
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet || !listRange) {
    return;
  }

  var headers = SERVICEOPS.HEADERS[sheetName];
  var column = columnIndex_(headers, headerName);
  if (column === -1) {
    return;
  }

  var validation = SpreadsheetApp.newDataValidation()
    .requireValueInRange(listRange, true)
    .setAllowInvalid(false)
    .build();

  sheet.getRange(2, column, Math.max(1, sheet.getMaxRows() - 1), 1).setDataValidation(validation);
}

function getSettingsListRange_(settingsSheet, listKey) {
  var listConfig = SERVICEOPS.SETTINGS_LIST_COLUMNS.filter(function (item) {
    return item.key === listKey;
  })[0];

  if (!listConfig) {
    return null;
  }

  var values = getNonEmptyColumnValues_(settingsSheet, listConfig.column, 2);
  var count = Math.max(1, values.length);
  return settingsSheet.getRange(2, listConfig.column, count, 1);
}

function applyFormatByHeader_(sheet, headers, headerNames, numberFormat) {
  if (!headerNames) {
    return;
  }

  headerNames.forEach(function (headerName) {
    var column = columnIndex_(headers, headerName);
    if (column > 0) {
      sheet.getRange(2, column, Math.max(1, sheet.getMaxRows() - 1), 1).setNumberFormat(numberFormat);
    }
  });
}

function applyWrapByHeader_(sheet, headers, headerNames) {
  if (!headerNames) {
    return;
  }

  headerNames.forEach(function (headerName) {
    var column = columnIndex_(headers, headerName);
    if (column > 0) {
      sheet.getRange(2, column, Math.max(1, sheet.getMaxRows() - 1), 1).setWrap(true);
    }
  });
}

function columnIndex_(headers, headerName) {
  var index = headers.indexOf(headerName);
  return index === -1 ? -1 : index + 1;
}

function findFirstValueRow_(sheet, column, value) {
  var lastRow = Math.max(1, sheet.getLastRow());
  var values = sheet.getRange(1, column, lastRow, 1).getValues();

  for (var i = 0; i < values.length; i += 1) {
    if (String(values[i][0]) === String(value)) {
      return i + 1;
    }
  }

  return -1;
}

function getNonEmptyColumnValues_(sheet, column, startRow) {
  var maxRows = sheet.getMaxRows();
  if (startRow > maxRows) {
    return [];
  }

  var values = sheet.getRange(startRow, column, maxRows - startRow + 1, 1).getValues();
  return values
    .map(function (row) {
      return String(row[0] || '').trim();
    })
    .filter(function (value) {
      return value !== '';
    });
}

function shouldHaveFilter_(sheetName) {
  return [
    SERVICEOPS.SHEETS.REQUESTS,
    SERVICEOPS.SHEETS.CLIENTS,
    SERVICEOPS.SHEETS.JOBS,
    SERVICEOPS.SHEETS.TECHNICIANS,
    SERVICEOPS.SHEETS.FOLLOW_UPS,
    SERVICEOPS.SHEETS.PAYMENTS,
    SERVICEOPS.SHEETS.LOGS,
    SERVICEOPS.SHEETS.FORM_RESPONSES
  ].indexOf(sheetName) !== -1;
}

function isRequiredSheetName_(sheetName) {
  return SERVICEOPS.SHEET_ORDER.indexOf(sheetName) !== -1;
}

function isSheetBlank_(sheet) {
  if (!sheet) {
    return true;
  }

  if (sheet.getLastRow() === 0 || sheet.getLastColumn() === 0) {
    return true;
  }

  if (sheet.getLastRow() === 1 && sheet.getLastColumn() === 1) {
    return String(sheet.getRange(1, 1).getDisplayValue() || '').trim() === '';
  }

  return false;
}

function toSingleCellRow_(value) {
  return [value];
}

function getActiveUserEmail_() {
  try {
    return Session.getActiveUser().getEmail() || '';
  } catch (error) {
    return '';
  }
}

function getProperties_() {
  try {
    return PropertiesService.getDocumentProperties() || PropertiesService.getScriptProperties();
  } catch (error) {
    return PropertiesService.getScriptProperties();
  }
}

function setProperty_(key, value) {
  try {
    getProperties_().setProperty(key, String(value || ''));
  } catch (error) {
    // Settings sheet remains the source of truth if PropertiesService is unavailable.
  }
}

function getProperty_(key) {
  try {
    return getProperties_().getProperty(key) || '';
  } catch (error) {
    return '';
  }
}

function showAlert_(title, message) {
  try {
    SpreadsheetApp.getUi().alert(title, message, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (error) {
    Logger.log(title + ': ' + message);
  }
}

function errorToMessage_(error) {
  if (!error) {
    return 'Unknown error.';
  }

  return error.stack || error.message || String(error);
}
