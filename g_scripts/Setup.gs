/**
 * Foundation setup for sheets, settings, formatting, validation, and Drive folders.
 */

function initialSetup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  try {
    createSheetsStructure_(ss);
    setupHeadersAndFormatting_(ss);
    setupSettings_(ss);
    setupEmailTemplates_(ss);
    setupDataValidation_(ss);
    setupConditionalFormatting_(ss);
    setupDriveFolders_(ss);
    setupDashboardSkeleton_(ss);
    setupReadMe_(ss);

    writeLog_(
      ss,
      'Initial Setup',
      'Workbook',
      ss.getId(),
      SERVICEOPS.LOG_STATUS.SUCCESS,
      'Foundation setup completed. SAFE_EMAIL_MODE is TRUE. Form intake, trigger setup, safe intake notifications, mock data, dashboard refresh, quote template creation, and quote PDF generation are available.'
    );
    showAlert_(
      'Initial Setup Complete',
      'ServiceOps Sheet CRM foundation is ready. SAFE_EMAIL_MODE is TRUE.'
    );
  } catch (error) {
    writeLog_(
      ss,
      'Initial Setup',
      'Workbook',
      ss ? ss.getId() : '',
      SERVICEOPS.LOG_STATUS.ERROR,
      errorToMessage_(error)
    );
    showAlert_('Initial Setup Failed', errorToMessage_(error));
    throw error;
  }
}

function createSheetsStructure() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  try {
    createSheetsStructure_(ss);
    setupHeadersAndFormatting_(ss);
    writeLog_(
      ss,
      'Create Sheets Structure',
      'Workbook',
      ss.getId(),
      SERVICEOPS.LOG_STATUS.SUCCESS,
      'Required sheets and headers are in place.'
    );
    showAlert_('Sheets Created', 'Required ServiceOps CRM sheets and headers are in place.');
  } catch (error) {
    writeLog_(
      ss,
      'Create Sheets Structure',
      'Workbook',
      ss ? ss.getId() : '',
      SERVICEOPS.LOG_STATUS.ERROR,
      errorToMessage_(error)
    );
    showAlert_('Create Sheets Failed', errorToMessage_(error));
    throw error;
  }
}

function setupDataValidation() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  try {
    setupSettings_(ss);
    setupDataValidation_(ss);
    writeLog_(
      ss,
      'Setup Data Validation',
      'Workbook',
      ss.getId(),
      SERVICEOPS.LOG_STATUS.SUCCESS,
      'Dropdown validation rules were applied.'
    );
    showAlert_('Data Validation Ready', 'Dropdown validation rules were applied.');
  } catch (error) {
    writeLog_(
      ss,
      'Setup Data Validation',
      'Workbook',
      ss ? ss.getId() : '',
      SERVICEOPS.LOG_STATUS.ERROR,
      errorToMessage_(error)
    );
    showAlert_('Data Validation Failed', errorToMessage_(error));
    throw error;
  }
}

function setupConditionalFormatting() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  try {
    setupConditionalFormatting_(ss);
    writeLog_(
      ss,
      'Setup Conditional Formatting',
      'Workbook',
      ss.getId(),
      SERVICEOPS.LOG_STATUS.SUCCESS,
      'Foundation conditional formatting rules were applied.'
    );
    showAlert_('Conditional Formatting Ready', 'Foundation conditional formatting rules were applied.');
  } catch (error) {
    writeLog_(
      ss,
      'Setup Conditional Formatting',
      'Workbook',
      ss ? ss.getId() : '',
      SERVICEOPS.LOG_STATUS.ERROR,
      errorToMessage_(error)
    );
    showAlert_('Conditional Formatting Failed', errorToMessage_(error));
    throw error;
  }
}

function setupDriveFolders() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  try {
    setupSettings_(ss);
    setupDriveFolders_(ss);
    writeLog_(
      ss,
      'Setup Drive Folders',
      'DriveFolder',
      getSetting_(ss, SERVICEOPS.SETTINGS_KEYS.PROJECT_FOLDER_ID),
      SERVICEOPS.LOG_STATUS.SUCCESS,
      'Drive folder structure is ready.'
    );
    showAlert_('Drive Folders Ready', 'Drive folder structure is ready and folder IDs are saved in Settings.');
  } catch (error) {
    writeLog_(
      ss,
      'Setup Drive Folders',
      'DriveFolder',
      '',
      SERVICEOPS.LOG_STATUS.ERROR,
      errorToMessage_(error)
    );
    showAlert_('Drive Folder Setup Failed', errorToMessage_(error));
    throw error;
  }
}

function createSheetsStructure_(ss) {
  SERVICEOPS.SHEET_ORDER.forEach(function (sheetName) {
    getOrCreateSheet_(ss, sheetName);
  });

  orderSheets_(ss);
}

function setupHeadersAndFormatting_(ss) {
  SERVICEOPS.SHEET_ORDER.forEach(function (sheetName) {
    var headers = SERVICEOPS.HEADERS[sheetName];
    var sheet = getOrCreateSheet_(ss, sheetName);

    if (!headers || headers.length === 0) {
      return;
    }

    applyHeader_(sheet, headers);
    applyBaseFormatting_(sheet, headers);
    applyNumberFormats_(sheetName, sheet, headers);
    applyColumnWidths_(sheetName, sheet, headers);
  });
}

function setupSettings_(ss) {
  var sheet = getOrCreateSheet_(ss, SERVICEOPS.SHEETS.SETTINGS);
  applyHeader_(sheet, SERVICEOPS.HEADERS.Settings);
  applyBaseFormatting_(sheet, SERVICEOPS.HEADERS.Settings);

  var defaults = [
    {
      key: SERVICEOPS.SETTINGS_KEYS.SAFE_EMAIL_MODE,
      value: 'TRUE',
      note: 'Mandatory safety flag. TRUE prevents accidental client emails.',
      force: true
    },
    {
      key: SERVICEOPS.SETTINGS_KEYS.DEMO_OWNER_EMAIL,
      value: SERVICEOPS.DEFAULT_OWNER_EMAIL,
      note: 'Recipient for safe-mode test notifications.'
    },
    {
      key: SERVICEOPS.SETTINGS_KEYS.QUOTE_FOLLOWUP_DAYS,
      value: '2',
      note: 'Default quote follow-up delay in days.'
    },
    {
      key: SERVICEOPS.SETTINGS_KEYS.PAYMENT_FOLLOWUP_DAYS,
      value: '3',
      note: 'Default payment reminder delay in days.'
    },
    {
      key: SERVICEOPS.SETTINGS_KEYS.TIMEZONE,
      value: SERVICEOPS.DEFAULT_TIMEZONE,
      note: 'Date and timestamp formatting timezone.'
    },
    {
      key: SERVICEOPS.SETTINGS_KEYS.SPREADSHEET_ID,
      value: ss.getId(),
      note: 'Active CRM spreadsheet ID.',
      force: true
    },
    {
      key: SERVICEOPS.SETTINGS_KEYS.PROJECT_FOLDER_ID,
      value: '',
      note: 'Auto-filled by setupDriveFolders.'
    },
    {
      key: SERVICEOPS.SETTINGS_KEYS.GENERATED_QUOTES_FOLDER_ID,
      value: '',
      note: 'Auto-filled by setupDriveFolders.'
    },
    {
      key: SERVICEOPS.SETTINGS_KEYS.GENERATED_SOURCE_DOCS_FOLDER_ID,
      value: '',
      note: 'Auto-filled by setupDriveFolders.'
    },
    {
      key: SERVICEOPS.SETTINGS_KEYS.PORTFOLIO_SCREENSHOTS_FOLDER_ID,
      value: '',
      note: 'Auto-filled by setupDriveFolders.'
    },
    {
      key: SERVICEOPS.SETTINGS_KEYS.DOCUMENTATION_FOLDER_ID,
      value: '',
      note: 'Auto-filled by setupDriveFolders.'
    },
    {
      key: SERVICEOPS.SETTINGS_KEYS.QUOTE_TEMPLATE_ID,
      value: '',
      note: 'Auto-filled by createQuoteTemplate.'
    },
    {
      key: SERVICEOPS.SETTINGS_KEYS.FORM_ID,
      value: '',
      note: 'Deferred. Form intake is not part of this foundation step.'
    }
  ];

  defaults.forEach(function (setting) {
    upsertSetting_(ss, setting.key, setting.value, setting.note, Boolean(setting.force));
  });

  writeSettingsLists_(sheet);
  sheet.setFrozenRows(1);
  sheet.setColumnWidth(1, 250);
  sheet.setColumnWidth(2, 320);
  sheet.setColumnWidth(3, 520);
}

function setupEmailTemplates_(ss) {
  var sheet = getOrCreateSheet_(ss, SERVICEOPS.SHEETS.EMAIL_TEMPLATES);
  applyHeader_(sheet, SERVICEOPS.HEADERS.EmailTemplates);
  applyBaseFormatting_(sheet, SERVICEOPS.HEADERS.EmailTemplates);

  var templates = [
    {
      key: 'CLIENT_CONFIRMATION',
      subject: 'Service request received: {{REQUEST_ID}}',
      body:
        'Hi {{CLIENT_NAME}},\n\n' +
        'Thanks for your service request for {{SERVICE_TYPE}}. We have logged it as {{REQUEST_ID}}.\n\n' +
        'A team member will review the request and follow up soon.\n\n' +
        '{{OWNER_NAME}}'
    },
    {
      key: 'OWNER_NEW_REQUEST',
      subject: 'New service request: {{REQUEST_ID}}',
      body:
        'A new request was received.\n\n' +
        'Request ID: {{REQUEST_ID}}\n' +
        'Client: {{CLIENT_NAME}}\n' +
        'Service: {{SERVICE_TYPE}}\n\n' +
        'Review it in the ServiceOps Sheet CRM workbook.'
    },
    {
      key: 'QUOTE_EMAIL',
      subject: 'Quote for {{SERVICE_TYPE}} - {{REQUEST_ID}}',
      body:
        'Hi {{CLIENT_NAME}},\n\n' +
        'Your quote for {{SERVICE_TYPE}} is ready.\n\n' +
        'Quote amount: {{QUOTE_AMOUNT}}\n' +
        'Quote PDF: {{QUOTE_PDF_URL}}\n\n' +
        'Please reply with any questions.\n\n' +
        '{{OWNER_NAME}}'
    },
    {
      key: 'FOLLOWUP_EMAIL',
      subject: 'Follow-up on {{REQUEST_ID}}',
      body:
        'Hi {{CLIENT_NAME}},\n\n' +
        'This is a quick follow-up on your {{SERVICE_TYPE}} request.\n\n' +
        'Follow-up date: {{FOLLOWUP_DATE}}\n\n' +
        '{{OWNER_NAME}}'
    },
    {
      key: 'PAYMENT_REMINDER',
      subject: 'Payment reminder for {{REQUEST_ID}}',
      body:
        'Hi {{CLIENT_NAME}},\n\n' +
        'This is a payment reminder for request {{REQUEST_ID}}.\n\n' +
        'Amount: {{QUOTE_AMOUNT}}\n\n' +
        '{{OWNER_NAME}}'
    },
    {
      key: 'DAILY_DIGEST',
      subject: 'ServiceOps daily digest',
      body:
        '{{DIGEST_BODY}}'
    }
  ];

  templates.forEach(function (template) {
    upsertEmailTemplate_(sheet, template.key, template.subject, template.body);
  });

  sheet.getRange(2, 3, Math.max(1, sheet.getMaxRows() - 1), 1).setWrap(true);
  sheet.setColumnWidth(1, 230);
  sheet.setColumnWidth(2, 360);
  sheet.setColumnWidth(3, 700);
}

function setupDataValidation_(ss) {
  var settings = getOrCreateSheet_(ss, SERVICEOPS.SHEETS.SETTINGS);

  applyValidationFromSettings_(
    ss,
    SERVICEOPS.SHEETS.REQUESTS,
    'Service Type',
    getSettingsListRange_(settings, 'SERVICE_TYPES')
  );
  applyValidationFromSettings_(
    ss,
    SERVICEOPS.SHEETS.REQUESTS,
    'Priority',
    getSettingsListRange_(settings, 'PRIORITIES')
  );
  applyValidationFromSettings_(
    ss,
    SERVICEOPS.SHEETS.REQUESTS,
    'Assigned Technician',
    getSettingsListRange_(settings, 'TECHNICIAN_NAMES')
  );
  applyValidationFromSettings_(
    ss,
    SERVICEOPS.SHEETS.REQUESTS,
    'Status',
    getSettingsListRange_(settings, 'REQUEST_STATUSES')
  );
  applyValidationFromSettings_(
    ss,
    SERVICEOPS.SHEETS.REQUESTS,
    'Payment Status',
    getSettingsListRange_(settings, 'REQUEST_PAYMENT_STATUSES')
  );
  applyValidationFromSettings_(
    ss,
    SERVICEOPS.SHEETS.CLIENTS,
    'Client Type',
    getSettingsListRange_(settings, 'CLIENT_TYPES')
  );
  applyValidationFromSettings_(
    ss,
    SERVICEOPS.SHEETS.JOBS,
    'Job Status',
    getSettingsListRange_(settings, 'JOB_STATUSES')
  );
  applyValidationFromSettings_(
    ss,
    SERVICEOPS.SHEETS.FOLLOW_UPS,
    'Follow-up Type',
    getSettingsListRange_(settings, 'FOLLOW_UP_TYPES')
  );
  applyValidationFromSettings_(
    ss,
    SERVICEOPS.SHEETS.FOLLOW_UPS,
    'Status',
    getSettingsListRange_(settings, 'FOLLOW_UP_STATUSES')
  );
  applyValidationFromSettings_(
    ss,
    SERVICEOPS.SHEETS.PAYMENTS,
    'Payment Status',
    getSettingsListRange_(settings, 'PAYMENT_STATUSES')
  );

  var technicians = ss.getSheetByName(SERVICEOPS.SHEETS.TECHNICIANS);
  if (technicians) {
    technicians.getRange(2, 6, Math.max(1, technicians.getMaxRows() - 1), 1).insertCheckboxes();
  }
}

function setupConditionalFormatting_(ss) {
  setupRequestConditionalFormatting_(ss);
  setupFollowUpConditionalFormatting_(ss);
  setupJobConditionalFormatting_(ss);
}

function setupDriveFolders_(ss) {
  var rootFolder = ensureFolderBySetting_(
    ss,
    null,
    SERVICEOPS.SETTINGS_KEYS.PROJECT_FOLDER_ID,
    SERVICEOPS.PROJECT_FOLDER_NAME
  );

  SERVICEOPS.DRIVE_FOLDERS.forEach(function (folderConfig) {
    ensureFolderBySetting_(ss, rootFolder, folderConfig.settingKey, folderConfig.name);
  });
}

function setupDashboardSkeleton_(ss) {
  var sheet = getOrCreateSheet_(ss, SERVICEOPS.SHEETS.DASHBOARD);

  if (!isSheetBlank_(sheet)) {
    return;
  }

  var rows = [
    ['ServiceOps Sheet CRM', 'Foundation setup complete'],
    ['Scope in this step', 'Sheets, headers, settings, email templates, logs, and Drive folders'],
    ['Safe email mode', 'TRUE'],
    ['Not implemented yet', 'Quote email sending, selected-row follow-up menu workflow, and payment workflow automation'],
    ['', ''],
    ['Future dashboard sections', 'Executive Summary'],
    ['', 'Request Pipeline'],
    ['', 'Follow-up Control'],
    ['', 'Revenue Overview'],
    ['', 'Technician Workload'],
    ['', 'Action Needed']
  ];

  sheet.getRange(1, 1, rows.length, 2).setValues(rows);
  sheet.getRange(1, 1, 1, 2).setFontWeight('bold').setFontSize(16).setBackground('#dfe7fd');
  sheet.getRange(2, 1, rows.length - 1, 1).setFontWeight('bold');
  sheet.setColumnWidth(1, 230);
  sheet.setColumnWidth(2, 620);
  sheet.setFrozenRows(1);
}

function setupRequestConditionalFormatting_(ss) {
  var sheet = ss.getSheetByName(SERVICEOPS.SHEETS.REQUESTS);
  if (!sheet) {
    return;
  }

  var range = sheet.getRange(2, 1, Math.max(1, sheet.getMaxRows() - 1), SERVICEOPS.HEADERS.Requests.length);
  var rules = [
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$I2="Urgent"')
      .setBackground('#fce8e6')
      .setFontColor('#a50e0e')
      .setRanges([range])
      .build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND($N2="Done",OR($S2="Unpaid",$S2="Not Invoiced"))')
      .setBackground('#fff4e5')
      .setFontColor('#8a4b00')
      .setRanges([range])
      .build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=OR($N2="Paid",$S2="Paid")')
      .setBackground('#e6f4ea')
      .setFontColor('#137333')
      .setRanges([range])
      .build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=OR($N2="Cancelled",$N2="Lost")')
      .setBackground('#f1f3f4')
      .setFontColor('#5f6368')
      .setRanges([range])
      .build()
  ];

  sheet.setConditionalFormatRules(rules);
}

function setupFollowUpConditionalFormatting_(ss) {
  var sheet = ss.getSheetByName(SERVICEOPS.SHEETS.FOLLOW_UPS);
  if (!sheet) {
    return;
  }

  var range = sheet.getRange(2, 1, Math.max(1, sheet.getMaxRows() - 1), SERVICEOPS.HEADERS.FollowUps.length);
  var rules = [
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND($F2<TODAY(),OR($G2="Open",$G2="Overdue"))')
      .setBackground('#fce8e6')
      .setFontColor('#a50e0e')
      .setRanges([range])
      .build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$G2="Completed"')
      .setBackground('#e6f4ea')
      .setFontColor('#137333')
      .setRanges([range])
      .build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$G2="Cancelled"')
      .setBackground('#f1f3f4')
      .setFontColor('#5f6368')
      .setRanges([range])
      .build()
  ];

  sheet.setConditionalFormatRules(rules);
}

function setupJobConditionalFormatting_(ss) {
  var sheet = ss.getSheetByName(SERVICEOPS.SHEETS.JOBS);
  if (!sheet) {
    return;
  }

  var range = sheet.getRange(2, 1, Math.max(1, sheet.getMaxRows() - 1), SERVICEOPS.HEADERS.Jobs.length);
  var rules = [
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$I2="Completed"')
      .setBackground('#e6f4ea')
      .setFontColor('#137333')
      .setRanges([range])
      .build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$I2="Cancelled"')
      .setBackground('#f1f3f4')
      .setFontColor('#5f6368')
      .setRanges([range])
      .build()
  ];

  sheet.setConditionalFormatRules(rules);
}

function ensureFolderBySetting_(ss, parentFolder, settingKey, folderName) {
  var savedId = getSetting_(ss, settingKey) || getProperty_(settingKey);
  var folder = savedId ? getFolderByIdIfAvailable_(savedId) : null;

  if (!folder && savedId) {
    writeLog_(
      ss,
      'Setup Drive Folders',
      'DriveFolder',
      savedId,
      SERVICEOPS.LOG_STATUS.WARNING,
      'Saved folder ID for ' + settingKey + ' was not accessible. A folder will be found by name or recreated.'
    );
  }

  if (!folder) {
    folder = findFolderByName_(parentFolder, folderName);
  }

  if (!folder) {
    folder = parentFolder ? parentFolder.createFolder(folderName) : DriveApp.createFolder(folderName);
  }

  setSetting_(ss, settingKey, folder.getId(), 'Auto-filled by setupDriveFolders.');
  setProperty_(settingKey, folder.getId());
  return folder;
}

function findFolderByName_(parentFolder, folderName) {
  var iterator = parentFolder ? parentFolder.getFoldersByName(folderName) : DriveApp.getFoldersByName(folderName);
  return iterator.hasNext() ? iterator.next() : null;
}

function getFolderByIdIfAvailable_(folderId) {
  try {
    var folder = DriveApp.getFolderById(folderId);
    folder.getName();
    return folder;
  } catch (error) {
    return null;
  }
}
