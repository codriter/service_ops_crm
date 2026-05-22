/**
 * ReadMe sheet helpers.
 */

function openReadMe() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  try {
    setupReadMe_(ss);
    var sheet = getOrCreateSheet_(ss, SERVICEOPS.SHEETS.README);
    ss.setActiveSheet(sheet);
    writeLog_(
      ss,
      'Open README',
      'Sheet',
      SERVICEOPS.SHEETS.README,
      SERVICEOPS.LOG_STATUS.SUCCESS,
      'ReadMe sheet opened.'
    );
  } catch (error) {
    writeLog_(
      ss,
      'Open README',
      'Sheet',
      SERVICEOPS.SHEETS.README,
      SERVICEOPS.LOG_STATUS.ERROR,
      errorToMessage_(error)
    );
    showAlert_('Open README Failed', errorToMessage_(error));
    throw error;
  }
}

function setupReadMe_(ss) {
  var sheet = getOrCreateSheet_(ss, SERVICEOPS.SHEETS.README);
  applyHeader_(sheet, SERVICEOPS.HEADERS.ReadMe);
  applyBaseFormatting_(sheet, SERVICEOPS.HEADERS.ReadMe);

  if (sheet.getLastRow() > 1) {
    return;
  }

  var rows = [
    [
      'What this demo does',
      'ServiceOps Sheet CRM is a Google Sheets based operational CRM for service requests, quotes, follow-ups, payments, and reporting.'
    ],
    [
      'Current implementation',
      'This implementation creates tabs, headers, settings, email template rows, logs, formatting, validation, Drive folders, mock data, dashboard refresh, Google Form intake, installable triggers, quote templates, generated source docs, generated quote PDFs, and quote follow-up rows.'
    ],
    [
      'Menu',
      'Use ServiceOps CRM > Initial Setup to rebuild the foundation safely. Use Create Demo Form and Install Triggers to enable intake automation.'
    ],
    [
      'Safe email mode',
      'SAFE_EMAIL_MODE is set to TRUE by default and is forced to TRUE by initial setup. Intake notifications and daily digest emails go to DEMO_OWNER_EMAIL or are written to Logs as previews when the owner email is not configured.'
    ],
    [
      'Portfolio screenshots',
      'Capture the workbook tabs, Settings, EmailTemplates, Logs, Drive folder structure, dashboard, Google Docs quote template, generated source doc, generated PDF, and quote workflow.'
    ],
    [
      'Implemented functions',
      'onOpen, initialSetup, createSheetsStructure, setupDataValidation, setupConditionalFormatting, setupDriveFolders, generateMockData, resetDemoData, refreshDashboard, createDemoForm, installTriggers, processFormSubmission, generateRequestId, findOrCreateClient, createQuoteTemplate, generateQuotePdfForSelectedRequest, sendDailyDigest, previewDailyDigest, writeLog, getSetting, setSetting, openReadMe.'
    ],
    [
      'Intentionally out of scope for this step',
      'Quote email sending, selected-row follow-up menu workflow, and payment workflow automation.'
    ]
  ];

  sheet.getRange(2, 1, rows.length, 2).setValues(rows);
  sheet.getRange(2, 1, rows.length, 1).setFontWeight('bold');
  sheet.getRange(2, 2, rows.length, 1).setWrap(true);
  sheet.setColumnWidth(1, 260);
  sheet.setColumnWidth(2, 760);
}
