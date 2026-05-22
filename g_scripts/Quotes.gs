/**
 * Quote template creation and selected-request PDF generation.
 */

var QUOTE_PLACEHOLDERS_ = [
  'REQUEST_ID',
  'CLIENT_NAME',
  'EMAIL',
  'PHONE',
  'ADDRESS',
  'SERVICE_TYPE',
  'DESCRIPTION',
  'QUOTE_AMOUNT',
  'PREFERRED_DATE',
  'CREATED_AT'
];

var QUOTE_DEMO_DISCLAIMER_ = 'This is a portfolio demo document generated from mock data. It is not a real commercial quote.';

function createQuoteTemplate() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  try {
    var doc = ensureQuoteTemplate_(ss, true);
    writeLog_(
      ss,
      'Create Quote Template',
      'Document',
      doc.getId(),
      SERVICEOPS.LOG_STATUS.SUCCESS,
      'Quote template is ready and saved in Settings.'
    );
    showAlert_('Quote Template Ready', 'Quote template is ready and saved in Settings.');
  } catch (error) {
    writeLog_(ss, 'Create Quote Template', 'Document', '', SERVICEOPS.LOG_STATUS.ERROR, errorToMessage_(error));
    showAlert_('Create Quote Template Failed', errorToMessage_(error));
    throw error;
  }
}

function generateQuotePdfForSelectedRequest() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sourceFile = null;
  var pdfFile = null;
  var generationCommitted = false;

  try {
    var selectedRequest = getSelectedRequest_();
    validateSelectedRequest_(selectedRequest);

    var templateDoc = ensureQuoteTemplate_(ss, false);
    validateQuoteTemplate_(templateDoc);

    var sourceFolder = getRequiredQuoteFolder_(
      ss,
      SERVICEOPS.SETTINGS_KEYS.GENERATED_SOURCE_DOCS_FOLDER_ID,
      'Generated Source Docs'
    );
    var pdfFolder = getRequiredQuoteFolder_(
      ss,
      SERVICEOPS.SETTINGS_KEYS.GENERATED_QUOTES_FOLDER_ID,
      'Generated Quotes'
    );

    var placeholders = buildQuotePlaceholders_(ss, selectedRequest);
    var safeClientName = sanitizeQuoteFileNamePart_(selectedRequest.values['Client Name']);
    var requestId = selectedRequest.values['Request ID'];
    var sourceName = 'Quote Source - ' + requestId + ' - ' + safeClientName;
    var pdfName = 'Quote - ' + requestId + ' - ' + safeClientName + '.pdf';

    sourceFile = DriveApp.getFileById(templateDoc.getId()).makeCopy(sourceName, sourceFolder);
    var sourceDoc = DocumentApp.openById(sourceFile.getId());
    replaceQuotePlaceholders_(sourceDoc, placeholders);
    assertNoQuotePlaceholdersRemain_(sourceDoc);
    sourceDoc.saveAndClose();

    var pdfBlob = sourceFile.getAs('application/pdf').setName(pdfName);
    pdfFile = pdfFolder.createFile(pdfBlob);

    var followUpDueDate = calculateQuoteFollowUpDueDate_(ss);
    updateRequestAfterQuote_(selectedRequest.sheet, selectedRequest.row, pdfFile.getUrl(), followUpDueDate);
    var followUpId = createQuoteFollowUp_(ss, selectedRequest.values, followUpDueDate);
    generationCommitted = true;

    writeLog_(
      ss,
      'Generate Quote PDF for Selected Request',
      'Request',
      requestId,
      SERVICEOPS.LOG_STATUS.SUCCESS,
      'Generated PDF: ' + pdfFile.getUrl() + '. Source doc: ' + sourceFile.getUrl() + '. Follow-up: ' + followUpId + '.'
    );

    refreshDashboardAfterQuote_(ss);
    showAlert_('Quote PDF Generated', 'Quote PDF was generated and linked to request ' + requestId + '.');
  } catch (error) {
    if (!generationCommitted) {
      trashGeneratedQuoteFile_(pdfFile);
      trashGeneratedQuoteFile_(sourceFile);
    }

    writeLog_(
      ss,
      'Generate Quote PDF for Selected Request',
      'Request',
      '',
      SERVICEOPS.LOG_STATUS.ERROR,
      errorToMessage_(error)
    );
    showAlert_('Generate Quote PDF Failed', errorToMessage_(error));
    throw error;
  }
}

function ensureQuoteTemplate_(ss, rebuildIfIncomplete) {
  setupQuoteTemplatePrerequisites_(ss);

  var templateId = getSetting_(ss, SERVICEOPS.SETTINGS_KEYS.QUOTE_TEMPLATE_ID) ||
    getProperty_(SERVICEOPS.SETTINGS_KEYS.QUOTE_TEMPLATE_ID);
  var doc = openQuoteTemplateIfAvailable_(templateId);

  if (!doc) {
    doc = DocumentApp.create('ServiceOps Demo Quote Template');
    moveQuoteTemplateToDocumentationFolder_(ss, doc.getId());
    writeCanonicalQuoteTemplate_(doc);
    doc = DocumentApp.openById(doc.getId());
    setQuoteTemplateId_(ss, doc.getId());
    return doc;
  }

  if (rebuildIfIncomplete && !quoteTemplateHasRequiredPlaceholders_(doc)) {
    writeCanonicalQuoteTemplate_(doc);
    doc = DocumentApp.openById(doc.getId());
  }

  setQuoteTemplateId_(ss, doc.getId());
  return doc;
}

function setupQuoteTemplatePrerequisites_(ss) {
  setupSettings_(ss);

  if (typeof setupDriveFolders_ === 'function') {
    setupDriveFolders_(ss);
  }
}

function openQuoteTemplateIfAvailable_(templateId) {
  if (!templateId) {
    return null;
  }

  try {
    var doc = DocumentApp.openById(templateId);
    doc.getName();
    return doc;
  } catch (error) {
    return null;
  }
}

function writeCanonicalQuoteTemplate_(doc) {
  var body = doc.getBody();
  body.clear();

  body.appendParagraph('ServiceOps Demo Business')
    .setHeading(DocumentApp.ParagraphHeading.HEADING1);
  body.appendParagraph('Quote {{REQUEST_ID}}')
    .setHeading(DocumentApp.ParagraphHeading.HEADING2);
  body.appendParagraph(QUOTE_DEMO_DISCLAIMER_).editAsText().setItalic(true);

  body.appendParagraph('Client details')
    .setHeading(DocumentApp.ParagraphHeading.HEADING3);
  body.appendParagraph('Client: {{CLIENT_NAME}}');
  body.appendParagraph('Email: {{EMAIL}}');
  body.appendParagraph('Phone: {{PHONE}}');
  body.appendParagraph('Address: {{ADDRESS}}');

  body.appendParagraph('Service details')
    .setHeading(DocumentApp.ParagraphHeading.HEADING3);
  body.appendParagraph('Service type: {{SERVICE_TYPE}}');
  body.appendParagraph('Preferred date: {{PREFERRED_DATE}}');
  body.appendParagraph('Created at: {{CREATED_AT}}');
  body.appendParagraph('Description:');
  body.appendParagraph('{{DESCRIPTION}}');

  body.appendParagraph('Quote amount')
    .setHeading(DocumentApp.ParagraphHeading.HEADING3);
  body.appendParagraph('{{QUOTE_AMOUNT}}')
    .editAsText()
    .setBold(true)
    .setFontSize(16);

  body.appendParagraph('Next steps')
    .setHeading(DocumentApp.ParagraphHeading.HEADING3);
  body.appendParagraph('Please review this demo quote and reply with any questions. A follow-up task will be created automatically in the CRM.');

  body.appendParagraph('Demo disclaimer')
    .setHeading(DocumentApp.ParagraphHeading.HEADING3);
  body.appendParagraph(QUOTE_DEMO_DISCLAIMER_);

  doc.saveAndClose();
}

function moveQuoteTemplateToDocumentationFolder_(ss, templateId) {
  var folderId = getSetting_(ss, SERVICEOPS.SETTINGS_KEYS.DOCUMENTATION_FOLDER_ID) ||
    getProperty_(SERVICEOPS.SETTINGS_KEYS.DOCUMENTATION_FOLDER_ID);

  if (!folderId) {
    return;
  }

  try {
    var folder = DriveApp.getFolderById(folderId);
    var file = DriveApp.getFileById(templateId);
    file.moveTo(folder);
  } catch (error) {
    writeLog_(
      ss,
      'Move Quote Template',
      'Document',
      templateId,
      SERVICEOPS.LOG_STATUS.WARNING,
      'Template was created but could not be moved to Documentation folder. ' + errorToMessage_(error)
    );
  }
}

function setQuoteTemplateId_(ss, templateId) {
  setSetting_(
    ss,
    SERVICEOPS.SETTINGS_KEYS.QUOTE_TEMPLATE_ID,
    templateId,
    'Google Docs template used for generated quote PDFs.'
  );
  setProperty_(SERVICEOPS.SETTINGS_KEYS.QUOTE_TEMPLATE_ID, templateId);
}

function quoteTemplateHasRequiredPlaceholders_(doc) {
  var text = doc.getBody().getText();
  return QUOTE_PLACEHOLDERS_.every(function (placeholder) {
    return text.indexOf('{{' + placeholder + '}}') !== -1;
  }) && text.indexOf(QUOTE_DEMO_DISCLAIMER_) !== -1;
}

function validateQuoteTemplate_(doc) {
  if (!quoteTemplateHasRequiredPlaceholders_(doc)) {
    throw new Error('Quote template is missing one or more required placeholders. Run "Create Quote Template" from the menu.');
  }
}

function getSelectedRequest_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getActiveSheet();

  if (!sheet || sheet.getName() !== SERVICEOPS.SHEETS.REQUESTS) {
    throw new Error('Select a data row on the Requests sheet before generating a quote PDF.');
  }

  var range = sheet.getActiveRange();
  if (!range) {
    throw new Error('Select a request row before generating a quote PDF.');
  }

  var row = range.getRow();
  if (row <= 1) {
    throw new Error('Select a request data row, not the header row.');
  }

  applyHeader_(sheet, SERVICEOPS.HEADERS.Requests);

  var values = sheet.getRange(row, 1, 1, SERVICEOPS.HEADERS.Requests.length).getValues()[0];
  var displayValues = sheet.getRange(row, 1, 1, SERVICEOPS.HEADERS.Requests.length).getDisplayValues()[0];

  return {
    sheet: sheet,
    row: row,
    values: rowToQuoteObject_(values),
    displayValues: rowToQuoteObject_(displayValues)
  };
}

function rowToQuoteObject_(row) {
  var object = {};
  SERVICEOPS.HEADERS.Requests.forEach(function (header, index) {
    object[header] = row[index];
  });
  return object;
}

function validateSelectedRequest_(selectedRequest) {
  var requiredHeaders = [
    'Request ID',
    'Client Name',
    'Email',
    'Service Type',
    'Description'
  ];
  var missing = [];

  requiredHeaders.forEach(function (header) {
    if (isBlankQuoteValue_(selectedRequest.values[header])) {
      missing.push(header);
    }
  });

  if (
    isBlankQuoteValue_(selectedRequest.values['Quote Amount']) ||
    parseQuoteAmountNumber_(selectedRequest.values['Quote Amount'], selectedRequest.displayValues['Quote Amount']) <= 0
  ) {
    missing.push('Quote Amount');
  }

  if (missing.length > 0) {
    throw new Error(
      'Cannot generate quote PDF for row ' + selectedRequest.row +
      '. Missing required request values: ' + missing.join(', ') +
      '. Fill Requests!' + columnLetter_(columnIndex_(SERVICEOPS.HEADERS.Requests, 'Quote Amount')) + selectedRequest.row +
      ' before generating the PDF.'
    );
  }
}

function columnLetter_(column) {
  var letter = '';
  var value = Number(column || 0);

  while (value > 0) {
    var remainder = (value - 1) % 26;
    letter = String.fromCharCode(65 + remainder) + letter;
    value = Math.floor((value - remainder) / 26);
  }

  return letter || '?';
}

function isBlankQuoteValue_(value) {
  return value === '' || value === null || value === undefined;
}

function getRequiredQuoteFolder_(ss, settingKey, label) {
  var folderId = getSetting_(ss, settingKey) || getProperty_(settingKey);
  if (!folderId) {
    throw new Error(label + ' folder ID is missing. Run "Initial Setup" or "Setup Drive Folders" first.');
  }

  try {
    var folder = DriveApp.getFolderById(folderId);
    folder.getName();
    return folder;
  } catch (error) {
    throw new Error(label + ' folder is not accessible. Saved ID: ' + folderId + '.');
  }
}

function buildQuotePlaceholders_(ss, selectedRequest) {
  return {
    REQUEST_ID: selectedRequest.displayValues['Request ID'],
    CLIENT_NAME: selectedRequest.displayValues['Client Name'],
    EMAIL: selectedRequest.displayValues.Email,
    PHONE: selectedRequest.displayValues.Phone,
    ADDRESS: selectedRequest.displayValues.Address,
    SERVICE_TYPE: selectedRequest.displayValues['Service Type'],
    DESCRIPTION: selectedRequest.displayValues.Description,
    QUOTE_AMOUNT: formatQuoteAmount_(selectedRequest.values['Quote Amount'], selectedRequest.displayValues['Quote Amount']),
    PREFERRED_DATE: formatQuoteDate_(ss, selectedRequest.values['Preferred Date'], selectedRequest.displayValues['Preferred Date']),
    CREATED_AT: formatQuoteDateTime_(ss, selectedRequest.values['Created At'], selectedRequest.displayValues['Created At'])
  };
}

function replaceQuotePlaceholders_(doc, placeholders) {
  var body = doc.getBody();
  Object.keys(placeholders).forEach(function (key) {
    body.replaceText(escapeQuoteRegex_('{{' + key + '}}'), String(placeholders[key] || ''));
  });
}

function assertNoQuotePlaceholdersRemain_(doc) {
  var remaining = doc.getBody().getText().match(/\{\{[A-Z0-9_]+\}\}/g);
  if (remaining && remaining.length > 0) {
    throw new Error('Unreplaced quote placeholders remain: ' + remaining.join(', ') + '.');
  }
}

function updateRequestAfterQuote_(sheet, row, pdfUrl, followUpDueDate) {
  setRequestCell_(sheet, row, 'Quote PDF URL', pdfUrl);
  setRequestCell_(sheet, row, 'Status', 'Quoted');
  setRequestCell_(sheet, row, 'Next Follow-up Date', followUpDueDate);
  setRequestCell_(sheet, row, 'Last Contacted At', new Date());
}

function setRequestCell_(sheet, row, headerName, value) {
  var column = columnIndex_(SERVICEOPS.HEADERS.Requests, headerName);
  if (column > 0) {
    sheet.getRange(row, column).setValue(value);
  }
}

function createQuoteFollowUp_(ss, request, dueDate) {
  var sheet = getOrCreateSheet_(ss, SERVICEOPS.SHEETS.FOLLOW_UPS);
  applyHeader_(sheet, SERVICEOPS.HEADERS.FollowUps);

  var followUpId = generateQuoteFollowUpId_(ss);
  sheet.appendRow([
    followUpId,
    request['Request ID'],
    request['Client ID'],
    request['Client Name'],
    'Quote Follow-up',
    dueDate,
    'Open',
    getQuoteWorkflowOwner_(ss),
    '',
    'Follow up on generated quote for ' + request['Service Type'] + '.'
  ]);

  var lastRow = sheet.getLastRow();
  sheet.getRange(lastRow, columnIndex_(SERVICEOPS.HEADERS.FollowUps, 'Due Date')).setNumberFormat('yyyy-mm-dd');

  return followUpId;
}

function generateQuoteFollowUpId_(ss) {
  if (typeof generateFollowUpId_ === 'function') {
    return generateFollowUpId_(ss);
  }

  return generateQuoteSequentialId_(
    ss,
    SERVICEOPS.SHEETS.FOLLOW_UPS,
    SERVICEOPS.HEADERS.FollowUps,
    'Follow-up ID',
    'FU-' + Utilities.formatDate(new Date(), getQuoteWorkflowTimezone_(ss), 'yyyy') + '-',
    4
  );
}

function generateQuoteSequentialId_(ss, sheetName, headers, headerName, prefix, size) {
  var sheet = getOrCreateSheet_(ss, sheetName);
  var column = columnIndex_(headers, headerName);
  var maxNumber = 0;

  if (sheet.getLastRow() >= 2 && column > 0) {
    var values = sheet.getRange(2, column, sheet.getLastRow() - 1, 1).getValues();
    values.forEach(function (row) {
      var value = String(row[0] || '');
      if (value.indexOf(prefix) === 0) {
        var number = Number(value.slice(prefix.length));
        if (!isNaN(number) && number > maxNumber) {
          maxNumber = number;
        }
      }
    });
  }

  return prefix + padQuoteSequentialNumber_(maxNumber + 1, size);
}

function calculateQuoteFollowUpDueDate_(ss) {
  var days = Number(getSetting_(ss, SERVICEOPS.SETTINGS_KEYS.QUOTE_FOLLOWUP_DAYS) || 2);
  if (isNaN(days) || days < 0) {
    days = 2;
  }

  if (typeof addDays_ === 'function') {
    return addDays_(new Date(), days);
  }

  var date = new Date();
  date.setDate(date.getDate() + days);
  date.setHours(0, 0, 0, 0);
  return date;
}

function refreshDashboardAfterQuote_(ss) {
  try {
    refreshDashboard_(ss, false);
  } catch (error) {
    writeLog_(
      ss,
      'Refresh Dashboard After Quote',
      'Dashboard',
      '',
      SERVICEOPS.LOG_STATUS.WARNING,
      'Quote was generated, but dashboard refresh failed. ' + errorToMessage_(error)
    );
  }
}

function trashGeneratedQuoteFile_(file) {
  if (!file) {
    return;
  }

  try {
    file.setTrashed(true);
  } catch (error) {
    // Best-effort cleanup only.
  }
}

function sanitizeQuoteFileNamePart_(value) {
  var sanitized = String(value || 'Client')
    .replace(/[\\/:*?"<>|#%{}~&]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();

  if (!sanitized) {
    sanitized = 'Client';
  }

  return sanitized.slice(0, 80);
}

function formatQuoteAmount_(rawValue, displayValue) {
  if (displayValue && String(displayValue).trim()) {
    return displayValue;
  }

  return '$' + parseQuoteAmountNumber_(rawValue, displayValue).toFixed(2);
}

function parseQuoteAmountNumber_(rawValue, displayValue) {
  var direct = Number(rawValue);
  if (!isNaN(direct)) {
    return direct;
  }

  var normalized = String(displayValue || rawValue || '').replace(/[^0-9.-]/g, '');
  var parsed = Number(normalized);
  return isNaN(parsed) ? 0 : parsed;
}

function formatQuoteDate_(ss, rawValue, displayValue) {
  if (rawValue instanceof Date && !isNaN(rawValue.getTime())) {
    return Utilities.formatDate(rawValue, getQuoteWorkflowTimezone_(ss), 'yyyy-MM-dd');
  }

  return String(displayValue || rawValue || '');
}

function formatQuoteDateTime_(ss, rawValue, displayValue) {
  if (rawValue instanceof Date && !isNaN(rawValue.getTime())) {
    return Utilities.formatDate(rawValue, getQuoteWorkflowTimezone_(ss), 'yyyy-MM-dd HH:mm');
  }

  return String(displayValue || rawValue || '');
}

function getQuoteWorkflowOwner_(ss) {
  if (typeof getWorkflowOwner_ === 'function') {
    return getWorkflowOwner_(ss);
  }

  return getSetting_(ss, SERVICEOPS.SETTINGS_KEYS.DEMO_OWNER_EMAIL) || SERVICEOPS.DEFAULT_OWNER_EMAIL;
}

function getQuoteWorkflowTimezone_(ss) {
  if (typeof getWorkflowTimezone_ === 'function') {
    return getWorkflowTimezone_(ss);
  }

  return getSetting_(ss, SERVICEOPS.SETTINGS_KEYS.TIMEZONE) || Session.getScriptTimeZone() || SERVICEOPS.DEFAULT_TIMEZONE;
}

function escapeQuoteRegex_(value) {
  return String(value).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function padQuoteSequentialNumber_(number, size) {
  var value = String(number);
  while (value.length < size) {
    value = '0' + value;
  }
  return value;
}
