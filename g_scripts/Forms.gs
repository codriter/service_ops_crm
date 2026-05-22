/**
 * Google Form intake, request creation, and installable trigger setup.
 */

function createDemoForm() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  try {
    var form = getOrCreateDemoForm_(ss);
    configureDemoForm_(form, ss);
    form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
    setSetting_(ss, SERVICEOPS.SETTINGS_KEYS.FORM_ID, form.getId(), 'Google Form used for new service request intake.');
    setProperty_(SERVICEOPS.SETTINGS_KEYS.FORM_ID, form.getId());
    reconcileFormResponsesSheet_(ss);

    writeLog_(
      ss,
      'Create Demo Form',
      'Form',
      form.getId(),
      SERVICEOPS.LOG_STATUS.SUCCESS,
      'Demo form is configured and linked to this spreadsheet. Published URL: ' + form.getPublishedUrl()
    );
    showAlert_('Demo Form Ready', 'Form created or updated and linked to this spreadsheet.');
  } catch (error) {
    writeLog_(
      ss,
      'Create Demo Form',
      'Form',
      '',
      SERVICEOPS.LOG_STATUS.ERROR,
      errorToMessage_(error)
    );
    showAlert_('Create Demo Form Failed', errorToMessage_(error));
    throw error;
  }
}

function installTriggers() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  try {
    var created = [];
    var skipped = [];

    if (hasTrigger_('processFormSubmission', ScriptApp.EventType.ON_FORM_SUBMIT)) {
      skipped.push('processFormSubmission');
    } else {
      ScriptApp.newTrigger('processFormSubmission').forSpreadsheet(ss).onFormSubmit().create();
      created.push('processFormSubmission');
    }

    if (hasTrigger_('sendDailyDigest', ScriptApp.EventType.CLOCK)) {
      skipped.push('sendDailyDigest');
    } else {
      ScriptApp.newTrigger('sendDailyDigest').timeBased().everyDays(1).atHour(8).create();
      created.push('sendDailyDigest');
    }

    writeLog_(
      ss,
      'Install Triggers',
      'Trigger',
      '',
      SERVICEOPS.LOG_STATUS.SUCCESS,
      'Created: ' + (created.length ? created.join(', ') : 'none') + '. Existing: ' + (skipped.length ? skipped.join(', ') : 'none') + '.'
    );
    showAlert_('Triggers Installed', 'Created: ' + created.length + '. Already present: ' + skipped.length + '.');
  } catch (error) {
    writeLog_(
      ss,
      'Install Triggers',
      'Trigger',
      '',
      SERVICEOPS.LOG_STATUS.ERROR,
      errorToMessage_(error)
    );
    showAlert_('Install Triggers Failed', errorToMessage_(error));
    throw error;
  }
}

function processFormSubmission(event) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  try {
    var intake = readFormSubmission_(ss, event);
    validateFormIntake_(ss, intake);

    var now = new Date();
    var requestId = generateRequestId_(ss, now);
    var client = findOrCreateClient_(ss, intake, now);
    var followUpDueDate = addDays_(now, 1);

    reconcileFormResponsesSheet_(ss);
    appendRequest_(ss, requestId, client.id, intake, now, followUpDueDate);
    createInitialFollowUp_(ss, requestId, client.id, client.name, intake, followUpDueDate);
    refreshClientAggregatesForClient_(ss, client.id);

    sendOwnerNewRequestNotification_(ss, requestId, intake);
    sendClientConfirmation_(ss, requestId, intake);
    refreshDashboard_(ss, false);

    writeLog_(
      ss,
      'Process Form Submission',
      'Request',
      requestId,
      SERVICEOPS.LOG_STATUS.SUCCESS,
      'Form submission created request ' + requestId + ' for client ' + client.id + '.'
    );
  } catch (error) {
    writeLog_(
      ss,
      'Process Form Submission',
      'Request',
      '',
      SERVICEOPS.LOG_STATUS.ERROR,
      errorToMessage_(error)
    );
    throw error;
  }
}

function generateRequestId() {
  return generateRequestId_(SpreadsheetApp.getActiveSpreadsheet(), new Date());
}

function findOrCreateClient(email, clientName, phone, address) {
  var intake = {
    email: normalizeEmail_(email),
    clientName: String(clientName || '').trim(),
    phone: String(phone || '').trim(),
    address: String(address || '').trim()
  };
  return findOrCreateClient_(SpreadsheetApp.getActiveSpreadsheet(), intake, new Date()).id;
}

function getOrCreateDemoForm_(ss) {
  var formId = getSetting_(ss, SERVICEOPS.SETTINGS_KEYS.FORM_ID) || getProperty_(SERVICEOPS.SETTINGS_KEYS.FORM_ID);

  if (formId) {
    try {
      return FormApp.openById(formId);
    } catch (error) {
      writeLog_(
        ss,
        'Open Demo Form',
        'Form',
        formId,
        SERVICEOPS.LOG_STATUS.WARNING,
        'Stored FORM_ID could not be opened. A replacement form will be created. ' + errorToMessage_(error)
      );
    }
  }

  return FormApp.create('ServiceOps Demo — New Service Request');
}

function configureDemoForm_(form, ss) {
  form.setTitle('ServiceOps Demo — New Service Request');
  form.setDescription('Demo intake form for ServiceOps Sheet CRM service requests.');
  form.setCollectEmail(false);
  form.setAllowResponseEdits(false);

  form.getItems().forEach(function (item) {
    form.deleteItem(item);
  });

  form.addTextItem().setTitle('Client name').setRequired(true);
  form.addTextItem().setTitle('Email').setRequired(true);
  form.addTextItem().setTitle('Phone').setRequired(false);
  form.addListItem().setTitle('Service type').setChoiceValues(getSettingsListValues_(ss, 'SERVICE_TYPES', SERVICEOPS.LISTS.SERVICE_TYPES)).setRequired(true);
  form.addParagraphTextItem().setTitle('Address').setRequired(false);
  form.addParagraphTextItem().setTitle('Request description').setRequired(true);
  form.addDateItem().setTitle('Preferred service date').setRequired(false);
  form.addListItem().setTitle('Priority').setChoiceValues(getSettingsListValues_(ss, 'PRIORITIES', SERVICEOPS.LISTS.PRIORITIES)).setRequired(true);
}

function reconcileFormResponsesSheet_(ss) {
  var target = ss.getSheetByName(SERVICEOPS.SHEETS.FORM_RESPONSES);
  var responseSheet = findGeneratedFormResponsesSheet_(ss);

  if (responseSheet && responseSheet.getName() !== SERVICEOPS.SHEETS.FORM_RESPONSES) {
    if (!target) {
      responseSheet.setName(SERVICEOPS.SHEETS.FORM_RESPONSES);
      target = responseSheet;
    } else {
      var message = 'Google Forms created or may create a separate response tab named "' + responseSheet.getName() + '". Apps Script cannot choose an existing destination tab when linking a form, so FormResponses remains the normalized CRM tab.';
      writeLog_(ss, 'FormResponses Rename', 'Sheet', responseSheet.getName(), SERVICEOPS.LOG_STATUS.WARNING, message);
      upsertReadMeRow_(ss, 'FormResponses limitation', message);
    }
  }

  target = target || getOrCreateSheet_(ss, SERVICEOPS.SHEETS.FORM_RESPONSES);
  applyHeader_(target, SERVICEOPS.HEADERS.FormResponses);
  applyBaseFormatting_(target, SERVICEOPS.HEADERS.FormResponses);
  applyNumberFormats_(SERVICEOPS.SHEETS.FORM_RESPONSES, target, SERVICEOPS.HEADERS.FormResponses);
  applyColumnWidths_(SERVICEOPS.SHEETS.FORM_RESPONSES, target, SERVICEOPS.HEADERS.FormResponses);
}

function findGeneratedFormResponsesSheet_(ss) {
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i += 1) {
    var name = sheets[i].getName();
    if (/^Form Responses( \d+)?$/.test(name)) {
      return sheets[i];
    }
  }
  return null;
}

function hasTrigger_(handlerFunction, eventType) {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i += 1) {
    if (triggers[i].getHandlerFunction() === handlerFunction && triggers[i].getEventType() === eventType) {
      return true;
    }
  }
  return false;
}

function readFormSubmission_(ss, event) {
  if (!event || !event.namedValues) {
    throw new Error('processFormSubmission must be run by an installable form submit trigger.');
  }

  var namedValues = event.namedValues;
  return {
    clientName: getNamedFormValue_(namedValues, ['Client name', 'Client Name']),
    email: normalizeEmail_(getNamedFormValue_(namedValues, ['Email'])),
    phone: getNamedFormValue_(namedValues, ['Phone']),
    serviceType: getNamedFormValue_(namedValues, ['Service type', 'Service Type']),
    address: getNamedFormValue_(namedValues, ['Address']),
    description: getNamedFormValue_(namedValues, ['Request description', 'Request Description']),
    preferredDate: parseFormDate_(getNamedFormValue_(namedValues, ['Preferred service date', 'Preferred Service Date'])),
    priority: getNamedFormValue_(namedValues, ['Priority'])
  };
}

function validateFormIntake_(ss, intake) {
  var missing = [];
  if (!intake.clientName) missing.push('Client name');
  if (!intake.email) missing.push('Email');
  if (!intake.serviceType) missing.push('Service type');
  if (!intake.description) missing.push('Request description');
  if (!intake.priority) missing.push('Priority');

  if (missing.length > 0) {
    throw new Error('Missing required form fields: ' + missing.join(', ') + '.');
  }

  if (!isValidEmail_(intake.email)) {
    throw new Error('Invalid email address in form submission: ' + intake.email + '.');
  }

  assertListValue_(ss, 'SERVICE_TYPES', SERVICEOPS.LISTS.SERVICE_TYPES, intake.serviceType, 'Service type');
  assertListValue_(ss, 'PRIORITIES', SERVICEOPS.LISTS.PRIORITIES, intake.priority, 'Priority');
}

function appendRequest_(ss, requestId, clientId, intake, createdAt, followUpDueDate) {
  var sheet = getOrCreateSheet_(ss, SERVICEOPS.SHEETS.REQUESTS);
  applyHeader_(sheet, SERVICEOPS.HEADERS.Requests);

  sheet.appendRow([
    requestId,
    createdAt,
    'Form',
    clientId,
    intake.clientName,
    intake.email,
    intake.phone,
    intake.serviceType,
    intake.priority,
    intake.address,
    intake.description,
    intake.preferredDate || '',
    '',
    'New',
    '',
    '',
    followUpDueDate,
    '',
    'Not Invoiced',
    'Created from Google Form intake.'
  ]);
}

function findOrCreateClient_(ss, intake, now) {
  var sheet = getOrCreateSheet_(ss, SERVICEOPS.SHEETS.CLIENTS);
  applyHeader_(sheet, SERVICEOPS.HEADERS.Clients);

  var emailColumn = columnIndex_(SERVICEOPS.HEADERS.Clients, 'Email');
  var idColumn = columnIndex_(SERVICEOPS.HEADERS.Clients, 'Client ID');
  var nameColumn = columnIndex_(SERVICEOPS.HEADERS.Clients, 'Client Name');
  var lastRow = sheet.getLastRow();

  if (lastRow >= 2) {
    var values = sheet.getRange(2, 1, lastRow - 1, SERVICEOPS.HEADERS.Clients.length).getValues();
    for (var i = 0; i < values.length; i += 1) {
      if (normalizeEmail_(values[i][emailColumn - 1]) === intake.email) {
        updateEmptyClientFields_(sheet, i + 2, intake);
        return {
          id: String(values[i][idColumn - 1]),
          name: String(values[i][nameColumn - 1] || intake.clientName),
          existing: true
        };
      }
    }
  }

  var clientId = generateClientId_(ss);
  sheet.appendRow([
    clientId,
    intake.clientName,
    intake.email,
    intake.phone,
    intake.address,
    'Residential',
    now,
    0,
    0,
    '',
    'Created from Google Form intake.'
  ]);

  return {
    id: clientId,
    name: intake.clientName,
    existing: false
  };
}

function updateEmptyClientFields_(sheet, row, intake) {
  var updates = [
    ['Phone', intake.phone],
    ['Address', intake.address]
  ];

  updates.forEach(function (update) {
    var column = columnIndex_(SERVICEOPS.HEADERS.Clients, update[0]);
    if (column > 0 && update[1] && !sheet.getRange(row, column).getValue()) {
      sheet.getRange(row, column).setValue(update[1]);
    }
  });
}

function createInitialFollowUp_(ss, requestId, clientId, clientName, intake, dueDate) {
  var sheet = getOrCreateSheet_(ss, SERVICEOPS.SHEETS.FOLLOW_UPS);
  applyHeader_(sheet, SERVICEOPS.HEADERS.FollowUps);

  var followUpId = generateFollowUpId_(ss);
  sheet.appendRow([
    followUpId,
    requestId,
    clientId,
    clientName,
    'General',
    dueDate,
    'Open',
    getWorkflowOwner_(ss),
    '',
    'Review new form request for ' + intake.serviceType + ' and confirm next action.'
  ]);

  return followUpId;
}

function refreshClientAggregatesForClient_(ss, clientId) {
  var clientSheet = ss.getSheetByName(SERVICEOPS.SHEETS.CLIENTS);
  var requestSheet = ss.getSheetByName(SERVICEOPS.SHEETS.REQUESTS);
  if (!clientSheet || !requestSheet) {
    return;
  }

  var clientRow = findFirstValueRow_(clientSheet, columnIndex_(SERVICEOPS.HEADERS.Clients, 'Client ID'), clientId);
  if (clientRow === -1 || requestSheet.getLastRow() < 2) {
    return;
  }

  var requests = requestSheet.getRange(2, 1, requestSheet.getLastRow() - 1, SERVICEOPS.HEADERS.Requests.length).getValues();
  var clientIdIndex = columnIndex_(SERVICEOPS.HEADERS.Requests, 'Client ID') - 1;
  var createdAtIndex = columnIndex_(SERVICEOPS.HEADERS.Requests, 'Created At') - 1;
  var lastContactedIndex = columnIndex_(SERVICEOPS.HEADERS.Requests, 'Last Contacted At') - 1;
  var quoteAmountIndex = columnIndex_(SERVICEOPS.HEADERS.Requests, 'Quote Amount') - 1;
  var paymentStatusIndex = columnIndex_(SERVICEOPS.HEADERS.Requests, 'Payment Status') - 1;
  var count = 0;
  var firstRequestDate = null;
  var lastContactedAt = null;
  var totalRevenue = 0;

  requests.forEach(function (row) {
    if (String(row[clientIdIndex]) !== String(clientId)) {
      return;
    }

    count += 1;
    if (row[createdAtIndex] instanceof Date && (!firstRequestDate || row[createdAtIndex].getTime() < firstRequestDate.getTime())) {
      firstRequestDate = row[createdAtIndex];
    }
    if (row[lastContactedIndex] instanceof Date && (!lastContactedAt || row[lastContactedIndex].getTime() > lastContactedAt.getTime())) {
      lastContactedAt = row[lastContactedIndex];
    }
    if (row[paymentStatusIndex] === 'Paid') {
      totalRevenue += Number(row[quoteAmountIndex] || 0);
    }
  });

  setClientValue_(clientSheet, clientRow, 'First Request Date', firstRequestDate || '');
  setClientValue_(clientSheet, clientRow, 'Total Requests', count);
  setClientValue_(clientSheet, clientRow, 'Total Revenue', totalRevenue);
  setClientValue_(clientSheet, clientRow, 'Last Contacted At', lastContactedAt || '');
}

function sendOwnerNewRequestNotification_(ss, requestId, intake) {
  sendSafeEmail_(
    ss,
    'OWNER_NEW_REQUEST',
    getWorkflowOwner_(ss),
    buildIntakePlaceholders_(ss, requestId, intake),
    'Owner New Request Notification',
    'Request',
    requestId
  );
}

function sendClientConfirmation_(ss, requestId, intake) {
  sendSafeEmail_(
    ss,
    'CLIENT_CONFIRMATION',
    intake.email,
    buildIntakePlaceholders_(ss, requestId, intake),
    'Client Confirmation',
    'Request',
    requestId
  );
}

function buildIntakePlaceholders_(ss, requestId, intake) {
  return {
    CLIENT_NAME: intake.clientName,
    REQUEST_ID: requestId,
    SERVICE_TYPE: intake.serviceType,
    QUOTE_AMOUNT: '',
    QUOTE_PDF_URL: '',
    FOLLOWUP_DATE: '',
    OWNER_NAME: getWorkflowOwner_(ss)
  };
}

function generateRequestId_(ss, date) {
  return generateSequentialId_(ss, SERVICEOPS.SHEETS.REQUESTS, SERVICEOPS.HEADERS.Requests, 'Request ID', 'REQ-' + Utilities.formatDate(date || new Date(), getWorkflowTimezone_(ss), 'yyyy') + '-', 4);
}

function generateClientId_(ss) {
  return generateSequentialId_(ss, SERVICEOPS.SHEETS.CLIENTS, SERVICEOPS.HEADERS.Clients, 'Client ID', 'CLI-', 4);
}

function generateFollowUpId_(ss) {
  return generateSequentialId_(ss, SERVICEOPS.SHEETS.FOLLOW_UPS, SERVICEOPS.HEADERS.FollowUps, 'Follow-up ID', 'FU-' + Utilities.formatDate(new Date(), getWorkflowTimezone_(ss), 'yyyy') + '-', 4);
}

function generateSequentialId_(ss, sheetName, headers, headerName, prefix, size) {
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

  return prefix + padSequentialNumber_(maxNumber + 1, size);
}

function getNamedFormValue_(namedValues, names) {
  var normalizedMap = {};
  Object.keys(namedValues).forEach(function (key) {
    normalizedMap[normalizeFormKey_(key)] = namedValues[key];
  });

  for (var i = 0; i < names.length; i += 1) {
    var value = normalizedMap[normalizeFormKey_(names[i])];
    if (value !== undefined) {
      return Array.isArray(value) ? String(value[0] || '').trim() : String(value || '').trim();
    }
  }

  return '';
}

function normalizeFormKey_(key) {
  return String(key || '').toLowerCase().replace(/[^a-z0-9]/g, '');
}

function normalizeEmail_(email) {
  return String(email || '').trim().toLowerCase();
}

function isValidEmail_(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(email || ''));
}

function parseFormDate_(value) {
  if (!value) {
    return '';
  }
  if (value instanceof Date) {
    return value;
  }

  var parsed = new Date(value);
  return isNaN(parsed.getTime()) ? '' : parsed;
}

function assertListValue_(ss, listKey, fallbackValues, value, label) {
  var allowed = getSettingsListValues_(ss, listKey, fallbackValues);
  if (allowed.indexOf(value) === -1) {
    throw new Error(label + ' must be one of: ' + allowed.join(', ') + '. Received: ' + value + '.');
  }
}

function getSettingsListValues_(ss, listKey, fallbackValues) {
  var settingsSheet = ss.getSheetByName(SERVICEOPS.SHEETS.SETTINGS);
  var listConfig = SERVICEOPS.SETTINGS_LIST_COLUMNS.filter(function (item) {
    return item.key === listKey;
  })[0];

  if (!settingsSheet || !listConfig) {
    return fallbackValues.slice();
  }

  var values = getNonEmptyColumnValues_(settingsSheet, listConfig.column, 2);
  return values.length > 0 ? values : fallbackValues.slice();
}

function getWorkflowOwner_(ss) {
  return getSetting_(ss, SERVICEOPS.SETTINGS_KEYS.DEMO_OWNER_EMAIL) || SERVICEOPS.DEFAULT_OWNER_EMAIL;
}

function getWorkflowTimezone_(ss) {
  return getSetting_(ss, SERVICEOPS.SETTINGS_KEYS.TIMEZONE) || SERVICEOPS.DEFAULT_TIMEZONE;
}

function addDays_(date, days) {
  var copy = new Date(date.getTime());
  copy.setDate(copy.getDate() + days);
  copy.setHours(0, 0, 0, 0);
  return copy;
}

function setClientValue_(sheet, row, headerName, value) {
  var column = columnIndex_(SERVICEOPS.HEADERS.Clients, headerName);
  if (column > 0) {
    sheet.getRange(row, column).setValue(value);
  }
}

function upsertReadMeRow_(ss, section, details) {
  var sheet = getOrCreateSheet_(ss, SERVICEOPS.SHEETS.README);
  applyHeader_(sheet, SERVICEOPS.HEADERS.ReadMe);
  var row = findFirstValueRow_(sheet, 1, section);

  if (row === -1) {
    sheet.appendRow([section, details]);
  } else {
    sheet.getRange(row, 2).setValue(details);
  }
}

function padSequentialNumber_(number, size) {
  var value = String(number);
  while (value.length < size) {
    value = '0' + value;
  }
  return value;
}
