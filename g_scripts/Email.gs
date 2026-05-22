/**
 * Safe email helpers and daily digest workflow.
 */

function sendQuoteEmailForSelectedRequest() {
  showNotImplemented_(
    'Send Quote Email for Selected Request',
    'Quote email workflow is deferred to a later workflow step.'
  );
}

function previewDailyDigest() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  try {
    sendDailyDigest_(ss, true);
    showAlert_('Daily Digest Preview Logged', 'A safe preview was written to Logs.');
  } catch (error) {
    writeLog_(ss, 'Preview Daily Digest', 'Email', '', SERVICEOPS.LOG_STATUS.ERROR, errorToMessage_(error));
    showAlert_('Preview Daily Digest Failed', errorToMessage_(error));
    throw error;
  }
}

function sendDailyDigest() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  try {
    sendDailyDigest_(ss, false);
  } catch (error) {
    writeLog_(ss, 'Send Daily Digest', 'Email', '', SERVICEOPS.LOG_STATUS.ERROR, errorToMessage_(error));
    throw error;
  }
}

function sendDailyDigest_(ss, previewOnly) {
  var digest = buildDailyDigest_(ss);
  var ownerEmail = getWorkflowOwner_(ss);
  var placeholders = {
    CLIENT_NAME: '',
    REQUEST_ID: '',
    SERVICE_TYPE: '',
    QUOTE_AMOUNT: '',
    QUOTE_PDF_URL: '',
    FOLLOWUP_DATE: '',
    OWNER_NAME: ownerEmail,
    DIGEST_BODY: digest
  };

  sendSafeEmail_(
    ss,
    'DAILY_DIGEST',
    ownerEmail,
    placeholders,
    previewOnly ? 'Preview Daily Digest' : 'Send Daily Digest',
    'Email',
    'DAILY_DIGEST',
    digest
  );
}

function sendSafeEmail_(ss, templateKey, requestedRecipient, placeholders, action, entityType, entityId, previewBodyOverride) {
  var template = getEmailTemplate_(ss, templateKey);
  var safeMode = String(getSetting_(ss, SERVICEOPS.SETTINGS_KEYS.SAFE_EMAIL_MODE) || 'TRUE').toUpperCase() !== 'FALSE';
  var demoOwnerEmail = getWorkflowOwner_(ss);
  var recipient = safeMode ? demoOwnerEmail : String(requestedRecipient || '').trim();
  var subject = renderTemplate_(template.subject, placeholders);
  var body = previewBodyOverride || renderTemplate_(template.body, placeholders);

  if (safeMode) {
    subject = '[DEMO SAFE MODE] ' + subject;
    body =
      'Safe email mode is enabled.\n' +
      'Intended recipient: ' + String(requestedRecipient || '') + '\n\n' +
      body;
  }

  if (!isValidEmail_(recipient) || recipient === SERVICEOPS.DEFAULT_OWNER_EMAIL) {
    writeLog_(
      ss,
      action,
      entityType,
      entityId,
      SERVICEOPS.LOG_STATUS.PREVIEW,
      'Email preview only. Recipient is not configured for sending. To: ' + recipient + '. Subject: ' + subject + '. Body: ' + body
    );
    return;
  }

  MailApp.sendEmail(recipient, subject, body);
  writeLog_(
    ss,
    action,
    entityType,
    entityId,
    SERVICEOPS.LOG_STATUS.SUCCESS,
    'Email sent to ' + recipient + (safeMode ? ' in safe mode.' : '.')
  );
}

function getEmailTemplate_(ss, templateKey) {
  var sheet = ss.getSheetByName(SERVICEOPS.SHEETS.EMAIL_TEMPLATES);
  if (!sheet || sheet.getLastRow() < 2) {
    throw new Error('EmailTemplates sheet is missing or empty.');
  }

  var values = sheet.getRange(2, 1, sheet.getLastRow() - 1, SERVICEOPS.HEADERS.EmailTemplates.length).getValues();
  for (var i = 0; i < values.length; i += 1) {
    if (String(values[i][0]) === templateKey) {
      return {
        subject: String(values[i][1] || ''),
        body: String(values[i][2] || '')
      };
    }
  }

  throw new Error('Missing email template: ' + templateKey + '.');
}

function renderTemplate_(template, placeholders) {
  var output = String(template || '');
  Object.keys(placeholders || {}).forEach(function (key) {
    output = output.replace(new RegExp('{{' + key + '}}', 'g'), String(placeholders[key] || ''));
  });
  return output;
}

function buildDailyDigest_(ss) {
  var requests = readObjectsForDigest_(ss, SERVICEOPS.SHEETS.REQUESTS, SERVICEOPS.HEADERS.Requests);
  var followUps = readObjectsForDigest_(ss, SERVICEOPS.SHEETS.FOLLOW_UPS, SERVICEOPS.HEADERS.FollowUps);
  var today = new Date();
  today.setHours(0, 0, 0, 0);

  var newRequests = countDigestRows_(requests, function (row) {
    return row.Status === 'New' || row.Status === 'Needs Review';
  });
  var openRequests = countDigestRows_(requests, function (row) {
    return ['New', 'Needs Review', 'Quoted', 'Scheduled', 'In Progress'].indexOf(row.Status) !== -1;
  });
  var unpaidCompleted = countDigestRows_(requests, function (row) {
    return row.Status === 'Done' && ['Not Invoiced', 'Unpaid', 'Overdue'].indexOf(row['Payment Status']) !== -1;
  });
  var overdueFollowUps = countDigestRows_(followUps, function (row) {
    return ['Open', 'Overdue'].indexOf(row.Status) !== -1 && row['Due Date'] instanceof Date && row['Due Date'].getTime() < today.getTime();
  });

  return [
    'ServiceOps daily digest',
    '',
    'Open requests: ' + openRequests,
    'New or needs review: ' + newRequests,
    'Overdue follow-ups: ' + overdueFollowUps,
    'Unpaid completed jobs: ' + unpaidCompleted,
    '',
    'Open the ServiceOps Sheet CRM dashboard for details.'
  ].join('\n');
}

function readObjectsForDigest_(ss, sheetName, headers) {
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() < 2) {
    return [];
  }

  return sheet.getRange(2, 1, sheet.getLastRow() - 1, headers.length).getValues().map(function (row) {
    var object = {};
    headers.forEach(function (header, index) {
      object[header] = row[index];
    });
    return object;
  });
}

function countDigestRows_(rows, predicate) {
  var count = 0;
  rows.forEach(function (row) {
    if (predicate(row)) {
      count += 1;
    }
  });
  return count;
}
