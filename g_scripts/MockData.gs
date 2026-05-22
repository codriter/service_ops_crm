/**
 * Deterministic portfolio-safe mock data generation.
 */

function generateMockData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  try {
    createSheetsStructure_(ss);
    setupHeadersAndFormatting_(ss);
    setupSettings_(ss);

    if (hasDemoOperationalData_(ss) && !confirmDemoReset_('Generate Mock Data')) {
      writeLog_(
        ss,
        'Generate Mock Data',
        'Workbook',
        ss.getId(),
        SERVICEOPS.LOG_STATUS.SKIPPED,
        'User cancelled mock data reset.'
      );
      return;
    }

    resetDemoData_(ss);

    var data = buildMockData_();
    updateTechnicianSettingsList_(ss, data.technicians);
    setupDataValidation_(ss);
    writeMockData_(ss, data);
    refreshClientAggregates_(ss);
    refreshTechnicianWorkload_(ss);
    setupDataValidation_(ss);
    setupConditionalFormatting_(ss);

    if (typeof refreshDashboard_ === 'function') {
      refreshDashboard_(ss, false);
    }

    writeLog_(
      ss,
      'Generate Mock Data',
      'Workbook',
      ss.getId(),
      SERVICEOPS.LOG_STATUS.SUCCESS,
      'Generated demo data: ' +
        data.requests.length +
        ' requests, ' +
        data.clients.length +
        ' clients, ' +
        data.technicians.length +
        ' technicians, ' +
        data.jobs.length +
        ' jobs, ' +
        data.followUps.length +
        ' follow-ups, and ' +
        data.payments.length +
        ' payments.'
    );
    showAlert_('Mock Data Generated', 'Demo data and dashboard are ready for portfolio review.');
  } catch (error) {
    writeLog_(
      ss,
      'Generate Mock Data',
      'Workbook',
      ss ? ss.getId() : '',
      SERVICEOPS.LOG_STATUS.ERROR,
      errorToMessage_(error)
    );
    showAlert_('Mock Data Failed', errorToMessage_(error));
    throw error;
  }
}

function resetDemoData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  try {
    if (!confirmDemoReset_('Reset Demo Data')) {
      writeLog_(
        ss,
        'Reset Demo Data',
        'Workbook',
        ss.getId(),
        SERVICEOPS.LOG_STATUS.SKIPPED,
        'User cancelled demo data reset.'
      );
      return;
    }

    resetDemoData_(ss);
    refreshDashboard_(ss, false);
    writeLog_(
      ss,
      'Reset Demo Data',
      'Workbook',
      ss.getId(),
      SERVICEOPS.LOG_STATUS.SUCCESS,
      'Operational demo rows were cleared. Headers, formatting, validation, settings, templates, and dashboard sheet were preserved.'
    );
    showAlert_('Demo Data Reset', 'Operational demo rows were cleared.');
  } catch (error) {
    writeLog_(
      ss,
      'Reset Demo Data',
      'Workbook',
      ss ? ss.getId() : '',
      SERVICEOPS.LOG_STATUS.ERROR,
      errorToMessage_(error)
    );
    showAlert_('Reset Failed', errorToMessage_(error));
    throw error;
  }
}

function resetDemoData_(ss) {
  [
    SERVICEOPS.SHEETS.REQUESTS,
    SERVICEOPS.SHEETS.CLIENTS,
    SERVICEOPS.SHEETS.JOBS,
    SERVICEOPS.SHEETS.TECHNICIANS,
    SERVICEOPS.SHEETS.FOLLOW_UPS,
    SERVICEOPS.SHEETS.PAYMENTS,
    SERVICEOPS.SHEETS.LOGS
  ].forEach(function (sheetName) {
    clearDataRows_(getOrCreateSheet_(ss, sheetName));
  });
}

function buildMockData_() {
  var clients = buildMockClients_();
  var technicians = buildMockTechnicians_();
  var requests = buildMockRequests_(clients, technicians);
  var jobs = buildMockJobs_(requests);
  var payments = buildMockPayments_(requests);
  var followUps = buildMockFollowUps_(requests, technicians);

  return {
    clients: clients,
    technicians: technicians,
    requests: requests,
    jobs: jobs,
    payments: payments,
    followUps: followUps
  };
}

function buildMockClients_() {
  var source = [
    ['CLI-001', 'Alex Morgan', 'alex.morgan@example.com', '555-0101', 'Demo North District, Unit A-01', 'Residential'],
    ['CLI-002', 'Jordan Lee', 'jordan.lee@example.com', '555-0102', 'Demo Riverside Complex, Lobby Desk', 'Property Manager'],
    ['CLI-003', 'Taylor Brooks', 'taylor.brooks@example.com', '555-0103', 'Demo Market Arcade, Shop 12', 'Small Business'],
    ['CLI-004', 'Casey Patel', 'casey.patel@example.com', '555-0104', 'Demo West Courtyard, Suite B', 'Residential'],
    ['CLI-005', 'Morgan Smith', 'morgan.smith@example.com', '555-0105', 'Demo Central Offices, Floor 3', 'Small Business'],
    ['CLI-006', 'Riley Chen', 'riley.chen@example.com', '555-0106', 'Demo Heights Building, Service Entrance', 'Property Manager'],
    ['CLI-007', 'Jamie Rivera', 'jamie.rivera@example.com', '555-0107', 'Demo Green Estate, Maintenance Room', 'Repeat Client'],
    ['CLI-008', 'Sam Wilson', 'sam.wilson@example.com', '555-0108', 'Demo East Terrace, Unit C-14', 'Residential'],
    ['CLI-009', 'Avery Johnson', 'avery.johnson@example.com', '555-0109', 'Demo Workshop Park, Bay 6', 'Small Business'],
    ['CLI-010', 'Quinn Davis', 'quinn.davis@example.com', '555-0110', 'Demo Lakeview Block, Reception', 'Property Manager'],
    ['CLI-011', 'Drew Martin', 'drew.martin@example.com', '555-0111', 'Demo South Mews, Unit D-02', 'Residential'],
    ['CLI-012', 'Robin Clark', 'robin.clark@example.com', '555-0112', 'Demo Innovation Yard, Studio 4', 'Repeat Client']
  ];

  return source.map(function (row) {
    return {
      id: row[0],
      name: row[1],
      email: row[2],
      phone: row[3],
      address: row[4],
      clientType: row[5],
      firstRequestDate: '',
      totalRequests: 0,
      totalRevenue: 0,
      lastContactedAt: '',
      notes: 'Portfolio demo client. Contact details are fictional.'
    };
  });
}

function buildMockTechnicians_() {
  return [
    ['TECH-001', 'Mia Stone', 'mia.stone@example.com', '555-0121', 'Plumbing repair, Bathroom repair, Boiler maintenance', true, 4],
    ['TECH-002', 'Noah Reed', 'noah.reed@example.com', '555-0122', 'Electrical inspection, Property inspection', true, 3],
    ['TECH-003', 'Lena Ortiz', 'lena.ortiz@example.com', '555-0123', 'Deep cleaning, Property inspection', true, 5],
    ['TECH-004', 'Owen Price', 'owen.price@example.com', '555-0124', 'Window installation, Furniture assembly', true, 4],
    ['TECH-005', 'Iris Kim', 'iris.kim@example.com', '555-0125', 'Boiler maintenance, Plumbing repair', true, 3]
  ].map(function (row) {
    return {
      id: row[0],
      name: row[1],
      email: row[2],
      phone: row[3],
      skills: row[4],
      active: row[5],
      maxJobsPerDay: row[6],
      currentOpenJobs: 0,
      notes: 'Demo technician for workload reporting.'
    };
  });
}

function buildMockRequests_(clients, technicians) {
  var specs = [
    [1, 0, 'Plumbing repair', 'Urgent', 'Kitchen sink leak is spreading under the cabinet and needs same-day triage.', 1, 0, 'New', 286.5, -1, '', 'Not Invoiced', 'Urgent intake awaiting review.'],
    [2, 1, 'Electrical inspection', 'High', 'Tenant reported flickering lights in two rooms after a recent appliance install.', 3, 1, 'Needs Review', 342.75, 1, '', 'Not Invoiced', 'Photos requested from property manager.'],
    [3, 2, 'Window installation', 'Normal', 'Replace a cracked office window panel and check frame alignment.', 5, 3, 'Quoted', 618.4, -3, -2, 'Unpaid', 'Quote sent; follow-up is overdue.'],
    [4, 3, 'Deep cleaning', 'Normal', 'Move-out clean for two-bedroom demo unit before listing photos.', 4, 2, 'Scheduled', 455.9, 2, -1, 'Not Invoiced', 'Morning slot preferred.'],
    [5, 4, 'Boiler maintenance', 'Urgent', 'Boiler pressure has dropped twice this week and heating is unreliable.', 2, 4, 'In Progress', 538.25, 0, -1, 'Not Invoiced', 'Technician has ordered a replacement valve.'],
    [6, 5, 'Furniture assembly', 'Low', 'Assemble desks and shelving for a small office refresh.', 7, 3, 'Scheduled', 397.6, 3, '', 'Not Invoiced', 'Can be handled during off-hours.'],
    [7, 6, 'Bathroom repair', 'High', 'Water stains near bath panel suggest a slow leak behind fixtures.', 2, 0, 'Done', 724.35, -4, -3, 'Unpaid', 'Completed job needs invoice follow-up.'],
    [8, 7, 'Property inspection', 'Normal', 'Quarterly inspection of common areas and maintenance checklist.', 6, 1, 'Paid', 512.8, '', -5, 'Paid', 'Paid after standard follow-up.'],
    [9, 8, 'Electrical inspection', 'Urgent', 'Breaker trips when workshop equipment starts; client requested priority visit.', 1, 1, 'Quoted', 463.15, -2, -1, 'Unpaid', 'Urgent quoted request awaiting client approval.'],
    [10, 9, 'Deep cleaning', 'Normal', 'Post-renovation cleaning for reception and two meeting rooms.', 8, 2, 'Done', 689.45, -5, -4, 'Unpaid', 'Completed and unpaid.'],
    [11, 10, 'Plumbing repair', 'High', 'Low water pressure reported across two fixtures in demo unit.', 4, 0, 'Paid', 331.2, '', -6, 'Paid', 'Small repair completed and paid.'],
    [12, 11, 'Window installation', 'Normal', 'Install safety restrictors on studio windows after inspection.', 9, 3, 'Cancelled', 274.9, '', '', 'Cancelled', 'Client paused project.'],
    [13, 0, 'Boiler maintenance', 'Normal', 'Annual boiler service for repeat residential client.', 10, 4, 'Paid', 448.7, '', -8, 'Paid', 'Repeat maintenance visit.'],
    [14, 1, 'Property inspection', 'High', 'Check common hallway lighting and service cupboard access after tenant complaint.', 2, 1, 'In Progress', 587.3, -1, -1, 'Not Invoiced', 'Technician visit active.'],
    [15, 2, 'Furniture assembly', 'Normal', 'Install wall-mounted storage and assemble waiting-area benches.', 6, 3, 'Done', 771.55, -6, -6, 'Unpaid', 'Completed and unpaid.'],
    [16, 3, 'Bathroom repair', 'Low', 'Replace worn silicone and inspect minor tile movement.', 11, 0, 'Lost', 219.8, '', '', 'Cancelled', 'Client chose another provider.'],
    [17, 4, 'Deep cleaning', 'High', 'Emergency refresh after water cleanup in an office kitchenette.', 1, 2, 'New', 365.25, 0, '', 'Not Invoiced', 'Needs admin confirmation.'],
    [18, 5, 'Electrical inspection', 'Normal', 'Routine safety inspection before a lease renewal.', 12, 1, 'Scheduled', 493.65, 4, -2, 'Not Invoiced', 'Scheduled with building manager.'],
    [19, 6, 'Plumbing repair', 'High', 'Replace noisy flush valve and inspect adjacent pipework.', 3, 4, 'Quoted', 306.4, -1, -2, 'Unpaid', 'Client considering quote.'],
    [20, 7, 'Boiler maintenance', 'Normal', 'Follow-up service after previous heating issue was resolved.', 5, 4, 'Needs Review', 429.95, 2, '', 'Not Invoiced', 'Review before assigning time slot.']
  ];

  return specs.map(function (spec) {
    var client = clients[spec[1]];
    var technician = technicians[spec[6]];
    var lastContactedAt = spec[10] === '' ? '' : dateDaysFromToday_(spec[10], 14, 30);

    return {
      id: requestId_(spec[0]),
      createdAt: dateDaysFromToday_(-1 * Math.max(0, 14 - spec[0]), 9 + (spec[0] % 7), spec[0] * 3),
      source: 'Mock',
      clientId: client.id,
      clientName: client.name,
      email: client.email,
      phone: client.phone,
      serviceType: spec[2],
      priority: spec[3],
      address: client.address,
      description: spec[4],
      preferredDate: dateDaysFromToday_(spec[5], 0, 0),
      assignedTechnician: technician.name,
      status: spec[7],
      quoteAmount: spec[8],
      quotePdfUrl: spec[7] === 'Quoted' || spec[7] === 'Paid' || spec[7] === 'Done' ? 'https://example.com/demo-quotes/' + requestId_(spec[0]) + '.pdf' : '',
      nextFollowUpDate: spec[9] === '' ? '' : dateDaysFromToday_(spec[9], 0, 0),
      lastContactedAt: lastContactedAt,
      paymentStatus: spec[11],
      notes: spec[12]
    };
  });
}

function buildMockJobs_(requests) {
  var jobRequestIndexes = [3, 4, 5, 6, 7, 8, 10, 13, 14, 15, 18, 19];
  var statuses = ['Scheduled', 'In Progress', 'Scheduled', 'Scheduled', 'Completed', 'Completed', 'Completed', 'Completed', 'In Progress', 'Completed', 'Scheduled', 'Scheduled'];
  var estimatedHours = [3, 4, 2.5, 3.5, 4.5, 2, 3, 2.5, 4, 5, 2, 3.5];

  return jobRequestIndexes.map(function (requestNumber, index) {
    var request = requests[requestNumber - 1];
    var completed = statuses[index] === 'Completed';

    return {
      id: jobId_(index + 1),
      requestId: request.id,
      clientId: request.clientId,
      serviceType: request.serviceType,
      assignedTechnician: request.assignedTechnician,
      scheduledDate: dateDaysFromToday_(index - 3, 0, 0),
      startTime: dateTimeForHour_(9 + (index % 4), index % 2 === 0 ? 0 : 30),
      endTime: dateTimeForHour_(11 + (index % 4), index % 2 === 0 ? 30 : 0),
      status: statuses[index],
      estimatedHours: estimatedHours[index],
      actualHours: completed ? estimatedHours[index] + (index % 2 === 0 ? 0.25 : -0.25) : '',
      notes: completed ? 'Demo job completed with notes ready for invoice review.' : 'Demo job scheduled for technician workload view.'
    };
  });
}

function buildMockPayments_(requests) {
  var paymentRequestNumbers = [3, 7, 8, 10, 11, 13, 15, 18, 19, 20];

  return paymentRequestNumbers.map(function (requestNumber, index) {
    var request = requests[requestNumber - 1];
    var paid = request.paymentStatus === 'Paid';
    var overdue = request.status === 'Done' && request.paymentStatus === 'Unpaid';

    return {
      id: paymentId_(index + 1),
      requestId: request.id,
      clientId: request.clientId,
      amount: request.quoteAmount,
      status: paid ? 'Paid' : overdue ? 'Overdue' : 'Unpaid',
      dueDate: dateDaysFromToday_(paid ? -8 + index : overdue ? -2 - index : 5 + index, 0, 0),
      paidDate: paid ? dateDaysFromToday_(-5 + index, 0, 0) : '',
      paymentLink: 'https://example.com/demo-payments/' + request.id,
      notes: paid ? 'Demo payment marked as paid.' : 'Demo payment pending for reporting.'
    };
  });
}

function buildMockFollowUps_(requests, technicians) {
  var specs = [
    [1, 3, 'Quote Follow-up', -4, 'Overdue', 1, '', 'Quote follow-up is overdue.'],
    [2, 7, 'Payment Reminder', -3, 'Overdue', 0, '', 'Payment reminder required for completed job.'],
    [3, 9, 'Quote Follow-up', -2, 'Overdue', 1, '', 'Urgent quoted request needs response.'],
    [4, 10, 'Payment Reminder', -5, 'Overdue', 2, '', 'Completed cleaning job is unpaid.'],
    [5, 15, 'Payment Reminder', -6, 'Overdue', 3, '', 'Furniture assembly invoice still unpaid.'],
    [6, 1, 'Scheduling Follow-up', 0, 'Open', 0, '', 'Confirm same-day urgent slot.'],
    [7, 5, 'General', 1, 'Open', 4, '', 'Check whether ordered part arrived.'],
    [8, 14, 'Scheduling Follow-up', -1, 'Open', 1, '', 'Open follow-up due yesterday.'],
    [9, 18, 'Scheduling Follow-up', 2, 'Open', 1, '', 'Confirm access instructions.'],
    [10, 19, 'Quote Follow-up', -1, 'Open', 4, '', 'Call client about quote decision.'],
    [11, 4, 'General', 3, 'Open', 2, '', 'Confirm parking instructions.'],
    [12, 20, 'General', 2, 'Open', 4, '', 'Review before scheduling.'],
    [13, 8, 'Post-Service Check', -7, 'Completed', 1, -6, 'Client confirmed work was satisfactory.'],
    [14, 11, 'Post-Service Check', -8, 'Completed', 0, -7, 'Paid repair closed out.'],
    [15, 13, 'Post-Service Check', -9, 'Completed', 4, -8, 'Annual maintenance follow-up complete.']
  ];

  return specs.map(function (spec) {
    var request = requests[spec[1] - 1];
    var owner = technicians[spec[5]].name;

    return {
      id: followUpId_(spec[0]),
      requestId: request.id,
      clientId: request.clientId,
      clientName: request.clientName,
      type: spec[2],
      dueDate: dateDaysFromToday_(spec[3], 0, 0),
      status: spec[4],
      owner: owner,
      completedAt: spec[6] === '' ? '' : dateDaysFromToday_(spec[6], 15, 0),
      notes: spec[7]
    };
  });
}

function writeMockData_(ss, data) {
  writeRows_(ss, SERVICEOPS.SHEETS.TECHNICIANS, SERVICEOPS.HEADERS.Technicians, data.technicians.map(function (technician) {
    return [
      technician.id,
      technician.name,
      technician.email,
      technician.phone,
      technician.skills,
      technician.active,
      technician.maxJobsPerDay,
      technician.currentOpenJobs,
      technician.notes
    ];
  }));

  writeRows_(ss, SERVICEOPS.SHEETS.CLIENTS, SERVICEOPS.HEADERS.Clients, data.clients.map(function (client) {
    return [
      client.id,
      client.name,
      client.email,
      client.phone,
      client.address,
      client.clientType,
      client.firstRequestDate,
      client.totalRequests,
      client.totalRevenue,
      client.lastContactedAt,
      client.notes
    ];
  }));

  writeRows_(ss, SERVICEOPS.SHEETS.REQUESTS, SERVICEOPS.HEADERS.Requests, data.requests.map(function (request) {
    return [
      request.id,
      request.createdAt,
      request.source,
      request.clientId,
      request.clientName,
      request.email,
      request.phone,
      request.serviceType,
      request.priority,
      request.address,
      request.description,
      request.preferredDate,
      request.assignedTechnician,
      request.status,
      request.quoteAmount,
      request.quotePdfUrl,
      request.nextFollowUpDate,
      request.lastContactedAt,
      request.paymentStatus,
      request.notes
    ];
  }));

  writeRows_(ss, SERVICEOPS.SHEETS.JOBS, SERVICEOPS.HEADERS.Jobs, data.jobs.map(function (job) {
    return [
      job.id,
      job.requestId,
      job.clientId,
      job.serviceType,
      job.assignedTechnician,
      job.scheduledDate,
      job.startTime,
      job.endTime,
      job.status,
      job.estimatedHours,
      job.actualHours,
      job.notes
    ];
  }));

  writeRows_(ss, SERVICEOPS.SHEETS.PAYMENTS, SERVICEOPS.HEADERS.Payments, data.payments.map(function (payment) {
    return [
      payment.id,
      payment.requestId,
      payment.clientId,
      payment.amount,
      payment.status,
      payment.dueDate,
      payment.paidDate,
      payment.paymentLink,
      payment.notes
    ];
  }));

  writeRows_(ss, SERVICEOPS.SHEETS.FOLLOW_UPS, SERVICEOPS.HEADERS.FollowUps, data.followUps.map(function (followUp) {
    return [
      followUp.id,
      followUp.requestId,
      followUp.clientId,
      followUp.clientName,
      followUp.type,
      followUp.dueDate,
      followUp.status,
      followUp.owner,
      followUp.completedAt,
      followUp.notes
    ];
  }));
}

function writeRows_(ss, sheetName, headers, rows) {
  var sheet = getOrCreateSheet_(ss, sheetName);
  applyHeader_(sheet, headers);

  if (rows.length === 0) {
    return;
  }

  sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
  applyBaseFormatting_(sheet, headers);
  applyNumberFormats_(sheetName, sheet, headers);
  applyColumnWidths_(sheetName, sheet, headers);
}

function refreshClientAggregates_(ss) {
  var requests = readMockObjects_(ss, SERVICEOPS.SHEETS.REQUESTS, SERVICEOPS.HEADERS.Requests);
  var payments = readMockObjects_(ss, SERVICEOPS.SHEETS.PAYMENTS, SERVICEOPS.HEADERS.Payments);
  var sheet = getOrCreateSheet_(ss, SERVICEOPS.SHEETS.CLIENTS);
  var clients = readMockObjects_(ss, SERVICEOPS.SHEETS.CLIENTS, SERVICEOPS.HEADERS.Clients);
  var paidRevenueByClient = {};

  payments.forEach(function (payment) {
    if (payment['Payment Status'] === 'Paid') {
      paidRevenueByClient[payment['Client ID']] = (paidRevenueByClient[payment['Client ID']] || 0) + Number(payment.Amount || 0);
    }
  });

  var rows = clients.map(function (client) {
    var clientRequests = requests.filter(function (request) {
      return request['Client ID'] === client['Client ID'];
    });
    var firstRequestDate = minDate_(clientRequests.map(function (request) {
      return request['Created At'];
    }));
    var lastContactedAt = maxDate_(clientRequests.map(function (request) {
      return request['Last Contacted At'];
    }));

    return [
      client['Client ID'],
      client['Client Name'],
      client.Email,
      client.Phone,
      client.Address,
      client['Client Type'],
      firstRequestDate || '',
      clientRequests.length,
      paidRevenueByClient[client['Client ID']] || 0,
      lastContactedAt || '',
      client.Notes
    ];
  });

  clearDataRows_(sheet);
  writeRows_(ss, SERVICEOPS.SHEETS.CLIENTS, SERVICEOPS.HEADERS.Clients, rows);
}

function refreshTechnicianWorkload_(ss) {
  var jobs = readMockObjects_(ss, SERVICEOPS.SHEETS.JOBS, SERVICEOPS.HEADERS.Jobs);
  var sheet = getOrCreateSheet_(ss, SERVICEOPS.SHEETS.TECHNICIANS);
  var technicians = readMockObjects_(ss, SERVICEOPS.SHEETS.TECHNICIANS, SERVICEOPS.HEADERS.Technicians);
  var openStatuses = ['Scheduled', 'In Progress'];
  var openJobsByTechnician = {};

  jobs.forEach(function (job) {
    if (openStatuses.indexOf(job['Job Status']) !== -1) {
      openJobsByTechnician[job['Assigned Technician']] = (openJobsByTechnician[job['Assigned Technician']] || 0) + 1;
    }
  });

  var rows = technicians.map(function (technician) {
    return [
      technician['Technician ID'],
      technician.Name,
      technician.Email,
      technician.Phone,
      technician.Skills,
      technician.Active,
      technician['Max Jobs Per Day'],
      openJobsByTechnician[technician.Name] || 0,
      technician.Notes
    ];
  });

  clearDataRows_(sheet);
  writeRows_(ss, SERVICEOPS.SHEETS.TECHNICIANS, SERVICEOPS.HEADERS.Technicians, rows);
}

function updateTechnicianSettingsList_(ss, technicians) {
  var settings = getOrCreateSheet_(ss, SERVICEOPS.SHEETS.SETTINGS);
  var config = SERVICEOPS.SETTINGS_LIST_COLUMNS.filter(function (item) {
    return item.key === 'TECHNICIAN_NAMES';
  })[0];

  if (!config) {
    return;
  }

  var values = ['Unassigned'].concat(technicians.map(function (technician) {
    return technician.name;
  }));

  settings.getRange(1, config.column).setValue(config.title);
  settings.getRange(2, config.column, Math.max(1, settings.getMaxRows() - 1), 1).clearContent();
  settings.getRange(2, config.column, values.length, 1).setValues(values.map(toSingleCellRow_));
  settings.getRange(1, config.column).setFontWeight('bold').setBackground('#f1f3f4');
  settings.setColumnWidth(config.column, 210);
}

function readMockObjects_(ss, sheetName, headers) {
  var sheet = getOrCreateSheet_(ss, sheetName);
  var lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    return [];
  }

  return sheet.getRange(2, 1, lastRow - 1, headers.length).getValues()
    .filter(function (row) {
      return row.some(function (value) {
        return value !== '' && value !== null;
      });
    })
    .map(function (row) {
      var item = {};
      headers.forEach(function (header, index) {
        item[header] = row[index];
      });
      return item;
    });
}

function clearDataRows_(sheet) {
  var lastRow = sheet.getLastRow();
  var lastColumn = Math.max(1, sheet.getLastColumn());

  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, lastColumn).clearContent();
  }
}

function hasDemoOperationalData_(ss) {
  return [
    SERVICEOPS.SHEETS.REQUESTS,
    SERVICEOPS.SHEETS.CLIENTS,
    SERVICEOPS.SHEETS.JOBS,
    SERVICEOPS.SHEETS.TECHNICIANS,
    SERVICEOPS.SHEETS.FOLLOW_UPS,
    SERVICEOPS.SHEETS.PAYMENTS
  ].some(function (sheetName) {
    var sheet = ss.getSheetByName(sheetName);
    return sheet && sheet.getLastRow() > 1;
  });
}

function confirmDemoReset_(title) {
  try {
    var ui = SpreadsheetApp.getUi();
    var response = ui.alert(
      title,
      'This will replace operational demo rows in Requests, Clients, Jobs, Technicians, FollowUps, Payments, and Logs. Headers, formatting, validation, Settings, EmailTemplates, Dashboard, and ReadMe will be preserved.',
      ui.ButtonSet.YES_NO
    );
    return response === ui.Button.YES;
  } catch (error) {
    return true;
  }
}

function requestId_(number) {
  return 'REQ-2026-' + padNumber_(number, 4);
}

function jobId_(number) {
  return 'JOB-2026-' + padNumber_(number, 4);
}

function paymentId_(number) {
  return 'PAY-2026-' + padNumber_(number, 4);
}

function followUpId_(number) {
  return 'FU-2026-' + padNumber_(number, 4);
}

function padNumber_(number, size) {
  var value = String(number);
  while (value.length < size) {
    value = '0' + value;
  }
  return value;
}

function dateDaysFromToday_(offsetDays, hour, minute) {
  var date = new Date();
  date.setHours(hour || 0, minute || 0, 0, 0);
  date.setDate(date.getDate() + offsetDays);
  return date;
}

function dateTimeForHour_(hour, minute) {
  var date = new Date();
  date.setHours(hour || 0, minute || 0, 0, 0);
  return date;
}

function minDate_(dates) {
  var clean = dates.filter(function (date) {
    return date instanceof Date && !isNaN(date.getTime());
  });

  if (clean.length === 0) {
    return '';
  }

  return clean.reduce(function (best, date) {
    return date.getTime() < best.getTime() ? date : best;
  }, clean[0]);
}

function maxDate_(dates) {
  var clean = dates.filter(function (date) {
    return date instanceof Date && !isNaN(date.getTime());
  });

  if (clean.length === 0) {
    return '';
  }

  return clean.reduce(function (best, date) {
    return date.getTime() > best.getTime() ? date : best;
  }, clean[0]);
}
