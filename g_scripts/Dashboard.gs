/**
 * Screenshot-ready dashboard rendering from operational sheets.
 */

function refreshDashboard() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  try {
    refreshDashboard_(ss, true);
  } catch (error) {
    writeLog_(
      ss,
      'Refresh Dashboard',
      'Dashboard',
      '',
      SERVICEOPS.LOG_STATUS.ERROR,
      errorToMessage_(error)
    );
    showAlert_('Dashboard Refresh Failed', errorToMessage_(error));
    throw error;
  }
}

function refreshDashboard_(ss, showCompletion) {
  var model = buildDashboardModel_(ss);
  renderDashboard_(ss, model);

  writeLog_(
    ss,
    'Refresh Dashboard',
    'Dashboard',
    '',
    SERVICEOPS.LOG_STATUS.SUCCESS,
    'Dashboard refreshed with current KPI cards, action items, and summary tables.'
  );

  if (showCompletion) {
    showAlert_('Dashboard Refreshed', 'Dashboard values and summary tables are up to date.');
  }
}

function buildDashboardModel_(ss) {
  var requests = readDashboardObjects_(ss, SERVICEOPS.SHEETS.REQUESTS, SERVICEOPS.HEADERS.Requests);
  var followUps = readDashboardObjects_(ss, SERVICEOPS.SHEETS.FOLLOW_UPS, SERVICEOPS.HEADERS.FollowUps);
  var payments = readDashboardObjects_(ss, SERVICEOPS.SHEETS.PAYMENTS, SERVICEOPS.HEADERS.Payments);
  var technicians = readDashboardObjects_(ss, SERVICEOPS.SHEETS.TECHNICIANS, SERVICEOPS.HEADERS.Technicians);
  var today = startOfDay_(new Date());
  var weekStart = startOfWeek_(today);
  var openStatuses = ['New', 'Needs Review', 'Quoted', 'Scheduled', 'In Progress'];
  var closedStatuses = ['Cancelled', 'Lost'];
  var paidRequestCount = countWhere_(requests, function (request) {
    return request['Payment Status'] === 'Paid' || request.Status === 'Paid';
  });
  var quotedEligibleCount = countWhere_(requests, function (request) {
    return Number(request['Quote Amount'] || 0) > 0 && closedStatuses.indexOf(request.Status) === -1;
  });

  var overdueFollowUps = followUps.filter(function (followUp) {
    return isOpenFollowUp_(followUp) && isBeforeToday_(followUp['Due Date'], today);
  });
  var unpaidCompleted = requests.filter(function (request) {
    return request.Status === 'Done' && ['Unpaid', 'Not Invoiced', 'Overdue'].indexOf(request['Payment Status']) !== -1;
  });

  return {
    generatedAt: new Date(),
    kpis: [
      ['Total Requests', requests.length, '0'],
      ['Open Requests', countWhere_(requests, function (request) {
        return openStatuses.indexOf(request.Status) !== -1;
      }), '0'],
      ['New Requests This Week', countWhere_(requests, function (request) {
        return request['Created At'] instanceof Date && request['Created At'].getTime() >= weekStart.getTime();
      }), '0'],
      ['Overdue Follow-ups', overdueFollowUps.length, '0'],
      ['Unpaid Completed Jobs', unpaidCompleted.length, '0'],
      ['Estimated Revenue', sumWhere_(requests, function (request) {
        return closedStatuses.indexOf(request.Status) === -1;
      }, 'Quote Amount'), '$#,##0.00'],
      ['Paid Revenue', sumWhere_(payments, function (payment) {
        return payment['Payment Status'] === 'Paid';
      }, 'Amount'), '$#,##0.00'],
      ['Quote Conversion Rate', quotedEligibleCount === 0 ? 0 : paidRequestCount / quotedEligibleCount, '0.0%']
    ],
    actionItems: buildActionItems_(requests, followUps, today),
    pipeline: buildPipelineSummary_(requests),
    followUpControl: buildFollowUpSummary_(followUps, today),
    revenueByService: buildRevenueByService_(requests, payments),
    technicianWorkload: buildTechnicianSummary_(technicians),
    weeklyRequests: buildWeeklyRequests_(requests, today)
  };
}

function renderDashboard_(ss, model) {
  var sheet = getOrCreateSheet_(ss, SERVICEOPS.SHEETS.DASHBOARD);

  removeDashboardCharts_(sheet);
  sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns()).breakApart();
  sheet.clear();
  sheet.setHiddenGridlines(true);
  sheet.setFrozenRows(2);

  sheet.getRange('A1:J1').merge();
  sheet.getRange('A1')
    .setValue('ServiceOps Sheet CRM Dashboard')
    .setFontSize(20)
    .setFontWeight('bold')
    .setFontColor('#ffffff')
    .setBackground('#174ea6')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(1, 42);

  sheet.getRange('A2:J2').merge();
  sheet.getRange('A2')
    .setValue('Portfolio demo data. Last refreshed: ' + Utilities.formatDate(model.generatedAt, getDashboardTimezone_(ss), 'yyyy-MM-dd HH:mm'))
    .setFontColor('#5f6368')
    .setBackground('#e8f0fe');

  renderKpiCards_(sheet, model.kpis);
  renderSection_(sheet, 9, 1, 'Action Needed', ['Type', 'ID', 'Client', 'Status / Due', 'Reason'], model.actionItems, [160, 150, 190, 150, 360]);
  renderSection_(sheet, 9, 7, 'Request Pipeline', ['Status', 'Requests', 'Estimated Revenue'], model.pipeline, [150, 110, 160]);
  renderSection_(sheet, 25, 1, 'Technician Workload', ['Technician', 'Open Jobs', 'Max / Day', 'Utilization', 'Status'], model.technicianWorkload, [190, 110, 110, 110, 180]);
  renderSection_(sheet, 25, 7, 'Revenue by Service Type', ['Service Type', 'Estimated Revenue', 'Paid Revenue'], model.revenueByService, [210, 150, 140]);
  renderSection_(sheet, 42, 1, 'Follow-up Control', ['Status', 'Count', 'Overdue Included'], model.followUpControl, [150, 110, 150]);
  renderSection_(sheet, 42, 7, 'Weekly New Requests', ['Week Starting', 'Requests'], model.weeklyRequests, [150, 110]);

  formatDashboardNumbers_(sheet);
  addDashboardCharts_(sheet, model);
  sheet.autoResizeRows(1, 55);
}

function renderKpiCards_(sheet, kpis) {
  var positions = [
    [4, 1],
    [4, 3],
    [4, 5],
    [4, 7],
    [6, 1],
    [6, 3],
    [6, 5],
    [6, 7]
  ];

  kpis.forEach(function (kpi, index) {
    var row = positions[index][0];
    var column = positions[index][1];
    var range = sheet.getRange(row, column, 2, 2);

    range.setBackground('#ffffff').setBorder(true, true, true, true, true, true, '#dfe1e5', SpreadsheetApp.BorderStyle.SOLID);
    sheet.getRange(row, column, 1, 2).merge();
    sheet.getRange(row + 1, column, 1, 2).merge();
    sheet.getRange(row, column).setValue(kpi[0]).setFontColor('#5f6368').setFontWeight('bold');
    sheet.getRange(row + 1, column).setValue(kpi[1]).setFontSize(18).setFontWeight('bold').setNumberFormat(kpi[2]);
  });

  for (var columnIndex = 1; columnIndex <= 8; columnIndex += 1) {
    sheet.setColumnWidth(columnIndex, columnIndex % 2 === 0 ? 115 : 150);
  }
}

function renderSection_(sheet, startRow, startColumn, title, headers, rows, widths) {
  var titleRange = sheet.getRange(startRow, startColumn, 1, headers.length);
  titleRange.merge();
  titleRange
    .setValue(title)
    .setFontWeight('bold')
    .setFontColor('#ffffff')
    .setBackground('#3c4043')
    .setVerticalAlignment('middle');

  var headerRange = sheet.getRange(startRow + 1, startColumn, 1, headers.length);
  headerRange
    .setValues([headers])
    .setFontWeight('bold')
    .setBackground('#f1f3f4')
    .setFontColor('#202124')
    .setWrap(true);

  var bodyRows = rows.length > 0 ? rows : [headers.map(function () {
    return '';
  })];

  var bodyRange = sheet.getRange(startRow + 2, startColumn, bodyRows.length, headers.length);
  bodyRange
    .setValues(bodyRows)
    .setBackground('#ffffff')
    .setBorder(true, true, true, true, true, true, '#e0e0e0', SpreadsheetApp.BorderStyle.SOLID)
    .setWrap(true)
    .setVerticalAlignment('top');

  widths.forEach(function (width, index) {
    sheet.setColumnWidth(startColumn + index, width);
  });
}

function buildActionItems_(requests, followUps, today) {
  var items = [];

  followUps.forEach(function (followUp) {
    if (isOpenFollowUp_(followUp) && isBeforeToday_(followUp['Due Date'], today)) {
      items.push([
        'Overdue follow-up',
        followUp['Follow-up ID'],
        followUp['Client Name'],
        formatDateForDashboard_(followUp['Due Date']),
        followUp.Notes
      ]);
    }
  });

  requests.forEach(function (request) {
    if (request.Priority === 'Urgent' && ['Paid', 'Cancelled', 'Lost'].indexOf(request.Status) === -1) {
      items.push([
        'Urgent request',
        request['Request ID'],
        request['Client Name'],
        request.Status,
        request['Service Type'] + ': ' + request.Description
      ]);
    }
  });

  requests.forEach(function (request) {
    if (request.Status === 'Done' && ['Unpaid', 'Not Invoiced', 'Overdue'].indexOf(request['Payment Status']) !== -1) {
      items.push([
        'Unpaid completed job',
        request['Request ID'],
        request['Client Name'],
        request['Payment Status'],
        'Quote amount: ' + formatCurrencyForDashboard_(request['Quote Amount'])
      ]);
    }
  });

  if (items.length === 0) {
    return [['No action needed', '', '', '', 'All urgent, overdue, and unpaid completed items are clear.']];
  }

  return items.slice(0, 12);
}

function buildPipelineSummary_(requests) {
  return SERVICEOPS.LISTS.REQUEST_STATUSES.map(function (status) {
    var matching = requests.filter(function (request) {
      return request.Status === status;
    });

    return [
      status,
      matching.length,
      matching.reduce(function (total, request) {
        return total + Number(request['Quote Amount'] || 0);
      }, 0)
    ];
  });
}

function buildFollowUpSummary_(followUps, today) {
  return SERVICEOPS.LISTS.FOLLOW_UP_STATUSES.map(function (status) {
    var matching = followUps.filter(function (followUp) {
      return followUp.Status === status;
    });
    var overdueCount = matching.filter(function (followUp) {
      return isOpenFollowUp_(followUp) && isBeforeToday_(followUp['Due Date'], today);
    }).length;

    return [status, matching.length, overdueCount];
  });
}

function buildRevenueByService_(requests, payments) {
  var paidByRequest = {};

  payments.forEach(function (payment) {
    if (payment['Payment Status'] === 'Paid') {
      paidByRequest[payment['Request ID']] = (paidByRequest[payment['Request ID']] || 0) + Number(payment.Amount || 0);
    }
  });

  return SERVICEOPS.LISTS.SERVICE_TYPES.map(function (serviceType) {
    var matching = requests.filter(function (request) {
      return request['Service Type'] === serviceType;
    });

    return [
      serviceType,
      matching.reduce(function (total, request) {
        return total + Number(request['Quote Amount'] || 0);
      }, 0),
      matching.reduce(function (total, request) {
        return total + Number(paidByRequest[request['Request ID']] || 0);
      }, 0)
    ];
  }).filter(function (row) {
    return row[1] > 0 || row[2] > 0;
  });
}

function buildTechnicianSummary_(technicians) {
  return technicians.map(function (technician) {
    var openJobs = Number(technician['Current Open Jobs'] || 0);
    var maxJobs = Number(technician['Max Jobs Per Day'] || 0);
    var utilization = maxJobs === 0 ? 0 : openJobs / maxJobs;
    var status = utilization >= 1 ? 'At capacity' : utilization >= 0.75 ? 'Busy' : 'Available';

    return [
      technician.Name,
      openJobs,
      maxJobs,
      utilization,
      status
    ];
  });
}

function buildWeeklyRequests_(requests, today) {
  var weeks = [];

  for (var i = 3; i >= 0; i -= 1) {
    var weekStart = startOfWeek_(dateWithDayOffset_(today, -7 * i));
    var nextWeek = dateWithDayOffset_(weekStart, 7);
    var count = countWhere_(requests, function (request) {
      return request['Created At'] instanceof Date &&
        request['Created At'].getTime() >= weekStart.getTime() &&
        request['Created At'].getTime() < nextWeek.getTime();
    });

    weeks.push([formatDateForDashboard_(weekStart), count]);
  }

  return weeks;
}

function addDashboardCharts_(sheet, model) {
  if (model.pipeline.length > 0) {
    sheet.insertChart(
      sheet.newChart()
        .asPieChart()
        .addRange(sheet.getRange(10, 7, model.pipeline.length + 1, 2))
        .setPosition(9, 11, 0, 0)
        .setOption('title', 'Request Status Distribution')
        .setOption('legend', { position: 'right' })
        .setOption('width', 420)
        .setOption('height', 240)
        .build()
    );
  }

  if (model.revenueByService.length > 0) {
    sheet.insertChart(
      sheet.newChart()
        .asColumnChart()
        .addRange(sheet.getRange(26, 7, model.revenueByService.length + 1, 3))
        .setPosition(25, 11, 0, 0)
        .setOption('title', 'Revenue by Service Type')
        .setOption('legend', { position: 'bottom' })
        .setOption('width', 520)
        .setOption('height', 260)
        .build()
    );
  }

  if (model.weeklyRequests.length > 0) {
    sheet.insertChart(
      sheet.newChart()
        .asLineChart()
        .addRange(sheet.getRange(43, 7, model.weeklyRequests.length + 1, 2))
        .setPosition(42, 11, 0, 0)
        .setOption('title', 'Weekly New Requests')
        .setOption('legend', { position: 'none' })
        .setOption('width', 420)
        .setOption('height', 220)
        .build()
    );
  }
}

function formatDashboardNumbers_(sheet) {
  sheet.getRange('I11:I24').setNumberFormat('$#,##0.00');
  sheet.getRange('H27:I40').setNumberFormat('$#,##0.00');
  sheet.getRange('D27:D36').setNumberFormat('0.0%');
  sheet.getRange('A9:E9').setFontSize(11);
  sheet.getRange('G9:I9').setFontSize(11);
  sheet.getRange('A25:E25').setFontSize(11);
  sheet.getRange('G25:I25').setFontSize(11);
  sheet.getRange('A42:C42').setFontSize(11);
  sheet.getRange('G42:H42').setFontSize(11);

  ['A', 'B', 'C', 'D', 'E', 'G', 'H', 'I', 'J'].forEach(function (column) {
    sheet.getRange(column + ':' + column).setVerticalAlignment('middle');
  });
}

function readDashboardObjects_(ss, sheetName, headers) {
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

function removeDashboardCharts_(sheet) {
  sheet.getCharts().forEach(function (chart) {
    sheet.removeChart(chart);
  });
}

function countWhere_(items, predicate) {
  return items.filter(predicate).length;
}

function sumWhere_(items, predicate, fieldName) {
  return items.reduce(function (total, item) {
    return predicate(item) ? total + Number(item[fieldName] || 0) : total;
  }, 0);
}

function isOpenFollowUp_(followUp) {
  return ['Open', 'Overdue'].indexOf(followUp.Status) !== -1;
}

function isBeforeToday_(value, today) {
  return value instanceof Date && startOfDay_(value).getTime() < today.getTime();
}

function startOfDay_(date) {
  var copy = new Date(date.getTime());
  copy.setHours(0, 0, 0, 0);
  return copy;
}

function startOfWeek_(date) {
  var copy = startOfDay_(date);
  var day = copy.getDay();
  var offset = day === 0 ? -6 : 1 - day;
  copy.setDate(copy.getDate() + offset);
  return copy;
}

function dateWithDayOffset_(date, offsetDays) {
  var copy = new Date(date.getTime());
  copy.setDate(copy.getDate() + offsetDays);
  return copy;
}

function formatDateForDashboard_(date) {
  if (!(date instanceof Date) || isNaN(date.getTime())) {
    return '';
  }

  return Utilities.formatDate(date, Session.getScriptTimeZone() || SERVICEOPS.DEFAULT_TIMEZONE, 'yyyy-MM-dd');
}

function formatCurrencyForDashboard_(value) {
  return '$' + Number(value || 0).toFixed(2);
}

function getDashboardTimezone_(ss) {
  return getSetting_(ss, SERVICEOPS.SETTINGS_KEYS.TIMEZONE) || Session.getScriptTimeZone() || SERVICEOPS.DEFAULT_TIMEZONE;
}
