/**
 * ServiceOps Sheet CRM shared constants.
 */

const SERVICEOPS = {
  MENU_NAME: 'ServiceOps CRM',
  PROJECT_FOLDER_NAME: 'ServiceOps Sheet CRM Demo',
  DEFAULT_TIMEZONE: 'Europe/Warsaw',
  DEFAULT_OWNER_EMAIL: 'your.email@example.com',

  SHEETS: {
    DASHBOARD: 'Dashboard',
    REQUESTS: 'Requests',
    CLIENTS: 'Clients',
    JOBS: 'Jobs',
    TECHNICIANS: 'Technicians',
    FOLLOW_UPS: 'FollowUps',
    PAYMENTS: 'Payments',
    SETTINGS: 'Settings',
    EMAIL_TEMPLATES: 'EmailTemplates',
    LOGS: 'Logs',
    FORM_RESPONSES: 'FormResponses',
    README: 'ReadMe'
  },

  HEADERS: {
    Dashboard: [],
    Requests: [
      'Request ID',
      'Created At',
      'Source',
      'Client ID',
      'Client Name',
      'Email',
      'Phone',
      'Service Type',
      'Priority',
      'Address',
      'Description',
      'Preferred Date',
      'Assigned Technician',
      'Status',
      'Quote Amount',
      'Quote PDF URL',
      'Next Follow-up Date',
      'Last Contacted At',
      'Payment Status',
      'Notes'
    ],
    Clients: [
      'Client ID',
      'Client Name',
      'Email',
      'Phone',
      'Address',
      'Client Type',
      'First Request Date',
      'Total Requests',
      'Total Revenue',
      'Last Contacted At',
      'Notes'
    ],
    Jobs: [
      'Job ID',
      'Request ID',
      'Client ID',
      'Service Type',
      'Assigned Technician',
      'Scheduled Date',
      'Start Time',
      'End Time',
      'Job Status',
      'Estimated Hours',
      'Actual Hours',
      'Job Notes'
    ],
    Technicians: [
      'Technician ID',
      'Name',
      'Email',
      'Phone',
      'Skills',
      'Active',
      'Max Jobs Per Day',
      'Current Open Jobs',
      'Notes'
    ],
    FollowUps: [
      'Follow-up ID',
      'Request ID',
      'Client ID',
      'Client Name',
      'Follow-up Type',
      'Due Date',
      'Status',
      'Owner',
      'Completed At',
      'Notes'
    ],
    Payments: [
      'Payment ID',
      'Request ID',
      'Client ID',
      'Amount',
      'Payment Status',
      'Due Date',
      'Paid Date',
      'Payment Link',
      'Notes'
    ],
    Settings: ['Key', 'Value', 'Notes'],
    EmailTemplates: ['Template Key', 'Subject', 'Body'],
    Logs: ['Timestamp', 'Action', 'Entity Type', 'Entity ID', 'Status', 'Message', 'User'],
    FormResponses: [
      'Timestamp',
      'Client Name',
      'Email',
      'Phone',
      'Service Type',
      'Address',
      'Request Description',
      'Preferred Service Date',
      'Priority'
    ],
    ReadMe: ['Section', 'Details']
  },

  LISTS: {
    REQUEST_STATUSES: [
      'New',
      'Needs Review',
      'Quoted',
      'Scheduled',
      'In Progress',
      'Done',
      'Paid',
      'Cancelled',
      'Lost'
    ],
    PRIORITIES: ['Low', 'Normal', 'High', 'Urgent'],
    PAYMENT_STATUSES: ['Not Invoiced', 'Unpaid', 'Paid', 'Overdue', 'Cancelled'],
    REQUEST_PAYMENT_STATUSES: ['Not Invoiced', 'Unpaid', 'Paid', 'Cancelled'],
    JOB_STATUSES: ['Not Scheduled', 'Scheduled', 'In Progress', 'Completed', 'Cancelled'],
    FOLLOW_UP_TYPES: [
      'Quote Follow-up',
      'Scheduling Follow-up',
      'Payment Reminder',
      'Post-Service Check',
      'General'
    ],
    FOLLOW_UP_STATUSES: ['Open', 'Completed', 'Overdue', 'Cancelled'],
    CLIENT_TYPES: ['Residential', 'Small Business', 'Property Manager', 'Repeat Client'],
    SERVICE_TYPES: [
      'Plumbing repair',
      'Electrical inspection',
      'Window installation',
      'Deep cleaning',
      'Boiler maintenance',
      'Furniture assembly',
      'Bathroom repair',
      'Property inspection'
    ],
    TECHNICIAN_NAMES: ['Unassigned']
  },

  SETTINGS_KEYS: {
    SAFE_EMAIL_MODE: 'SAFE_EMAIL_MODE',
    DEMO_OWNER_EMAIL: 'DEMO_OWNER_EMAIL',
    QUOTE_FOLLOWUP_DAYS: 'QUOTE_FOLLOWUP_DAYS',
    PAYMENT_FOLLOWUP_DAYS: 'PAYMENT_FOLLOWUP_DAYS',
    TIMEZONE: 'TIMEZONE',
    SPREADSHEET_ID: 'SPREADSHEET_ID',
    PROJECT_FOLDER_ID: 'PROJECT_FOLDER_ID',
    GENERATED_QUOTES_FOLDER_ID: 'GENERATED_QUOTES_FOLDER_ID',
    GENERATED_SOURCE_DOCS_FOLDER_ID: 'GENERATED_SOURCE_DOCS_FOLDER_ID',
    PORTFOLIO_SCREENSHOTS_FOLDER_ID: 'PORTFOLIO_SCREENSHOTS_FOLDER_ID',
    DOCUMENTATION_FOLDER_ID: 'DOCUMENTATION_FOLDER_ID',
    QUOTE_TEMPLATE_ID: 'QUOTE_TEMPLATE_ID',
    FORM_ID: 'FORM_ID'
  },

  LOG_STATUS: {
    SUCCESS: 'SUCCESS',
    ERROR: 'ERROR',
    WARNING: 'WARNING',
    PREVIEW: 'PREVIEW',
    SKIPPED: 'SKIPPED'
  }
};

SERVICEOPS.SHEET_ORDER = [
  SERVICEOPS.SHEETS.DASHBOARD,
  SERVICEOPS.SHEETS.REQUESTS,
  SERVICEOPS.SHEETS.CLIENTS,
  SERVICEOPS.SHEETS.JOBS,
  SERVICEOPS.SHEETS.TECHNICIANS,
  SERVICEOPS.SHEETS.FOLLOW_UPS,
  SERVICEOPS.SHEETS.PAYMENTS,
  SERVICEOPS.SHEETS.SETTINGS,
  SERVICEOPS.SHEETS.EMAIL_TEMPLATES,
  SERVICEOPS.SHEETS.LOGS,
  SERVICEOPS.SHEETS.FORM_RESPONSES,
  SERVICEOPS.SHEETS.README
];

SERVICEOPS.SETTINGS_LIST_COLUMNS = [
  { title: 'Service Types', key: 'SERVICE_TYPES', column: 5 },
  { title: 'Request Statuses', key: 'REQUEST_STATUSES', column: 6 },
  { title: 'Priority Values', key: 'PRIORITIES', column: 7 },
  { title: 'Request Payment Statuses', key: 'REQUEST_PAYMENT_STATUSES', column: 8 },
  { title: 'Job Statuses', key: 'JOB_STATUSES', column: 9 },
  { title: 'Follow-up Types', key: 'FOLLOW_UP_TYPES', column: 10 },
  { title: 'Follow-up Statuses', key: 'FOLLOW_UP_STATUSES', column: 11 },
  { title: 'Client Types', key: 'CLIENT_TYPES', column: 12 },
  { title: 'Technician Names', key: 'TECHNICIAN_NAMES', column: 13 },
  { title: 'Payment Statuses', key: 'PAYMENT_STATUSES', column: 14 }
];

SERVICEOPS.DRIVE_FOLDERS = [
  {
    settingKey: SERVICEOPS.SETTINGS_KEYS.GENERATED_QUOTES_FOLDER_ID,
    name: 'Generated Quotes'
  },
  {
    settingKey: SERVICEOPS.SETTINGS_KEYS.GENERATED_SOURCE_DOCS_FOLDER_ID,
    name: 'Generated Source Docs'
  },
  {
    settingKey: SERVICEOPS.SETTINGS_KEYS.PORTFOLIO_SCREENSHOTS_FOLDER_ID,
    name: 'Portfolio Screenshots'
  },
  {
    settingKey: SERVICEOPS.SETTINGS_KEYS.DOCUMENTATION_FOLDER_ID,
    name: 'Documentation'
  }
];
