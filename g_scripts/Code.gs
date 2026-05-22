/**
 * ServiceOps Sheet CRM menu routing.
 */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu(SERVICEOPS.MENU_NAME)
    .addItem('Initial Setup', 'initialSetup')
    .addSeparator()
    .addItem('Generate Mock Data', 'generateMockData')
    .addItem('Create Demo Form', 'createDemoForm')
    .addItem('Create Quote Template', 'createQuoteTemplate')
    .addItem('Install Triggers', 'installTriggers')
    .addSeparator()
    .addItem('Generate Quote PDF for Selected Request', 'generateQuotePdfForSelectedRequest')
    .addItem('Send Quote Email for Selected Request', 'sendQuoteEmailForSelectedRequest')
    .addItem('Create Follow-up for Selected Request', 'createFollowUpForSelectedRequest')
    .addItem('Mark Selected Request as Paid', 'markSelectedRequestAsPaid')
    .addSeparator()
    .addItem('Preview Daily Digest', 'previewDailyDigest')
    .addItem('Refresh Dashboard', 'refreshDashboard')
    .addItem('Reset Demo Data', 'resetDemoData')
    .addSeparator()
    .addItem('Open README', 'openReadMe')
    .addToUi();
}

function onInstall() {
  onOpen();
}
