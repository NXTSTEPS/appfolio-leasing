/**
 * AppFolio Assistant - Google Sheet + Apps Script.
 *
 * Works with the AppFolio Bridge on a Windows PC:
 *
 *   AppFolio --(bridge reads it)--> PC bridge --(HTTPS POST)--> this script --> emails
 *                                                                       \--> this sheet
 *
 * The bridge does only what needs AppFolio: read data, download ledger PDFs and
 * enter approved bills. This script does everything else: keeps the Lease
 * Tracker, sends tenant reminders and staff emails, and holds bill approvals.
 * Who gets what is set in the Settings tab - no code changes needed.
 *
 * Without a PC the sheet can still run on AppFolio's scheduled report emails
 * or the AppFolio Reports API ("Data source" setting), with fewer features.
 *
 * Install: apps-script/README.md. Version history: see VERSION below.
 */

var VERSION = '2.7.3';  // Verified lease execution and working list
var AI_FALLBACK_MODEL = 'gemini-3.5-flash-lite';   // used when the chosen model is overloaded
// One run (a sync or a menu click) is one script execution, so these reset every time.
var RUN_STARTED_ = Date.now();
var AI_BUDGET_MS_ = 200000;  // the PC bridge waits 330s for an answer and Apps Script stops at 360s: stop asking Gemini after 200s
var aiDown_ = '';            // set once Gemini hangs or is overloaded; the rest of the run skips it

// ================================================================ menu

function onOpen() {
  renewalRequireBound_();
  renewalMenu_();
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('AppFolio Tools')
    .addItem('1. Set up this spreadsheet', 'setup')
    .addItem('2. Connect the PC bridge', 'connectBridge')
    .addItem('Connection status', 'showStatus')
    .addSeparator()
    .addItem('Preview reminders (no email)', 'previewReminders')
    .addItem('Send due reminders now', 'sendDueReminders')
    .addItem('Email me a sample reminder for the selected row', 'sampleReminder')
    .addItem('Send leasing summary now', 'sendSummary')
    .addItem('Set up lease working list', 'setupLeaseWorkingList')
    .addItem('Verify execution for selected lease', 'verifySelectedLeaseExecution')
    .addItem('Save Gemini API key (AI wording)', 'promptGeminiKey')
    .addSeparator()
    .addSubMenu(ui.createMenu('Bills')
      .addItem('Approve selected request', 'approveSelectedBill')
      .addItem('Reject selected request', 'rejectSelectedBill')
      .addItem('Copy selected request to a new row', 'duplicateSelectedBill')
      .addItem('Check bill emails now', 'checkBillEmails')
      .addItem('Save Gemini API key (optional)', 'promptGeminiKey'))
    .addSeparator()
    .addItem('Turn on automation', 'installTriggers')
    .addItem('Turn off automation', 'removeTriggers')
    .addSubMenu(ui.createMenu('Without the PC bridge')
      .addItem('Refresh AppFolio data now (email/API)', 'refreshData')
      .addItem('Save AppFolio API keys (API mode)', 'promptApiKeys'))
    .addToUi();
}

// ================================================================ tabs and settings

var TAB = {
  settings: 'Settings',
  tracker: 'Lease Tracker',
  leaseWorking: 'Lease Working List',
  log: 'Reminder Log',
  bills: 'Bill Requests',
  moveouts: 'Move-outs',
  bridgeLog: 'Bridge Log',
  tenants: 'Data: Tenants',
  vacancies: 'Data: Vacancies',
  applications: 'Data: Applications',
  delinquency: 'Data: Delinquency',
  leases: 'Data: Leases',
  vendors: 'Lists: Vendors',
  properties: 'Lists: Properties',
  gl: 'Lists: GL Accounts',
  categories: 'Lists: Cost Categories'
};

// [name, default, help]. A row whose name starts with "##" is a section heading.
var DEFAULT_SETTINGS = [
  ['## General', '', ''],
  ['Company name', 'Your Property Management Company', 'Shown in emails'],
  ['Reply-to email', '', 'Replies to any email go here'],
  ['Test mode email', '', 'While filled, EVERY email goes only to this address, marked [TEST]'],
  ['Alert emails', '', 'Who hears about problems: PC bridge offline, a failed job, an AppFolio sign-in that expired'],
  ['Data source', 'bridge', 'bridge (PC bridge, recommended), email (AppFolio report emails) or api (AppFolio Reports API)'],
  ['## Leasing', '', ''],
  ['Staff emails', '', 'Get the leasing summary and are CC\'d on tenant reminders. Comma-separated'],
  ['Tenant portal link', 'https://yourcompany.appfolio.com/connect', 'Your AppFolio resident portal'],
  ['Send tenant reminders', 'NO', 'YES to email tenants. Leave NO until the preview looks right'],
  ['First reminder after (days)', '2', 'Days after the lease was sent'],
  ['Remind every (days)', '3', 'An AppFolio "Resend" also counts as a reminder'],
  ['Maximum reminders', '6', 'After this the lease is flagged for a phone call'],
  ['Escalate after (days)', '14', 'Marked OVERDUE in the summary'],
  ['Stale after (days)', '60', 'Older unsigned leases are never emailed automatically: confirm or cancel them in AppFolio'],
  ['Leases ending within (days)', '90', 'Added to the tracker as Renewal due'],
  ['Rent increase every (months)', '12', 'Month-to-month rows: Increase due = Last rent increase + this many months'],
  ['Increase heads-up (days)', '30', 'Month-to-month increases due within this many days are listed in the leasing summary'],
  ['Reminder subject', 'Reminder: your lease for {unit} is waiting for your signature', '{unit} is replaced with the address'],
  ['Reminder subject (Spanish)', 'Recordatorio: su contrato de arrendamiento de {unit} está esperando su firma', 'Used for Lease Tracker rows whose Language is Spanish'],
  ['Reminders signed by', '', 'Your first name, e.g. Tzipora. Reminder emails and texts are signed with it and the company name'],
  ['AI reminder wording', 'YES', 'YES = Gemini writes each reminder email and text so they read personally (needs AppFolio Tools > Save Gemini API key). Falls back to the standard wording if Gemini is unavailable'],
  ['AI model', 'gemini-3.5-flash', 'Gemini model name. gemini-3.5-flash is reliable on free keys (Nov 2026); 3.8-flash often answers 503 or hangs. If this one is busy, gemini-3.5-flash-lite is tried'],
  ['## Delinquency', '', ''],
  ['Delinquency emails', '', 'Get the daily balances-over-threshold report'],
  ['Delinquency threshold ($)', '500', 'Used by the leasing summary. The PC bridge has its own threshold in company.json'],
  ['## Move-outs', '', ''],
  ['Move-out alert emails', '', 'Get an email when a tenant move-out starts'],
  ['Ledger review to', '', 'Gets the tenant ledger PDF 45 days after move-out'],
  ['Ledger review CC', '', 'Optional'],
  ['## Bills', '', ''],
  ['Bill approvers', '', 'Google accounts allowed to approve bills (must match approvers in company.json on the PC)'],
  ['Bill notification emails', '', 'Told about new requests, posted bills, payments and problems'],
  ['Bill email search', '', 'Gmail search for incoming bills/receipts, e.g. to:bills@yourcompany.com newer_than:7d. Blank = off'],
  ['Reimbursement payee', '', 'For reimbursements: the AppFolio vendor that is paid back (exact text from Lists: Vendors, Vendor column)'],
  ['Bill cost category', '', 'Exact text from Lists: Cost Categories'],
  ['Default due in (days)', '0', 'Due date = bill date + this many days when Due Date is blank'],
  ['## Without the PC bridge (Data source email or api)', '', ''],
  ['AppFolio address', 'yourcompany', 'The part before .appfolio.com (API mode)'],
  ['Tenants report search', 'from:appfolio subject:"Tenant Directory" has:attachment newer_than:3d', 'Gmail search for the scheduled Tenant Directory CSV'],
  ['Vacancy report search', 'from:appfolio subject:"Unit Vacancy" has:attachment newer_than:3d', 'Optional'],
  ['Applications report search', 'from:appfolio subject:"Rental Applications" has:attachment newer_than:3d', 'Optional'],
  ['Delinquency report search', 'from:appfolio subject:"Delinquency" has:attachment newer_than:3d', 'Optional'],
  ['Tenants API report', 'tenant_directory', 'API mode'],
  ['Vacancy API report', 'unit_vacancy', 'API mode'],
  ['Applications API report', 'rental_applications', 'API mode'],
  ['Delinquency API report', 'delinquency', 'API mode']
];

function settings_() {
  var sheet = SpreadsheetApp.getActive().getSheetByName(TAB.settings);
  if (!sheet) throw new Error('Run "AppFolio Tools > 1. Set up this spreadsheet" first.');
  var values = sheet.getRange(2, 1, Math.max(sheet.getLastRow() - 1, 1), 2).getValues();
  var s = {};
  values.forEach(function (row) { if (row[0]) s[String(row[0]).trim()] = String(row[1] == null ? '' : row[1]).trim(); });
  var num = function (name, dflt) { var n = Number(s[name]); return isFinite(n) && s[name] !== '' ? n : dflt; };
  return {
    raw: s,
    company: s['Company name'] || '',
    replyTo: s['Reply-to email'] || '',
    testEmail: s['Test mode email'] || '',
    alerts: splitEmails_(s['Alert emails']),
    source: (s['Data source'] || 'bridge').toLowerCase(),
    staff: splitEmails_(s['Staff emails']),
    portal: s['Tenant portal link'] || '',
    sendTenant: /^y/i.test(s['Send tenant reminders'] || ''),
    signedBy: s['Reminders signed by'] || '',
    ai: !/^n/i.test(s['AI reminder wording'] || 'YES'),
    aiModel: s['AI model'] || 'gemini-3.5-flash',
    firstAfter: num('First reminder after (days)', 2),
    every: num('Remind every (days)', 3),
    max: num('Maximum reminders', 6),
    escalate: num('Escalate after (days)', 14),
    stale: num('Stale after (days)', 60),
    expiringDays: num('Leases ending within (days)', 90),
    increaseMonths: num('Rent increase every (months)', 12),
    increaseAhead: num('Increase heads-up (days)', 30),
    reminderSubject: s['Reminder subject'] || 'Reminder: your lease for {unit} is waiting for your signature',
    reminderSubjectEs: s['Reminder subject (Spanish)'] || 'Recordatorio: su contrato de arrendamiento de {unit} está esperando su firma',
    delinquencyTo: splitEmails_(s['Delinquency emails']),
    delinquencyMin: num('Delinquency threshold ($)', 500),
    moveoutTo: splitEmails_(s['Move-out alert emails']),
    ledgerTo: splitEmails_(s['Ledger review to']),
    ledgerCc: splitEmails_(s['Ledger review CC']),
    approvers: splitEmails_(s['Bill approvers']).map(function (e) { return e.toLowerCase(); }),
    billNotify: splitEmails_(s['Bill notification emails']),
    billSearch: s['Bill email search'] || '',
    reimbursementPayee: s['Reimbursement payee'] || '',
    costCategory: s['Bill cost category'] || '',
    dueDays: num('Default due in (days)', 0),
    subdomain: s['AppFolio address'],
    searches: { tenants: s['Tenants report search'], vacancies: s['Vacancy report search'],
                applications: s['Applications report search'], delinquency: s['Delinquency report search'] },
    apiReports: { tenants: s['Tenants API report'], vacancies: s['Vacancy API report'],
                  applications: s['Applications API report'], delinquency: s['Delinquency API report'] },
    forceTest: false
  };
}

/** Everyone who should hear about a problem, never empty. */
function alertTo_(cfg) {
  if (cfg.alerts.length) return cfg.alerts;
  if (cfg.staff.length) return cfg.staff;
  var owner = Session.getEffectiveUser().getEmail();
  return owner ? [owner] : [];
}

// ================================================================ setup

var TRACKER_HEADERS = ['Status', 'Unit / Property', 'Tenant names', 'Tenant emails', 'Lease sent on',
  'New lease starts', 'Old lease ends', 'Reminders sent', 'Last reminder', 'Signed on', 'Notes',
  'AppFolio resent on', 'AppFolio lease ID', 'Signature status', 'Reminders go to', 'Text to send', 'Reminder facts',
  'Language', 'Owner', 'Last rent increase', 'Increase due',
  'Renewal decision', 'Renewal monthly rent', 'Renewal response on', 'Renewal review ID',
  'Verified lease ID', 'Execution verified at', 'Execution evidence'];
var C = { status: 0, unit: 1, names: 2, emails: 3, sent: 4, newStart: 5, oldEnd: 6, count: 7, last: 8,
          signed: 9, notes: 10, resent: 11, docId: 12, signers: 13, remind: 14, text: 15, facts: 16, lang: 17,
          owner: 18, lastIncrease: 19, increaseDue: 20, verifiedLeaseId: 25, verifiedAt: 26, executionEvidence: 27 };
var LANGUAGES = ['English', 'Spanish'];
var TRACKER_STATUSES = ['Out for signing', 'Ready to countersign', 'Renewal due', 'Month-to-month', 'Signed', 'Needs execution review', 'Fully executed', 'Paused', 'Cancelled'];

var BILL_HEADERS = ['Request ID', 'Status', 'Received', 'From', 'Email subject', 'Reimbursable',
  'Expense Vendor', 'Payee', 'Property', 'GL Account', 'Amount', 'Bill Date', 'Due Date',
  'Description of Work', 'Receipt Link', 'Notes / Error', 'Approved By', 'Approved At',
  'AppFolio Bill ID', 'AppFolio Bill Link', 'Payment Status', 'Last Updated',
  'Payee ID', 'Property ID', 'GL Account ID', 'Reference', 'Payload Hash', 'Event ID', 'Approval Snapshot'];
var BILL_STATUSES = ['NEEDS REVIEW', 'APPROVED', 'POSTED', 'PAID', 'NEEDS CORRECTION', 'REJECTED'];

var LIST_HEADERS = {
  vendors: ['Vendor', 'Vendor ID', 'Name', 'Default GL Account', 'Payment Type', 'Payee Choice'],
  properties: ['Property', 'Property ID', 'Name'],
  gl: ['GL Account', 'GL Account ID'],
  categories: ['Cost Category', 'Cost Category ID']
};

function setup() {
  renewalRequireBound_();
  var ss = SpreadsheetApp.getActive();
  var s = ss.getSheetByName(TAB.settings) || ss.insertSheet(TAB.settings, 0);
  if (s.getLastRow() < 1) {
    s.getRange(1, 1, 1, 3).setValues([['Setting', 'Value', 'Help']]).setFontWeight('bold');
    s.setFrozenRows(1);
    s.setColumnWidth(1, 240); s.setColumnWidth(2, 380); s.setColumnWidth(3, 520);
  }
  // Add any settings this version introduced, keeping existing values.
  var existing = {};
  if (s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, 1).getValues().forEach(function (r) { existing[String(r[0]).trim()] = true; });
  var owner = Session.getEffectiveUser().getEmail();
  DEFAULT_SETTINGS.forEach(function (row) {
    if (existing[row[0]]) return;
    var value = row[1];
    if (!value && owner && /^(Reply-to email|Alert emails|Staff emails|Bill approvers)$/.test(row[0])) value = owner;
    s.appendRow([row[0], value, row[2]]);
  });

  ensureTab_(TAB.tracker, TRACKER_HEADERS, 1);
  var tracker = ss.getSheetByName(TAB.tracker);
  applyLeaseStatusValidation_(tracker);
  tracker.hideColumns(C.facts + 1); // machine-readable; "Reminders go to" and "Text to send" are the readable version
  // Blank means English. AppFolio doesn't record a tenant's language, so staff pick Spanish here.
  tracker.getRange(2, C.lang + 1, 999, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(LANGUAGES, true).setAllowInvalid(false).build());
  ensureTab_(TAB.log, ['When', 'Unit', 'To', 'Reminder #', 'Result', 'Detail']);
  ensureTab_(TAB.bills, BILL_HEADERS);
  var bills = ss.getSheetByName(TAB.bills);
  bills.getRange(2, col_(BILL_HEADERS, 'Status'), 999, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(BILL_STATUSES, true).build());
  bills.getRange(2, col_(BILL_HEADERS, 'Reimbursable'), 999, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireCheckbox().build());
  ensureTab_(TAB.moveouts, ['When', 'Type', 'Property', 'Unit', 'Tenant', 'Move-out date', 'Sent to', 'Delivery ID']);
  ensureTab_(TAB.bridgeLog, ['When', 'Action', 'Delivery ID', 'Result', 'Detail']);
  Object.keys(LIST_HEADERS).forEach(function (k) { ensureTab_(TAB[k], LIST_HEADERS[k]); });
  applyBillDropdowns_();
  SpreadsheetApp.getUi().alert('Ready.\n\n1. Fill in the Settings tab (emails are pre-filled with your address).\n' +
    '2. Deploy the web app (README step A4), then AppFolio Tools > 2. Connect the PC bridge.');
}

function ensureTab_(name, headers, position) {
  var ss = SpreadsheetApp.getActive();
  var sheet = ss.getSheetByName(name) || (position != null ? ss.insertSheet(name, position) : ss.insertSheet(name));
  var width = headers.length;
  // A tab made narrower than this version needs (e.g. by an older install) gets the missing columns first;
  // reading past the last column throws "outside the dimensions of the sheet".
  if (sheet.getMaxColumns() < width) sheet.insertColumnsAfter(sheet.getMaxColumns(), width - sheet.getMaxColumns());
  var current = sheet.getLastRow() >= 1 ? sheet.getRange(1, 1, 1, width).getValues()[0] : [];
  var changed = false;
  for (var i = 0; i < width; i++) {
    if (String(current[i] || '') !== headers[i]) {
      if (current[i]) continue; // never overwrite a column someone renamed or used
      current[i] = headers[i]; changed = true;
    }
  }
  if (changed || sheet.getLastRow() < 1) {
    sheet.getRange(1, 1, 1, width).setValues([current]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function col_(headers, name) { return headers.indexOf(name) + 1; }

// ================================================================ PC bridge connection

function connectBridge() {
  renewalRequireBound_();
  var ui = SpreadsheetApp.getUi();
  var props = PropertiesService.getScriptProperties();
  var token = props.getProperty('BRIDGE_TOKEN');
  if (token) {
    var keep = ui.alert('Connect the PC bridge', 'This sheet already has a connection key.\n\nYES = show the same code again.\n' +
      'NO = make a NEW key (the PC must then be connected again).', ui.ButtonSet.YES_NO);
    if (keep === ui.Button.NO) token = null;
  }
  if (!token) {
    token = randomKey_();
    props.setProperty('BRIDGE_TOKEN', token);
    props.setProperty('BILL_HMAC_KEY', randomKey_());
  }
  if (!props.getProperty('BILL_HMAC_KEY')) props.setProperty('BILL_HMAC_KEY', randomKey_());
  var detected = '';
  try { detected = ScriptApp.getService().getUrl() || ''; } catch (e) { detected = ''; }
  var answer = ui.prompt('Web app URL',
    'Paste the Web app URL from Deploy > Manage deployments (it ends with /exec).' +
    (/\/exec$/.test(detected) ? '\n\nLeave blank to use:\n' + detected : ''), ui.ButtonSet.OK_CANCEL);
  if (answer.getSelectedButton() !== ui.Button.OK) return;
  var url = answer.getResponseText().replace(/\s+/g, '') || detected;
  url = url.replace(/\/u\/\d+(?=\/)/, '');  // browser account number, not part of the address
  if (!WEB_APP_URL_RE.test(url)) {
    ui.alert('That is not one web app URL:\n\n' + url + '\n\nIt should look like\nhttps://script.google.com/macros/s/AKfy…/exec\n' +
      '(or .../a/macros/yourdomain.com/s/AKfy…/exec). Clear the box, paste the URL once, and try again.');
    return;
  }
  props.setProperty('WEB_APP_URL', url);
  var code = 'AFB1.' + Utilities.base64EncodeWebSafe(JSON.stringify({
    url: url, token: token, billKey: props.getProperty('BILL_HMAC_KEY')
  })).replace(/=+$/, '');
  var html = HtmlService.createHtmlOutput(
    '<div style="font-family:Arial,sans-serif;font-size:13px">' +
    '<p>On the PC run <b>.\\scripts\\connect_apps_script.ps1</b> (setup.ps1 does this for you) and paste this code:</p>' +
    '<textarea id="c" style="width:100%;height:110px;font-family:monospace;font-size:12px" readonly>' + esc_(code) + '</textarea>' +
    '<p><button onclick="var c=document.getElementById(\'c\');c.select();document.execCommand(\'copy\');this.innerText=\'Copied\'">Copy code</button></p>' +
    '<p style="color:#8a5a00">Treat this code like a password: it lets the PC send email from this account and sign bill approvals.</p></div>')
    .setWidth(520).setHeight(300);
  ui.showModalDialog(html, 'Connection code');
}

// Same rule as app/apps_script.py: personal (/macros/s/ID/exec) or Workspace (/a/macros/DOMAIN/s/ID/exec).
var WEB_APP_URL_RE = /^https:\/\/script\.google\.com\/(?:a\/macros\/[A-Za-z0-9.-]+|macros)\/s\/[A-Za-z0-9_-]{20,}\/exec$/;

function randomKey_() { return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, ''); }

function showStatus() {
  renewalRequireBound_();
  var props = PropertiesService.getScriptProperties();
  var last = props.getProperty('LAST_BRIDGE_CONTACT');
  var lines = [
    'Script version: ' + VERSION,
    'Connected: ' + (props.getProperty('BRIDGE_TOKEN') ? 'key created' : 'NOT YET (AppFolio Tools > 2)'),
    'Last message from the PC: ' + (last ? new Date(last).toString() : 'never'),
    'PC name: ' + (props.getProperty('BRIDGE_HOST') || '-'),
    'Bridge project: ' + (props.getProperty('BRIDGE_PROJECT_ID') || '-'),
    'Automation triggers: ' + ScriptApp.getProjectTriggers().map(function (t) { return t.getHandlerFunction(); }).join(', ')
  ];
  SpreadsheetApp.getUi().alert(lines.join('\n'));
}

/** A browser visit shows this; the bridge always uses POST. */
function doGet(e) {
  if (e && e.parameter && e.parameter.page === 'renewals') return renewalReviewPage_(e.parameter.token);
  return json_({ ok: true, app: 'AppFolio Assistant', version: VERSION, note: 'This address is used by the PC bridge.' });
}

var NO_DEDUPE = { 'ping': true, 'bills.queue': true, 'bills.result': true, 'bills.payment': true };

function doPost(e) {
  if (e && e.parameter && e.parameter.action === 'renewal-submit') return submitRenewalReview_(e.parameter);
  var request;
  try { request = JSON.parse(e && e.postData ? e.postData.contents : ''); }
  catch (err) { return json_({ ok: false, error: 'Request body is not JSON' }); }
  var props = PropertiesService.getScriptProperties();
  var expected = props.getProperty('BRIDGE_TOKEN');
  if (!expected) return json_({ ok: false, error: 'Not connected yet: AppFolio Tools > 2. Connect the PC bridge' });
  if (!request || !safeEqual_(String(request.token || ''), expected)) {
    bridgeLog_(String(request && request.action || '?'), '', 'REFUSED', 'wrong token');
    return json_({ ok: false, error: 'Wrong connection key. Connect the PC bridge again.' });
  }
  var action = String(request.action || '');
  var handler = HANDLERS[action];
  if (!handler) return json_({ ok: false, error: 'Unknown action ' + action + ' (update Code.gs?)' });
  var deliveryId = String(request.deliveryId || '');
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(120000)) return json_({ ok: false, error: 'Sheet is busy, try again' });
  try {
    props.setProperty('LAST_BRIDGE_CONTACT', new Date().toISOString());
    if (deliveryId && !NO_DEDUPE[action] && alreadyDelivered_(deliveryId)) {
      return json_({ ok: true, duplicate: true, result: 'already delivered' });
    }
    var result = handler(request.payload || {}, request) || {};
    var quiet = (action === 'bills.queue' && !(result.items || []).length) || (action === 'ping' && !(request.payload || {}).sendTestEmail && (request.payload || {}).heartbeat);
    if (!quiet) {
      bridgeLog_(action, deliveryId, 'ok', result.result || '');
    }
    result.ok = true;
    return json_(result);
  } catch (err) {
    bridgeLog_(action, deliveryId, 'ERROR', String(err && err.message || err));
    return json_({ ok: false, error: String(err && err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

var HANDLERS = {
  'ping': handlePing_,
  'leasing.sync': handleLeasingSync_,
  'leases.detail': handleLeaseDetail_,
  'delinquency.report': handleDelinquency_,
  'moveout.reminder': handleMoveout_,
  'moveout.ledger_review': handleLedgerReview_,
  'alert': handleAlert_,
  'lists.update': handleLists_,
  'bills.queue': handleBillsQueue_,
  'bills.result': handleBillsResult_,
  'bills.payment': handleBillsPayment_
};

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function safeEqual_(a, b) {
  if (a.length !== b.length) return false;
  var diff = 0;
  for (var i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}

function bridgeLog_(action, deliveryId, result, detail) {
  var sheet = SpreadsheetApp.getActive().getSheetByName(TAB.bridgeLog) ||
    ensureTab_(TAB.bridgeLog, ['When', 'Action', 'Delivery ID', 'Result', 'Detail']);
  sheet.appendRow([new Date(), action, deliveryId, result, String(detail || '').slice(0, 500)]);
  if (sheet.getLastRow() > 6000) sheet.deleteRows(2, 1000);
}

function alreadyDelivered_(deliveryId) {
  var sheet = SpreadsheetApp.getActive().getSheetByName(TAB.bridgeLog);
  if (!sheet || sheet.getLastRow() < 2) return false;
  var rows = sheet.getRange(2, 3, sheet.getLastRow() - 1, 2).getValues();
  for (var i = rows.length - 1; i >= 0; i--) {
    if (rows[i][0] === deliveryId && rows[i][1] === 'ok') return true;
  }
  return false;
}

function handlePing_(p) {
  var props = PropertiesService.getScriptProperties();
  if (p.projectId) props.setProperty('BRIDGE_PROJECT_ID', String(p.projectId));
  if (p.host) props.setProperty('BRIDGE_HOST', String(p.host));
  var out = { result: 'connected', sheet: SpreadsheetApp.getActive().getName(), version: VERSION,
              projectId: props.getProperty('BRIDGE_PROJECT_ID') || '' };
  if (p.sendTestEmail) {
    var cfg = settings_();
    var to = alertTo_(cfg);
    deliver_(cfg, to, 'AppFolio Assistant: the PC bridge is connected',
      '<p>The PC bridge <b>' + esc_(p.host || '') + '</b> reached this sheet. Emails will come from this account.</p>');
    out.testEmail = cfg.testEmail || to.join(', ');
  }
  return out;
}

// ================================================================ watchdog and automation

function installTriggers() {
  renewalRequireBound_();
  removeTriggers();
  var cfg = settings_();
  var made = [];
  if (cfg.source === 'bridge') {
    ScriptApp.newTrigger('watchdog').timeBased().everyHours(6).create();
    made.push('PC bridge watchdog (every 6 hours)');
  } else {
    ScriptApp.newTrigger('dailyRun').timeBased().everyDays(1).atHour(8).create();
    made.push('daily run at 8-9 AM (data from AppFolio ' + cfg.source + ')');
  }
  if (cfg.billSearch) {
    ScriptApp.newTrigger('checkBillEmails').timeBased().everyMinutes(15).create();
    made.push('bill emails every 15 minutes');
  }
  if (PropertiesService.getScriptProperties().getProperty('RENEWALS_ENABLED') === 'YES') {
    enableLeaseRenewals();
    made.push('monthly renewal emails (10 days before month-end)');
    if (renewalOwnerReady_() && renewalEffectiveEmail_() === RENEWAL_OWNER_EMAIL) ensureRenewalOwnerWorker_();
  }
  SpreadsheetApp.getUi().alert('Automation is on:\n- ' + made.join('\n- ') +
    (cfg.source === 'bridge' ? '\n\nThe PC bridge decides when emails go out (its scheduled tasks).' : ''));
}

function removeTriggers() {
  renewalRequireBound_();
  ScriptApp.getProjectTriggers().forEach(function (tr) { ScriptApp.deleteTrigger(tr); });
}

/** Emails the alert list if the PC bridge has gone quiet (PC off, asleep, sign-in expired). */
function watchdog() {
  renewalRequireBound_();
  var props = PropertiesService.getScriptProperties();
  var last = props.getProperty('LAST_BRIDGE_CONTACT');
  var hours = last ? (Date.now() - new Date(last).getTime()) / 3600000 : 999;
  if (hours < 26) { props.deleteProperty('WATCHDOG_ALERTED'); return; }
  if (props.getProperty('WATCHDOG_ALERTED') === new Date().toDateString()) return;
  var cfg = settings_();
  deliver_(cfg, alertTo_(cfg), 'AppFolio Assistant: the PC bridge has not checked in',
    '<p>The PC bridge last contacted this sheet <b>' + (last ? esc_(new Date(last).toString()) : 'never') + '</b>.</p>' +
    '<p>Until it is back, no reminders, reports or bills are processed. Check that the PC <b>' +
    esc_(props.getProperty('BRIDGE_HOST') || '') + '</b> is on and awake, then on it run ' +
    '<code>.\\scripts\\run_job.ps1 -Job health</code> and <code>.\\scripts\\connect_apps_script.ps1 -TestOnly</code>. ' +
    'If AppFolio\'s sign-in expired, run <code>.\\scripts\\refresh_appfolio_session.ps1</code>.</p>');
  props.setProperty('WATCHDOG_ALERTED', new Date().toDateString());
}

// ================================================================ leasing: data from the PC bridge

function handleLeasingSync_(p) {
  if (p.tenants) writeTable_(TAB.tenants, p.tenants);
  if (p.vacancies) writeTable_(TAB.vacancies, p.vacancies);
  if (p.applications) writeTable_(TAB.applications, p.applications);
  var today = p.today ? asDate_(p.today) : todayDate_();
  var changes = syncTrackerFromBridge_(p.leases || [], today);
  updateTracker_(today);
  try { changes = changes.concat(applyLeaseDetail_(today)); }
  catch (err) { changes.push('Month-to-month / owner update skipped: ' + (err && err.message || err)); }
  var run = p.run || {};
  var lines = changes.slice();
  var cfg = settings_();
  cfg.forceTest = !!run.test;
  if (run.reminders) lines = lines.concat(runReminders_(true, cfg, today));
  if (run.summary) { sendSummary_(cfg, today); lines.push('Leasing summary sent'); }
  var pending = (p.leases || []).filter(function (l) { return l.status === 'Out for signing'; }).length;
  return { result: pending + ' out for signing; ' + (run.reminders || run.summary ? 'emails processed' : 'sheet updated only'),
           lines: lines };
}

/** Make the tracker match AppFolio's live "Out for Signing" / "Ready to Countersign" lists. */
function syncTrackerFromBridge_(leases, today) {
  var cfg = settings_();
  var sheet = ensureTab_(TAB.tracker, TRACKER_HEADERS, 1);
  var rows = trackerRows_(sheet);
  var byDoc = {}, lines = [];
  rows.forEach(function (r, i) { if (r[C.docId]) byDoc[String(r[C.docId])] = i; });
  var live = {};
  leases.forEach(function (l) {
    var id = String(l.documentId || '');
    if (!id) return;
    live[id] = true;
    var i = byDoc[id];
    if (i === undefined) {
      // A row staff typed by hand for the same unit becomes this lease's row.
      for (var k = 0; k < rows.length; k++) {
        if (!rows[k][C.docId] && (rows[k][C.status] === 'Out for signing' || rows[k][C.status] === 'Renewal due' ||
            rows[k][C.status] === 'Month-to-month') &&
            normalize_(rows[k][C.unit]) === normalize_(l.unit)) { i = k; break; }
      }
    }
    if (i === undefined) {
      rows.push(blankTrackerRow_());
      i = rows.length - 1;
      lines.push(l.unit + ': added (' + l.status + ')');
    }
    var r = rows[i];
    if (r[C.status] !== 'Paused' && r[C.status] !== 'Cancelled') r[C.status] = l.status || 'Out for signing';
    if (r[C.verifiedAt] || r[C.verifiedLeaseId] || r[C.executionEvidence]) {
      r[C.notes] = appendNote_(r[C.notes], 'Execution verification reopened: AppFolio lists the document as pending again. Prior evidence: ' + String(r[C.executionEvidence] || 'not recorded'));
      r[C.verifiedLeaseId] = r[C.verifiedAt] = r[C.executionEvidence] = '';
    }
    r[C.unit] = r[C.unit] || l.unit;
    if (l.names) r[C.names] = l.names;
    if (l.emails) r[C.emails] = l.emails;
    r[C.signers] = l.signers || '';
    // The language is stored with the facts, so switching a row to Spanish also redrafts its text.
    var facts = l.facts && l.facts.known ? JSON.stringify(langOf_(r) === 'es' ? Object.assign({}, l.facts, { lang: 'es' }) : l.facts) : '';
    if (facts !== String(r[C.facts] || '')) {
      // Who still has to sign changed (or first sync): start a fresh text draft for them.
      r[C.facts] = facts;
      r[C.text] = facts ? templateText_(cfg, r[C.unit], l.facts, langOf_(r)) : '';
    }
    r[C.remind] = facts ? remindLabel_(l.facts) : '';
    if (l.sentOn) r[C.sent] = asDate_(l.sentOn);
    if (l.oldLeaseEnd && !r[C.oldEnd]) r[C.oldEnd] = asDate_(l.oldLeaseEnd);
    r[C.resent] = l.lastResentOn ? asDate_(l.lastResentOn) : r[C.resent];
    r[C.docId] = id;
    if (!r[C.count]) r[C.count] = 0;
  });
  rows.forEach(function (r) {
    if (!r[C.docId] || live[String(r[C.docId])]) return;
    if (r[C.status] === 'Out for signing' || r[C.status] === 'Ready to countersign' ||
        r[C.status] === 'Signed' || (r[C.status] === 'Fully executed' && !verifiedLeaseExecution_(r))) {
      r[C.status] = 'Needs execution review';
      r[C.notes] = appendNote_(r[C.notes], 'Not in AppFolio pending lists; verify all signatures or cancellation on this exact lease');
      lines.push(r[C.unit] + ': needs execution review (not in pending lists)');
    }
  });
  writeTrackerRows_(sheet, rows);
  return lines;
}

function applyLeaseStatusValidation_(sheet) {
  sheet.getRange(2, 1, sheet.getMaxRows() - 1, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(TRACKER_STATUSES, true).build());
}

function verifiedLeaseExecution_(r) {
  var id = String(r[C.docId] || '');
  return r[C.status] === 'Fully executed' && /^\d+$/.test(id) &&
    id === String(r[C.verifiedLeaseId] || '') && !!asDate_(r[C.verifiedAt]) &&
    !!String(r[C.executionEvidence] || '').trim();
}

/** Install a non-destructive view. Edit and review the original Lease Tracker, not this view. */
function setupLeaseWorkingList() {
  renewalRequireBound_();
  var ss = SpreadsheetApp.getActive();
  var tracker = ensureTab_(TAB.tracker, TRACKER_HEADERS, 1);
  var headers = tracker.getRange(1, 1, 1, TRACKER_HEADERS.length).getValues()[0];
  if (headers[12] !== TRACKER_HEADERS[12] || headers.slice(25).join('|') !== TRACKER_HEADERS.slice(25).join('|')) {
    throw new Error('Lease Tracker columns do not match the execution-review layout.');
  }
  var v = ss.getSheetByName(TAB.leaseWorking);
  var marker = 'Working view only. Edit and verify rows in Lease Tracker.';
  if (v && v.getLastRow() && String(v.getRange(1, 1).getValue()) !== marker) {
    throw new Error('Lease Working List already exists with other content; no view was overwritten.');
  }
  if (!v) v = ss.insertSheet(TAB.leaseWorking);
  applyLeaseStatusValidation_(tracker);
  v.getRange(1, 1).setValue(marker);
  var s = "'Lease Tracker'!";
  var verified = '(' + s + 'A2:A="Fully executed")*REGEXMATCH(TO_TEXT(' + s + 'M2:M),"^[0-9]+$")' +
    '*(TO_TEXT(' + s + 'M2:M)=TO_TEXT(' + s + 'Z2:Z))*ISNUMBER(' + s + 'AA2:AA)' +
    '*(LEN(TRIM(' + s + 'AB2:AB))>0)';
  if (v.getMaxRows() < tracker.getMaxRows() + 1) {
    v.insertRowsAfter(v.getMaxRows(), tracker.getMaxRows() + 1 - v.getMaxRows());
  }
  v.getRange(2, 1, 1, 25).setValues([headers.slice(0, 25)]).setFontWeight('bold');
  v.getRange(3, 1).setFormula('=ARRAYFORMULA(IFNA(FILTER(' + s + 'A2:Y,' +
    s + 'B2:B<>"",(' + verified + ')=0),"No open rows"))');
  v.setFrozenRows(2);
  v.hideColumns(C.facts + 1);
}

function recordLeaseExecution_(r, expectedId, evidence, verifiedAt) {
  if (!/^\d+$/.test(expectedId) || String(r[C.docId] || '') !== expectedId ||
      ['Needs execution review', 'Signed'].indexOf(r[C.status]) < 0) return false;
  evidence = String(evidence || '').trim();
  if (!/^https:\/\/(?:[a-z0-9-]+\.appfolio\.com\/lease_documents\/\d+(?:[?#].*)?|drive\.google\.com\/file\/d\/[a-z0-9_-]+\/view(?:[?#].*)?)$/i.test(evidence)) return false;
  if (/\.appfolio\.com\//i.test(evidence) &&
      String(evidence.match(/\/lease_documents\/(\d+)/i)[1]) !== expectedId) return false;
  r[C.status] = 'Fully executed';
  r[C.verifiedLeaseId] = expectedId;
  r[C.verifiedAt] = verifiedAt;
  r[C.executionEvidence] = evidence;
  return true;
}

/** Human review fallback: the current bridge does not expose final execution evidence. */
function verifySelectedLeaseExecution() {
  renewalRequireBound_();
  var sheet = SpreadsheetApp.getActiveSheet();
  var row = sheet && sheet.getActiveRange() && sheet.getActiveRange().getRow();
  if (!sheet || sheet.getName() !== TAB.tracker || !(row > 1)) throw new Error('Select a lease in Lease Tracker.');
  var ss = SpreadsheetApp.getActive();
  if (!ss.getSheetByName(TAB.leaseWorking)) throw new Error('Set up the Lease Working List first.');
  var initial = trackerRows_(sheet)[row - 2];
  var id = initial && String(initial[C.docId] || '');
  if (!id || ['Needs execution review', 'Signed'].indexOf(initial[C.status]) < 0) {
    throw new Error('Select an exact lease that needs execution review, not a pending or canceled lease.');
  }
  var ui = SpreadsheetApp.getUi();
  var response = ui.prompt('Verify executed lease #' + id, String(initial[C.unit]) +
    ': Proceed only after confirming every required tenant signature and the management countersignature on this exact lease. Paste the AppFolio document link or the Drive link to the fully executed PDF.',
    ui.ButtonSet.OK_CANCEL);
  if (response.getSelectedButton() !== ui.Button.OK) return;
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var rows = trackerRows_(sheet);
    var matches = rows.map(function (r, i) { return String(r[C.docId] || '') === id ? i : -1; })
      .filter(function (i) { return i >= 0; });
    if (matches.length !== 1 || !recordLeaseExecution_(rows[matches[0]], id, response.getResponseText(), new Date())) {
      throw new Error('Could not verify: check the lease ID, its current status and the evidence link.');
    }
    var verified = rows[matches[0]];
    var at = matches[0] + 2;
    sheet.getRange(at, C.verifiedLeaseId + 1, 1, 3).setValues([
      [verified[C.verifiedLeaseId], verified[C.verifiedAt], verified[C.executionEvidence]]
    ]);
    sheet.getRange(at, C.status + 1).setValue(verified[C.status]);
  } finally { lock.releaseLock(); }
}

function blankTrackerRow_() { var r = []; for (var i = 0; i < TRACKER_HEADERS.length; i++) r.push(''); r[C.count] = 0; return r; }
function appendNote_(note, text) { return note ? note + ' | ' + text : text; }

function trackerRows_(sheet) {
  sheet = sheet || SpreadsheetApp.getActive().getSheetByName(TAB.tracker);
  if (!sheet || sheet.getLastRow() < 2) return [];
  // An update can add columns; a renewal review may arrive before the next sync widens the tab.
  if (sheet.getMaxColumns() < TRACKER_HEADERS.length) sheet.insertColumnsAfter(sheet.getMaxColumns(), TRACKER_HEADERS.length - sheet.getMaxColumns());
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, TRACKER_HEADERS.length).getValues();
}

function writeTrackerRows_(sheet, rows) {
  if (rows.length) sheet.getRange(2, 1, rows.length, TRACKER_HEADERS.length).setValues(rows);
}

// ================================================================ month-to-month, owner and rent increases

/** The PC bridge sends AppFolio's Lease Expiration Detail (month-to-month included) once a day. */
function handleLeaseDetail_(p) {
  var table = p.leases || [];
  if (table.length < 21) throw new Error('Lease detail has only ' + Math.max(table.length - 1, 0) + ' rows - not saved');
  writeTable_(TAB.leases, table);
  var today = p.today ? asDate_(p.today) : todayDate_();
  var lines = applyLeaseDetail_(today);
  return { result: (table.length - 1) + ' leases; ' + lines.length + ' tracker changes', lines: lines };
}

function addMonths_(d, n) {
  var r = new Date(d.getFullYear(), d.getMonth() + n, d.getDate());
  if (r.getDate() !== d.getDate()) r.setDate(0); // Jan 31 + 1 month = Feb 28/29
  return r;
}

/**
 * Fills Owner and Last rent increase on every tracker row, adds a Month-to-month row for each
 * month-to-month tenant, keeps its Increase due date, and closes the row once AppFolio shows a new
 * lease or the tenant is gone. Month-to-month rows never get tenant reminder emails.
 */
function applyLeaseDetail_(today) {
  var detail = table_(TAB.leases);
  if (!detail.length) return [];
  var cfg = settings_();
  today = today || todayDate_();
  var sheet = ensureTab_(TAB.tracker, TRACKER_HEADERS, 1);
  var rows = trackerRows_(sheet);
  var lines = [];

  var byUnit = {};
  detail.forEach(function (d) {
    var u = normalize_(pick_(d, ['Unit']));
    if (u) (byUnit[u] = byUnit[u] || []).push(d);
  });
  var emailsByUnit = {};
  table_(TAB.tenants).forEach(function (t) {
    var u = normalize_(pick_(t, ['Unit', 'Property', 'Property Name', 'Address']));
    var e = String(pick_(t, ['Emails', 'Email', 'Email Address']) || '');
    if (u && e) emailsByUnit[u] = emailsByUnit[u] ? emailsByUnit[u] + ', ' + e : e;
  });
  var isMtm = function (d) { return /^y/i.test(String(pick_(d, ['Month-to-month']))); };
  var mtmOf = function (u) { return (byUnit[u] || []).filter(isMtm)[0] || null; };

  // 1. Owner and Last rent increase on every row; close Month-to-month rows that no longer are.
  rows.forEach(function (r) {
    var u = normalize_(r[C.unit]);
    var matches = byUnit[u] || [];
    var d = mtmOf(u) || matches[0];
    if (d) {
      var owner = pick_(d, ['Owner']);
      if (owner) r[C.owner] = owner;
      var inc = latest_([asDate_(r[C.lastIncrease]), asDate_(pick_(d, ['Last Rent Increase']))]);
      if (inc) r[C.lastIncrease] = inc;
    }
    if (r[C.status] !== 'Month-to-month') return;
    if (!matches.length) {
      r[C.status] = 'Signed'; r[C.signed] = today; r[C.increaseDue] = '';
      r[C.notes] = appendNote_(r[C.notes], 'Month-to-month ended: no longer in AppFolio\'s lease list (moved out?)');
      lines.push(r[C.unit] + ': month-to-month closed (not in AppFolio)');
    } else if (!mtmOf(u)) {
      r[C.status] = 'Signed'; r[C.signed] = today; r[C.increaseDue] = '';
      r[C.notes] = appendNote_(r[C.notes], 'Month-to-month ended: AppFolio shows a new lease');
      lines.push(r[C.unit] + ': month-to-month closed (new lease)');
    }
  });

  // 2. Add a row for each month-to-month tenant not already on the tracker.
  var busy = {};
  rows.forEach(function (r) {
    var u = normalize_(r[C.unit]);
    var st = r[C.status];
    if (st === 'Out for signing' || st === 'Ready to countersign' || st === 'Renewal due' ||
        st === 'Month-to-month' || st === 'Paused') busy[u] = true;
    // Staff who cancel a month-to-month row are not asked again for the same tenancy.
    if (st === 'Cancelled') {
      var d = mtmOf(u);
      var end = d && asDate_(pick_(d, ['Lease Expires']));
      var rowEnd = asDate_(r[C.oldEnd]);
      if (d && ((!end && !rowEnd) || (end && rowEnd && end.getTime() === rowEnd.getTime()))) busy[u] = true;
    }
  });
  Object.keys(byUnit).forEach(function (u) {
    var d = mtmOf(u);
    if (!d || busy[u]) return;
    busy[u] = true;
    var r = blankTrackerRow_();
    r[C.status] = 'Month-to-month';
    r[C.unit] = pick_(d, ['Unit']);
    r[C.names] = pick_(d, ['Tenant']);
    r[C.emails] = emailsByUnit[u] || '';
    r[C.oldEnd] = asDate_(pick_(d, ['Lease Expires'])) || '';
    r[C.owner] = pick_(d, ['Owner']);
    var inc = asDate_(pick_(d, ['Last Rent Increase']));
    if (inc) {
      r[C.lastIncrease] = inc;
      r[C.notes] = 'Added automatically: month-to-month';
    } else {
      var est = latest_([asDate_(pick_(d, ['Last Lease Renewal'])), asDate_(pick_(d, ['Move In']))]);
      if (est) r[C.lastIncrease] = est;
      r[C.notes] = 'Added automatically: month-to-month. No rent increase in AppFolio; Last rent increase is ' +
        (est ? 'the last renewal or move-in date' : 'unknown') + ' - type the real date if you know it';
    }
    rows.push(r);
    lines.push(r[C.unit] + ': added (month-to-month)');
  });

  // 3. Increase due = Last rent increase + 12 months (setting), on month-to-month rows only.
  rows.forEach(function (r) {
    if (r[C.status] !== 'Month-to-month') return;
    var last = asDate_(r[C.lastIncrease]);
    r[C.increaseDue] = last ? addMonths_(last, cfg.increaseMonths) : '';
  });

  writeTrackerRows_(sheet, rows);
  return lines;
}

// ================================================================ leasing: data without the PC bridge

function dailyRun() {
  renewalRequireBound_();
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return;
  try {
    var cfg = settings_();
    refreshData();
    updateTracker_();
    runReminders_(true, cfg);
    sendSummary_(cfg);
  } catch (err) {
    var c = settings_();
    deliver_(c, alertTo_(c), 'AppFolio Assistant: daily run failed',
      '<p>The daily run stopped with this error:</p><pre>' + esc_(err && err.stack || err) + '</pre>');
    throw err;
  } finally {
    lock.releaseLock();
  }
}

function refreshData() {
  renewalRequireBound_();
  var cfg = settings_();
  if (cfg.source === 'bridge') {
    try { SpreadsheetApp.getUi().alert('Data source is "bridge": the PC bridge fills these tabs. Nothing to refresh here.'); } catch (e) {}
    return [];
  }
  var loaded = [];
  ['tenants', 'vacancies', 'applications', 'delinquency'].forEach(function (kind) {
    var rows = cfg.source === 'api' ? fetchApi_(cfg, cfg.apiReports[kind]) : fetchEmailCsv_(cfg.searches[kind]);
    if (rows === null) return; // not configured / no email today: keep the last copy
    writeTable_(TAB[kind], rows);
    loaded.push(kind + ' (' + Math.max(rows.length - 1, 0) + ')');
  });
  Logger.log('Loaded: ' + loaded.join(', '));
  return loaded;
}

function fetchEmailCsv_(query) {
  if (!query) return null;
  var threads = GmailApp.search(query, 0, 5);
  for (var i = 0; i < threads.length; i++) {
    var messages = threads[i].getMessages();
    for (var m = messages.length - 1; m >= 0; m--) {
      var atts = messages[m].getAttachments();
      for (var a = 0; a < atts.length; a++) {
        if (/\.csv$/i.test(atts[a].getName())) return Utilities.parseCsv(atts[a].getDataAsString());
      }
    }
  }
  return null;
}

function promptApiKeys() {
  renewalRequireBound_();
  var ui = SpreadsheetApp.getUi();
  var id = ui.prompt('AppFolio Reports API Client ID').getResponseText().trim();
  var secret = ui.prompt('AppFolio Reports API Client Secret').getResponseText().trim();
  if (!id || !secret) return ui.alert('Nothing saved.');
  PropertiesService.getScriptProperties().setProperties({ APPFOLIO_CLIENT_ID: id, APPFOLIO_CLIENT_SECRET: secret });
  ui.alert('Saved in Script Properties (not visible in the sheet).');
}

function fetchApi_(cfg, report) {
  if (!report) return null;
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('APPFOLIO_CLIENT_ID'), secret = props.getProperty('APPFOLIO_CLIENT_SECRET');
  if (!id || !secret) throw new Error('API mode needs keys: AppFolio Tools > Without the PC bridge > Save AppFolio API keys.');
  var url = 'https://' + cfg.subdomain + '.appfolio.com/api/v1/reports/' + report + '.json';
  var auth = { Authorization: 'Basic ' + Utilities.base64Encode(id + ':' + secret) };
  var all = [];
  for (var page = 0; url && page < 50; page++) {
    var res = UrlFetchApp.fetch(url, { headers: auth, muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) throw new Error('AppFolio API ' + report + ' HTTP ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 200));
    var body = JSON.parse(res.getContentText());
    all = all.concat(Array.isArray(body) ? body : (body.results || []));
    url = body.next_page_url || null;
  }
  if (!all.length) return [[]];
  var headers = Object.keys(all[0]);
  return [headers].concat(all.map(function (r) { return headers.map(function (h) { return r[h] == null ? '' : r[h]; }); }));
}

function writeTable_(tabName, rows) {
  var ss = SpreadsheetApp.getActive();
  var sheet = ss.getSheetByName(tabName) || ss.insertSheet(tabName);
  sheet.clearContents();
  if (!rows || !rows.length || !rows[0].length) return;
  var width = rows[0].length;
  rows = rows.map(function (r) { r = r.slice(0, width); while (r.length < width) r.push(''); return r; });
  sheet.getRange(1, 1, rows.length, width).setValues(rows);
  sheet.getRange(1, 1, 1, width).setFontWeight('bold');
  sheet.setFrozenRows(1);
}

/** Read a tab as objects, tolerant of AppFolio's varying column titles. */
function table_(tabName) {
  var sheet = SpreadsheetApp.getActive().getSheetByName(tabName);
  if (!sheet || sheet.getLastRow() < 2) return [];
  var values = sheet.getDataRange().getValues();
  var headers = values[0].map(function (h) { return key_(h); });
  return values.slice(1).map(function (row) {
    var o = {}; headers.forEach(function (h, i) { o[h] = row[i]; }); return o;
  });
}

function key_(h) { return String(h).toLowerCase().replace(/[^a-z0-9]/g, ''); }

function pick_(obj, names) {
  for (var i = 0; i < names.length; i++) {
    var v = obj[key_(names[i])];
    if (v !== undefined && v !== '') return v;
  }
  return '';
}

// ================================================================ lease tracker rules

/** Close rows once AppFolio shows new lease dates; add renewals for leases ending soon. */
function updateTracker_(today) {
  var cfg = settings_();
  var sheet = ensureTab_(TAB.tracker, TRACKER_HEADERS, 1);
  var tenants = table_(TAB.tenants);
  var rows = trackerRows_(sheet);
  today = today || todayDate_();
  var byUnit = {};
  tenants.forEach(function (t) {
    var unit = normalize_(pick_(t, ['Unit', 'Property', 'Property Name', 'Address']));
    (byUnit[unit] = byUnit[unit] || []).push(t);
  });

  rows.forEach(function (r) {
    if (r[C.status] !== 'Out for signing' && r[C.status] !== 'Renewal due') return;
    // Dates are a heuristic only for hand-typed rows; never use them to verify document execution.
    if (r[C.docId] && r[C.status] === 'Out for signing') return;
    (byUnit[normalize_(r[C.unit])] || []).forEach(function (t) {
      var leaseFrom = asDate_(pick_(t, ['Lease From', 'Lease Start', 'LeaseFrom']));
      var leaseTo = asDate_(pick_(t, ['Lease To', 'Lease End', 'LeaseTo', 'Lease Expiration']));
      var newStart = asDate_(r[C.newStart]), oldEnd = asDate_(r[C.oldEnd]);
      var signed = (newStart && leaseFrom && leaseFrom.getTime() >= newStart.getTime()) ||
                   (oldEnd && leaseTo && leaseTo.getTime() > oldEnd.getTime());
      if (signed && r[C.status] !== 'Signed') {
        r[C.status] = 'Signed'; r[C.signed] = today;
        r[C.notes] = appendNote_(r[C.notes], 'Auto-closed: AppFolio shows new lease dates');
      }
    });
  });

  var tracked = {};
  rows.forEach(function (r) { if (r[C.status] !== 'Signed' && r[C.status] !== 'Cancelled' && !verifiedLeaseExecution_(r)) tracked[normalize_(r[C.unit])] = true; });
  var horizon = new Date(today.getTime() + cfg.expiringDays * 86400000);
  tenants.forEach(function (t) {
    var status = String(pick_(t, ['Status', 'Tenant Status'])).toLowerCase();
    if (status && status !== 'current') return;
    var leaseTo = asDate_(pick_(t, ['Lease To', 'Lease End', 'LeaseTo', 'Lease Expiration']));
    var unitRaw = pick_(t, ['Unit', 'Property', 'Property Name', 'Address']);
    if (!leaseTo || leaseTo < today || leaseTo > horizon || tracked[normalize_(unitRaw)]) return;
    tracked[normalize_(unitRaw)] = true;
    var r = blankTrackerRow_();
    r[C.status] = 'Renewal due'; r[C.unit] = unitRaw;
    r[C.names] = pick_(t, ['Tenant', 'Name', 'Tenant Name']);
    r[C.emails] = pick_(t, ['Emails', 'Email', 'Email Address']);
    r[C.oldEnd] = leaseTo; r[C.notes] = 'Added automatically: lease ends soon';
    rows.push(r);
  });
  writeTrackerRows_(sheet, rows);
}

// ================================================================ reminders

function previewReminders() {
  renewalRequireBound_();
  var lines = runReminders_(false, settings_());
  SpreadsheetApp.getUi().alert(lines.join('\n') || 'Nothing is out for signing.');
  return lines;
}

function sendDueReminders() {
  renewalRequireBound_(); return runReminders_(true, settings_()); }

/**
 * Sends YOU the reminder the selected Lease Tracker row would get today, written the same way
 * (Gemini or standard). Nothing goes to the tenant and the reminder count does not change.
 */
function sampleReminder() {
  renewalRequireBound_();
  var ui = SpreadsheetApp.getUi();
  var sheet = SpreadsheetApp.getActiveSheet();
  if (sheet.getName() !== TAB.tracker || sheet.getActiveRange().getRow() < 2) {
    ui.alert('Click a row in the Lease Tracker first.'); return;
  }
  var cfg = settings_();
  var rowIndex = sheet.getActiveRange().getRow();
  var r = sheet.getRange(rowIndex, 1, 1, TRACKER_HEADERS.length).getValues()[0];
  var today = todayDate_();
  var d = decideReminder_(r, cfg, today);
  var facts = factsOf_(r);
  var to = cfg.testEmail || Session.getActiveUser().getEmail() || alertTo_(cfg)[0];
  var recipients = d.emails || (facts ? unsignedEmails_(facts) : splitEmails_(r[C.emails]));
  if (!recipients.length) { ui.alert('No email to remind for this row: ' + d.reason); return; }
  var msg = buildReminder_(cfg, r, { number: d.number || Number(r[C.count] || 0) + 1, emails: recipients, facts: facts }, today);
  var note = '<p style="background:#e7f0fd;padding:8px;font-family:Arial,sans-serif">SAMPLE - this would go to: ' +
    esc_(recipients.join(', ')) + (cfg.staff.length ? ' (CC ' + esc_(cfg.staff.join(', ')) + ')' : '') +
    '<br>Today: ' + esc_(d.send ? 'reminder #' + d.number + ' is due' : 'not sent today (' + d.reason + ')') +
    '<br>Wording: ' + esc_(msg.by) + (msg.sms ? '<br>Text to send: ' + esc_(msg.sms) : '') + '</p>';
  var options = { htmlBody: note + msg.html, name: cfg.company || 'AppFolio Assistant' };
  if (cfg.replyTo) options.replyTo = cfg.replyTo;
  GmailApp.sendEmail(to, '[SAMPLE] ' + reminderSubject_(cfg, r),
    'This message is best viewed in an HTML email client.', options);
  ui.alert('Sample sent to ' + to + '.');
}

/**
 * Same rules, in the same order, as the PC bridge's own reminder logic:
 * not out for signing > max reached > no email > stale > too soon > contacted recently > due.
 */
function decideReminder_(r, cfg, today) {
  if (r[C.status] !== 'Out for signing') return { send: false, reason: 'status ' + r[C.status] };
  var facts = factsOf_(r);
  // When we know who has signed, only the people who haven't are emailed.
  var emails = facts ? unsignedEmails_(facts) : splitEmails_(r[C.emails]);
  var sentOn = asDate_(r[C.sent]);
  var count = Number(r[C.count] || 0);
  if (facts && facts.issue) return { send: false, reason: facts.issue };
  if (count >= cfg.max) return { send: false, reason: 'max reminders reached - call the tenant' };
  if (!emails.length) {
    return { send: false, reason: facts ? 'no email for ' + joinNames_(facts.toSign.map(function (t) { return t.first; })) +
      ' - text or call' : 'no tenant email' };
  }
  if (!sentOn) return { send: false, reason: 'fill in "Lease sent on"' };
  var age = days_(sentOn, today);
  if (cfg.stale && count === 0 && age > cfg.stale) return { send: false, reason: 'stale (' + age + ' days) - confirm or cancel in AppFolio' };
  if (age < cfg.firstAfter) return { send: false, reason: 'sent too recently' };
  var last = latest_([asDate_(r[C.last]), asDate_(r[C.resent])]);
  if (last && days_(last, today) < cfg.every) {
    var ago = days_(last, today);
    return { send: false, reason: ago === 0 ? 'reminded today' : 'contacted ' + ago + (ago === 1 ? ' day ago' : ' days ago') };
  }
  return { send: true, reason: 'due', number: count + 1, emails: emails, facts: facts };
}

function runReminders_(send, cfg, today) {
  var sheet = SpreadsheetApp.getActive().getSheetByName(TAB.tracker);
  if (!sheet || sheet.getLastRow() < 2) return [];
  var rows = trackerRows_(sheet);
  today = today || todayDate_();
  var allowed = send && (cfg.sendTenant || cfg.testEmail || cfg.forceTest);
  var lines = [];
  rows.forEach(function (r, i) {
    if (r[C.status] !== 'Out for signing') return;
    var d = decideReminder_(r, cfg, today);
    if (!d.send) { lines.push(r[C.unit] + ': skip (' + d.reason + ')'); return; }
    lines.push(r[C.unit] + ': ' + (allowed ? 'SENDING' : 'would send') + ' reminder #' + d.number + ' to ' + d.emails.join(', '));
    if (!allowed) return;
    try {
      var msg = buildReminder_(cfg, r, d, today);
      deliver_(cfg, d.emails, reminderSubject_(cfg, r), msg.html, cfg.staff);
      rows[i][C.count] = d.number; rows[i][C.last] = today;
      if (msg.sms) rows[i][C.text] = msg.sms;
      log_([new Date(), r[C.unit], d.emails.join(', '), d.number, isTest_(cfg) ? 'sent (TEST)' : 'sent',
            'Wording: ' + msg.by + (msg.sms ? ' | Text: ' + msg.sms : '')]);
    } catch (err) {
      log_([new Date(), r[C.unit], d.emails.join(', '), d.number, 'FAILED', String(err)]);
    }
  });
  // Test sends do not advance the real reminder count.
  if (allowed && !isTest_(cfg)) writeTrackerRows_(sheet, rows);
  return lines;
}

// ---------------------------------------------------------------- reminder wording

function factsOf_(r) {
  try {
    var f = r[C.facts] ? JSON.parse(r[C.facts]) : null;
    return f && f.known ? f : null;
  } catch (e) { return null; }
}

function unsignedEmails_(facts) {
  var out = [];
  facts.toSign.forEach(function (t) {
    (t.emails || []).forEach(function (e) { if (out.indexOf(e) < 0) out.push(e); });
  });
  return out;
}

function portalOff_(facts) {
  return !!facts && facts.toSign.some(function (t) { return /^no/i.test(t.portal || ''); });
}

/** What staff read in "Reminders go to": who still has to sign, their email and the number to text. */
function remindLabel_(facts) {
  if (facts.issue) return 'CHECK IN APPFOLIO: ' + facts.issue;
  if (!facts.toSign.length) return 'Everyone has signed';
  return facts.toSign.map(function (t) {
    return t.first + ': ' + ((t.emails || []).join(', ') || 'no email') + (t.phone ? ' | text ' + t.phone : '') +
      (/^no/i.test(t.portal || '') ? ' | portal not activated' : '');
  }).join('\n');
}

function joinNames_(names, lang) {
  names = (names || []).filter(String);
  return names.length <= 1 ? (names[0] || '') :
    names.slice(0, -1).join(', ') + (lang === 'es' ? ' y ' : ' and ') + names[names.length - 1];
}

function signOff_(cfg) { return (cfg.signedBy ? cfg.signedBy + ', ' : '') + (cfg.company || ''); }

/** 'es' when the row's Language is Spanish; otherwise 'en'. */
function langOf_(r) { return /^(span|esp)/i.test(String((r && r[C.lang]) || '')) ? 'es' : 'en'; }

function reminderSubject_(cfg, r) {
  return (langOf_(r) === 'es' ? cfg.reminderSubjectEs : cfg.reminderSubject).replace('{unit}', r[C.unit]);
}

/** Fixed wording around the message (email layout and the standard text), in each language. */
var WORDS_ = {
  en: {
    banner: 'Your lease is ready for your signature', status: 'Signing status', signed: '&#10003; Signed',
    waiting: 'Waiting for your signature', howTo: 'How to sign', button: 'Open my resident portal', thanks: 'Thank you,',
    footer: 'Questions or trouble signing? Just reply to this email.', leaseFor: 'Lease for ',
    stepsOff: ['Open the email from AppFolio inviting you to your resident portal, and activate your account.',
               'Sign in. A yellow notice on the home page says a document needs your signature.',
               'Open it, review the lease and sign. That\'s it.'],
    stepsOn: ['Sign in to your resident portal with the button below.',
              'A yellow notice on the home page says a document needs your signature.',
              'Open it, review the lease and sign. That\'s it.']
  },
  es: {
    banner: 'Su contrato está listo para firmar', status: 'Estado de las firmas', signed: '&#10003; Firmó',
    waiting: 'Falta su firma', howTo: 'Cómo firmar', button: 'Abrir mi portal de residente', thanks: 'Gracias,',
    footer: '¿Preguntas o problemas para firmar? Solo responda a este correo.', leaseFor: 'Contrato de ',
    stepsOff: ['Abra el correo de AppFolio que lo invita a su portal de residente y active su cuenta.',
               'Inicie sesión. Un aviso amarillo en la página principal dice que un documento necesita su firma.',
               'Ábralo, revise el contrato y fírmelo. Eso es todo.'],
    stepsOn: ['Entre a su portal de residente con el botón de abajo.',
              'Un aviso amarillo en la página principal dice que un documento necesita su firma.',
              'Ábralo, revise el contrato y fírmelo. Eso es todo.']
  }
};

/** The standard text message, in the style staff already use. */
function templateText_(cfg, unit, facts, lang) {
  if (!facts || facts.issue || !facts.toSign.length) return '';
  var who = joinNames_(facts.toSign.map(function (t) { return t.first; }), lang);
  var signed = joinNames_(facts.signed, lang);
  if (lang === 'es') {
    return 'Hola ' + who + ', por favor firme su parte del contrato de ' + unit + '.' +
      (signed ? ' ' + signed + (facts.signed.length > 1 ? ' ya firmaron.' : ' ya firmó.') : '') +
      (portalOff_(facts)
        ? ' Primero active su portal en línea desde la invitación de AppFolio y luego verá el contrato para firmar en la página principal.'
        : ' Entre a su portal en línea y verá un aviso de que hay un documento para firmar.') +
      ' ¡Gracias! - ' + signOff_(cfg);
  }
  return 'Hi ' + who + ', please sign your part of the lease for ' + unit + '.' +
    (signed ? ' ' + signed + (facts.signed.length > 1 ? ' have' : ' has') + ' already signed.' : '') +
    (portalOff_(facts)
      ? ' First activate your online portal from the AppFolio invite, then you\'ll see the lease to sign on the home page.'
      : ' Open your online portal and you\'ll see a notice that a document needs to be signed.') +
    ' Thank you! - ' + signOff_(cfg);
}

function templateParagraphs_(cfg, r, facts) {
  var lang = langOf_(r);
  var who = facts ? joinNames_(facts.toSign.map(function (t) { return t.first; }), lang)
                  : (String(r[C.names]).split(/[,&\n]/)[0] || (lang === 'es' ? '' : 'there'));
  var signed = facts ? joinNames_(facts.signed, lang) : '';
  var many = facts && facts.signed.length > 1;
  if (lang === 'es') {
    var es = ['Hola' + (who ? ' ' + who : '') + ',',
      'Su contrato de arrendamiento para ' + r[C.unit] + ' está listo y esperando su firma electrónica' +
        (r[C.sent] ? ' (enviado el ' + Utilities.formatDate(asDate_(r[C.sent]), Session.getScriptTimeZone(), 'd/M/yyyy') + ')' : '') + '.'];
    if (signed) es.push(signed + (many ? ' ya firmaron' : ' ya firmó') + ', así que solo falta su parte.');
    else if (!facts) es.push('Todas las personas en el contrato deben firmar. Si usted ya firmó, gracias; estamos esperando a los demás.');
    es.push('Solo toma unos minutos. Si algo le impide firmar, responda a este correo y le ayudamos.');
    return es;
  }
  var paras = ['Hi ' + who + ',',
    'Your lease for ' + r[C.unit] + ' is ready and waiting for your electronic signature' +
      (r[C.sent] ? ' (sent ' + fmt_(r[C.sent]) + ')' : '') + '.'];
  if (signed) paras.push(signed + (many ? ' have' : ' has') + ' already signed, so we only need your part to finish.');
  else if (!facts) paras.push('Every person on the lease needs to sign. If you already did, thank you - we are waiting on the other signers.');
  paras.push('It only takes a few minutes. If anything is holding you up, just reply to this email and we will help.');
  return paras;
}

/**
 * The tenant reminder email: a 600px card built from tables with inline styles, so Gmail, Outlook and
 * phone mail apps all show it the same way. paras is the message (Gemini's or the standard wording);
 * the signing status, the steps and the button come from the facts, never from the AI.
 */
function reminderEmailHtml_(cfg, paras, r, facts) {
  var navy = '#1f3864', ink = '#1f2933', muted = '#5f6b7a', line = '#e3e8ef', font = 'Arial,Helvetica,sans-serif';
  var td = function (style, html) { return '<tr><td style="' + style + '">' + html + '</td></tr>'; };
  var unit = r ? String(r[C.unit] || '') : '';
  var W = WORDS_[langOf_(r)];

  var status = '';
  if (facts && (facts.toSign.length || facts.signed.length)) {
    var rows = facts.signed.map(function (n) {
      return '<tr><td style="padding:6px 0;font:14px ' + font + ';color:' + ink + '">' + esc_(n) + '</td>' +
        '<td align="right" style="padding:6px 0;font:bold 13px ' + font + ';color:#2f7d32">' + W.signed + '</td></tr>';
    }).concat(facts.toSign.map(function (t) {
      return '<tr><td style="padding:6px 0;font:bold 14px ' + font + ';color:' + ink + '">' + esc_(t.first) + '</td>' +
        '<td align="right" style="padding:6px 0;font:bold 13px ' + font + ';color:#b45309">' + esc_(W.waiting) + '</td></tr>';
    }));
    status = td('padding:4px 32px 8px',
      '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border:1px solid ' + line +
      ';border-radius:8px;background:#f8fafc"><tr><td style="padding:12px 16px">' +
      '<div style="font:bold 11px ' + font + ';letter-spacing:.06em;text-transform:uppercase;color:' + muted + ';padding-bottom:4px">' +
      esc_(W.status) + (unit ? ' &middot; ' + esc_(unit) : '') + '</div>' +
      '<table role="presentation" width="100%" cellpadding="0" cellspacing="0">' + rows.join('') + '</table></td></tr></table>');
  }

  var steps = portalOff_(facts) ? W.stepsOff : W.stepsOn;
  var stepRows = steps.map(function (text, i) {
    return '<tr><td width="34" valign="top" style="padding:6px 0"><div style="width:24px;height:24px;line-height:24px;border-radius:12px;' +
      'background:' + navy + ';color:#fff;text-align:center;font:bold 12px ' + font + '">' + (i + 1) + '</div></td>' +
      '<td style="padding:8px 0 6px;font:14px/1.5 ' + font + ';color:' + ink + '">' + esc_(text) + '</td></tr>';
  }).join('');

  var button = cfg.portal ? td('padding:8px 32px 24px',
    '<table role="presentation" cellpadding="0" cellspacing="0"><tr><td bgcolor="' + navy + '" style="border-radius:6px">' +
    '<a href="' + esc_(cfg.portal) + '" style="display:inline-block;padding:13px 28px;font:bold 15px ' + font +
    ';color:#ffffff;text-decoration:none;border-radius:6px">' + esc_(W.button) + '</a></td></tr></table>') : '';

  return '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" bgcolor="#eef1f5" style="background:#eef1f5">' +
    '<tr><td align="center" style="padding:24px 12px">' +
    '<table role="presentation" width="600" cellpadding="0" cellspacing="0" style="width:100%;max-width:600px;background:#ffffff;' +
    'border-radius:10px;overflow:hidden;border:1px solid ' + line + '">' +
    td('background:' + navy + ';padding:22px 32px',
      '<div style="font:bold 20px ' + font + ';color:#ffffff">' + esc_(cfg.company || 'Your lease') + '</div>' +
      '<div style="font:14px ' + font + ';color:#c9d3e6;padding-top:4px">' + esc_(W.banner) + '</div>') +
    td('padding:26px 32px 8px;font:15px/1.6 ' + font + ';color:' + ink,
      paras.map(function (p, i) { return '<p style="margin:0 0 14px' + (i === 0 ? ';font-weight:bold' : '') + '">' + esc_(p) + '</p>'; }).join('')) +
    status +
    td('padding:12px 32px 4px',
      '<div style="font:bold 11px ' + font + ';letter-spacing:.06em;text-transform:uppercase;color:' + muted + '">' + esc_(W.howTo) + '</div>' +
      '<table role="presentation" width="100%" cellpadding="0" cellspacing="0">' + stepRows + '</table>') +
    button +
    td('padding:0 32px 26px;font:15px/1.6 ' + font + ';color:' + ink,
      esc_(W.thanks) + '<br><b>' + esc_(cfg.signedBy || cfg.company || '') + '</b>' + (cfg.signedBy && cfg.company ? '<br>' + esc_(cfg.company) : '')) +
    td('background:#f8fafc;border-top:1px solid ' + line + ';padding:14px 32px;font:12px/1.5 ' + font + ';color:' + muted,
      esc_(W.footer) + (unit ? '<br>' + esc_(W.leaseFor) + esc_(unit) : '')) +
    '</table></td></tr></table>';
}

/**
 * The reminder email and text for one lease. Gemini writes them when AI wording is on and a key is
 * saved; otherwise, or if its answer fails the checks in aiReminder_, the standard wording is used.
 */
function buildReminder_(cfg, r, d, today) {
  var facts = d.facts;
  var fallback = { html: reminderEmailHtml_(cfg, templateParagraphs_(cfg, r, facts), r, facts),
                   sms: facts ? templateText_(cfg, r[C.unit], facts, langOf_(r)) : '', by: 'standard' };
  if (!cfg.ai) return fallback;
  var key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!key) { fallback.by = 'standard (no Gemini key saved)'; return fallback; }
  if (aiDown_) { fallback.by = 'standard (Gemini unavailable this run: ' + aiDown_ + ')'; return fallback; }
  if (Date.now() - RUN_STARTED_ > AI_BUDGET_MS_) { fallback.by = 'standard (out of time for Gemini this run)'; return fallback; }
  try {
    var ai = aiReminder_(cfg, key, r, d, today);
    return { html: reminderEmailHtml_(cfg, ai.paragraphs, r, facts), sms: ai.sms, by: 'Gemini (' + ai.model + ')' };
  } catch (err) {
    var why = String(err.message || err).split(key).join('...').replace(/key=[^&\s)]+/g, 'key=...');
    // Overloaded, hung, or the key was refused: the next lease would fail the same way, so stop asking this run.
    if (err.unavailable || /timeout|timed out|HTTP 40[13]\b/i.test(why)) aiDown_ = why.slice(0, 80);
    fallback.by = 'standard (Gemini failed: ' + why.slice(0, 160) + ')';
    return fallback;
  }
}

function aiReminder_(cfg, key, r, d, today) {
  var facts = d.facts;
  var toSign = facts ? facts.toSign.map(function (t) { return t.first; }) : [String(r[C.names]).split(/[,&\n]/)[0].trim()];
  var sentOn = asDate_(r[C.sent]), lastOn = asDate_(r[C.last]);
  var spanish = langOf_(r) === 'es';
  var waited = sentOn ? days_(sentOn, today) : null;
  var brief = {
    company: cfg.company, signed_by: cfg.signedBy || '', property: String(r[C.unit]),
    language: spanish ? 'Spanish' : 'English',
    still_to_sign: toSign,
    already_signed: signedDetail_(r, facts, today),
    lease_sent_how_long_ago: waited === null ? 'unknown' : howLong_(waited),
    days_waiting: waited === null ? '' : waited,
    reminders_already_sent: Math.max(0, d.number - 1),
    days_since_last_reminder: lastOn ? days_(lastOn, today) : 'none sent yet',
    reminder_number: d.number, max_reminders: cfg.max,
    tone: toneFor_(d.number, cfg.max),
    portal_activated: facts ? !portalOff_(facts) : 'unknown'
  };
  var prompt = [
    'You write lease-signing reminders for a property manager, as if she typed them herself to this tenant.',
    'Her voice: short, warm and plain, first names, no corporate phrases. Examples of her own texts ' +
      '(match the tone, do NOT copy them):',
    '"Hi, please sign your part of the lease. Edith has already signed her part."',
    '"Hi, I see you were able to activate your online account. Thank you! Now go to the homepage of your portal and you will see a yellow notification that a document needs to be signed."',
    '"Do you need help signing the lease?"',
    '',
    'This tenant\'s real situation (use only these facts; never invent amounts, deadlines, fees or consequences):',
    JSON.stringify(brief),
    '',
    'Make it about THIS situation, so it does not read like a form letter:',
    '- Do not open with "please sign your part". Open with the situation: how long it has been waiting ' +
      '(say it naturally, e.g. "a few weeks now", "since the spring"), a check-in, or a question.',
    '- If someone in already_signed signed a while ago, say so naturally (you may use the month name they signed; never write numeric dates).',
    '- Follow the tone field: "first nudge" = light and friendly; "follow-up" = ask if anything is holding them up and offer help; ' +
      '"firm" = clearly say the lease still needs their signature and ask them to sign this week or reply; ' +
      '"last reminder" = say this is the last email reminder and that you will call them. Never threatening, no legal language.',
    '- If reminders_already_sent is more than 0, acknowledge you have reached out before.',
    '- Address only the people in still_to_sign, by first name.',
    '- The email already shows step-by-step signing instructions and a button below your text, so do not list the steps. ' +
      'If portal_activated is false, say in one sentence that activating the portal comes first.',
    '- The text message has no steps under it: there, say briefly how to sign (portal home page, or activate the portal first if portal_activated is false).',
    spanish
      ? '- Write BOTH the email and the text in Spanish (Latin American, using "usted"). The greeting is "Hola <name>,".'
      : '- Write in English.',
    '- No links, no numeric dates, no money amounts. Do not add a sign-off to the email; it is added automatically.',
    'Return JSON: {"email_paragraphs": [2 to 4 short paragraphs; the first is just the greeting, e.g. "' + (spanish ? 'Hola Ana,' : 'Hi Ana,') + '"], ' +
      '"sms": "one text message under 300 characters that ends with - ' + signOff_(cfg) + '"}'
  ].join('\n');
  var request = {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'x-goog-api-key': key },   // never in the URL: errors quote the URL
    payload: JSON.stringify({ contents: [{ parts: [{ text: prompt }] }],
                              generationConfig: { responseMimeType: 'application/json', temperature: 1.0 } })
  };
  // Google answers 503/429/500 when a model is overloaded (gemini-3.8-flash does this constantly for many
  // free-tier keys, Nov 2026). Wait and retry, then try the fallback model before giving up.
  var models = [cfg.aiModel];
  if (AI_FALLBACK_MODEL !== cfg.aiModel) models.push(AI_FALLBACK_MODEL);
  var busy = [429, 500, 503], res, model, failures = [];
  for (var m = 0; m < models.length; m++) {
    model = models[m];
    var url = 'https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(model) + ':generateContent';
    var waits = m === 0 ? [2000, 4000] : [2000];
    for (var attempt = 0; ; attempt++) {
      res = UrlFetchApp.fetch(url, request);
      var code = res.getResponseCode();
      if (code === 200 || attempt >= waits.length || busy.indexOf(code) < 0) break;
      Utilities.sleep(waits[attempt]);
    }
    if (res.getResponseCode() === 200) break;
    var why = '';
    try { why = String((JSON.parse(res.getContentText()).error || {}).message || ''); } catch (e) {}
    failures.push(model + ' HTTP ' + res.getResponseCode() + (why ? ' ' + why.replace(/key=[^&\s]+/g, 'key=...').slice(0, 100) : ''));
    if (busy.indexOf(res.getResponseCode()) < 0) break;   // a real error (bad key, bad model): don't try another
  }
  if (res.getResponseCode() !== 200) {
    var err = new Error(failures.join('; '));
    err.unavailable = busy.indexOf(res.getResponseCode()) >= 0;
    throw err;
  }
  var body = JSON.parse(res.getContentText());
  var out = JSON.parse(body.candidates[0].content.parts[0].text);
  var paras = (out.email_paragraphs || []).map(function (p) { return String(p).trim(); }).filter(String);
  var sms = String(out.sms || '').trim();
  // Checks before anything reaches a tenant: sensible size, no links, money or dates, and it greets the right people.
  var bad = /https?:|www\.|\$|\b\d{1,2}\/\d{1,2}(\/\d{2,4})?\b/i;
  if (paras.length < 2 || paras.length > 5 || paras.some(function (p) { return p.length > 700 || bad.test(p); })) {
    throw new Error('email did not pass checks');
  }
  if (!sms || sms.length > 400 || bad.test(sms)) throw new Error('text did not pass checks');
  // Every first name must appear. "Mark & Laurie" counts as Mark and Laurie, so "Hi Mark and Laurie" passes.
  var greeting = (paras[0] + ' ' + sms).toLowerCase();
  var names = [];
  toSign.forEach(function (n) {
    String(n || '').split(/\s*(?:&|,|\band\b|\by\b)\s*/i).forEach(function (part) { if (part.trim()) names.push(part.trim().toLowerCase()); });
  });
  if (!names.every(function (n) { return greeting.indexOf(n) >= 0; })) {
    throw new Error('did not address ' + toSign.join(' & '));
  }
  return { paragraphs: paras, sms: sms, model: model };
}

/** "about 3 weeks", "about 8 months": how long, in words Gemini can use without writing a date. */
function howLong_(days) {
  if (days < 2) return 'a day';
  if (days < 14) return days + ' days';
  if (days < 60) return 'about ' + Math.round(days / 7) + ' weeks';
  return 'about ' + Math.round(days / 30.4) + ' months';
}

/** How firm the reminder should be, from how many have gone out. */
function toneFor_(number, max) {
  if (number >= max) return 'last reminder';
  if (number <= 1) return 'first nudge';
  if (number <= 3) return 'follow-up';
  return 'firm';
}

/**
 * Who already signed and when, from "Signature status" ('Peter MacDonald III: signed 03/31/2026 · ...').
 * Gemini gets the month name and how long ago, never the numeric date.
 */
function signedDetail_(r, facts, today) {
  if (!facts || !facts.signed.length) return [];
  var months = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
  var when = {};
  String(r[C.signers] || '').split(/\s*·\s*/).forEach(function (part) {
    var m = part.match(/^(.+?):\s*signed (\d{1,2})\/(\d{1,2})\/(\d{4})/);
    if (m) when[m[1].trim().split(/\s+/)[0].toLowerCase()] = new Date(Number(m[4]), Number(m[2]) - 1, Number(m[3]));
  });
  return facts.signed.map(function (first) {
    var at = when[String(first).split(/\s+/)[0].toLowerCase()];
    return at ? { name: first, signed_in: months[at.getMonth()], how_long_ago: howLong_(Math.max(0, days_(at, today))) }
              : { name: first };
  });
}

// ================================================================ leasing summary

function sendSummary() {
  renewalRequireBound_(); sendSummary_(settings_()); }

function sendSummary_(cfg, today) {
  var rows = trackerRows_();
  today = today || todayDate_();
  var out = rows.filter(function (r) { return r[C.status] === 'Out for signing'; });
  var counter = rows.filter(function (r) { return r[C.status] === 'Ready to countersign'; });
  var due = rows.filter(function (r) { return r[C.status] === 'Renewal due'; });
  var signedRecently = rows.filter(function (r) {
    if (!verifiedLeaseExecution_(r)) return false;
    var age = days_(asDate_(r[C.verifiedAt]), today);
    return age >= 0 && age <= 7;
  });
  var needsExecutionReview = rows.filter(function (r) { return r[C.status] === 'Needs execution review'; });
  var increaseSoon = new Date(today.getTime() + cfg.increaseAhead * 86400000);
  var increases = rows.filter(function (r) {
    var due = asDate_(r[C.increaseDue]);
    return r[C.status] === 'Month-to-month' && due && due <= increaseSoon;
  }).sort(function (a, b) { return asDate_(a[C.increaseDue]) - asDate_(b[C.increaseDue]); });
  var vac = table_(TAB.vacancies);
  var apps = table_(TAB.applications);
  var delinquent = table_(TAB.delinquency).filter(function (d) {
    return money_(pick_(d, ['Total Balance', 'Amount Receivable', 'Balance', 'Total', 'Amount Owed', 'Past Due'])) > cfg.delinquencyMin;
  });
  var html = header_('Leasing summary', cfg, today) +
    kpis_([['Waiting for signature', out.length], ['To countersign', counter.length], ['Renewals to start', due.length],
           ['Execution verified this week', signedRecently.length], ['Rent increases due', increases.length],
           ['Vacant units', vac.length], ['Over $' + cfg.delinquencyMin, delinquent.length]]) +
    section_('Waiting for tenant signature', ['Unit', 'Tenants', 'Sent', 'Days', 'Reminders', 'Next step'], out.map(function (r) {
      var age = r[C.sent] ? days_(asDate_(r[C.sent]), today) : '';
      var d = decideReminder_(r, cfg, today);
      var flag = age !== '' && cfg.stale && age > cfg.stale && !Number(r[C.count]) ? ' <b style="color:#854f0b">STALE - confirm or cancel</b>'
        : ((age !== '' && age >= cfg.escalate) || Number(r[C.count]) >= cfg.max ? ' <b style="color:#b42318">OVERDUE</b>' : '');
      return [esc_(r[C.unit]) + flag, esc_(r[C.signers] || r[C.names]), esc_(fmt_(r[C.sent])), esc_(age), esc_(r[C.count] || 0),
              esc_(d.send ? 'reminder #' + d.number + ' due' : d.reason)];
    }), true) +
    section_('Waiting for your countersignature', ['Unit', 'Tenants'], counter.map(function (r) { return [r[C.unit], r[C.names]]; })) +
    section_('Renewals to start (lease ending within ' + cfg.expiringDays + ' days)', ['Unit', 'Tenants', 'Lease ends'],
      due.map(function (r) { return [r[C.unit], r[C.names], fmt_(r[C.oldEnd])]; })) +
    section_('Month-to-month: rent increase due within ' + cfg.increaseAhead + ' days', ['Unit', 'Tenants', 'Owner', 'Last increase', 'Increase due'],
      increases.map(function (r) {
        var due = asDate_(r[C.increaseDue]);
        return [esc_(r[C.unit]), esc_(r[C.names]), esc_(r[C.owner]), esc_(fmt_(r[C.lastIncrease])),
                esc_(fmt_(due)) + (due <= today ? ' <b style="color:#b42318">INCREASE DUE</b>' : '')];
      }), true) +
    section_('Needs execution review', ['Unit', 'AppFolio lease ID'], needsExecutionReview.map(function (r) { return [r[C.unit], String(r[C.docId])]; })) +
    section_('Execution verified in the last 7 days', ['Unit', 'Tenants', 'Verified on'], signedRecently.map(function (r) { return [r[C.unit], r[C.names], fmt_(r[C.verifiedAt])]; })) +
    section_('Vacant units', ['Unit', 'Days vacant', 'Rent ready', 'Advertised rent'], vac.slice(0, 40).map(function (v) {
      return [pick_(v, ['Unit', 'Address', 'Property']), pick_(v, ['Days Vacant']), pick_(v, ['Rent Ready']), pick_(v, ['Advertised Rent', 'Rent'])];
    })) +
    section_('Open rental applications', ['Applicant', 'Unit', 'Received', 'Status'], apps.slice(0, 25).map(function (a) {
      return [pick_(a, ['Applicant', 'Applicants', 'Name']), pick_(a, ['Unit', 'Unit Name', 'Property']), fmt_(pick_(a, ['Received', 'Received On'])), pick_(a, ['Status'])];
    })) +
    section_('Balances over $' + cfg.delinquencyMin, ['Tenant', 'Unit', 'Balance'], delinquent.slice(0, 60).map(function (d) {
      return [pick_(d, ['Tenant', 'Name']), pick_(d, ['Unit', 'Property']), usd_(money_(pick_(d, ['Total Balance', 'Amount Receivable', 'Balance', 'Total', 'Amount Owed', 'Past Due'])))];
    })) + footer_('Leasing summary') + '</div></div>';
  var to = cfg.staff.length ? cfg.staff : alertTo_(cfg);
  deliver_(cfg, to, 'Leasing summary - ' + out.length + ' unsigned, ' + due.length + ' renewals to start (' +
    Utilities.formatDate(today, Session.getScriptTimeZone(), 'MMM d') + ')', html);
}

// ================================================================ delinquency

function handleDelinquency_(p) {
  var meta = p.meta || {}, data = p.data || [];
  var cfg = settings_();
  writeTable_(TAB.delinquency, [['Tenant', 'Property', 'Unit', 'Status', 'Move-in', 'Base Rent', 'Rent', 'Other', 'Late Fees', 'Total Balance', 'Unpaid charges']]
    .concat(data.map(function (r) {
      return [r.Tenant, r.PropertyName || r.PropertyAddress, r.Unit, r.Status, r.MoveIn, r.BaseRent_raw, r.RentDue_raw,
              r.OtherCharges_raw, r.LateFees_raw, r.PastDue_raw, r.UnpaidChargesUrl];
    })));
  var total = data.reduce(function (s, r) { return s + Number(r.PastDue_raw || 0); }, 0);
  var threshold = Number(meta.threshold || 500);
  var reportDay = meta.reportDateLocal ? asDate_(meta.reportDateLocal) : todayDate_();
  var note = meta.balanceMode === 'prior_month_only'
    ? 'Days 1-' + (meta.currentMonthRentExclusionThroughDay || 5) + ' of the month: this month\'s rent is not counted yet.'
    : 'Full past-due balance.';
  var html = header_('Delinquency over ' + usd_(threshold), cfg, reportDay) +
    kpis_([['Tenants', data.length], ['Total owed', usd_(total)], ['Late fees in total', usd_(meta.lateFeeAmount || 0)]]) +
    '<p style="color:#61707d;font-size:12px;margin:0 0 6px">' + esc_(note) + ' Balances come from AppFolio\'s itemized Tenant Unpaid Charges.</p>' +
    section_('Balances over ' + usd_(threshold), ['Tenant', 'Property / unit', 'Move-in', 'Base rent', 'Rent', 'Other', 'Late fees', 'Total'],
      data.map(function (r) {
        var name = r.UnpaidChargesUrl && /^https:\/\//.test(r.UnpaidChargesUrl)
          ? '<a href="' + esc_(r.UnpaidChargesUrl) + '" style="color:#155eef;text-decoration:none">' + esc_(r.Tenant) + '</a>' : esc_(r.Tenant);
        return [name, esc_([r.PropertyName || r.PropertyAddress, r.Unit].filter(String).join(' - ')), esc_(r.MoveIn),
                esc_(r.BaseRent), esc_(r.RentDue), esc_(r.OtherCharges), esc_(r.LateFees), '<b>' + esc_(r.PastDue) + '</b>'];
      }), true) + footer_('Delinquency report') + '</div></div>';
  var to = cfg.delinquencyTo.length ? cfg.delinquencyTo : alertTo_(cfg);
  deliver_(cfg, to, 'Delinquency over ' + usd_(threshold) + ' - ' + data.length + ' tenants, ' + usd_(total) + ' (' +
    Utilities.formatDate(reportDay, Session.getScriptTimeZone(), 'MMM d') + ')', html);
  return { result: data.length + ' balances emailed to ' + (cfg.testEmail || to.join(', ')) };
}

// ================================================================ move-outs

function handleMoveout_(p) {
  var cfg = settings_();
  var t = p.tenant || {}, prop = p.property || {}, w = p.waterSewer || {};
  var title = prop.name || prop.address || 'Property';
  var link = /^https:\/\//.test(t.directoryUrl || '') ? '<a href="' + esc_(t.directoryUrl) + '" style="color:#155eef">' + esc_(title) + '</a>' : '<b>' + esc_(title) + '</b>';
  var utility;
  if (prop.municipalityKey && prop.municipalityKey !== 'unmapped' && (w.department || w.paymentPortalUrl || w.phone)) {
    utility = '<table role="presentation" style="border-collapse:collapse;width:100%">' +
      row_('Town', prop.municipality) + row_('Department', w.department) +
      row_('Pay online', linkOrText_(w.paymentPortalUrl), true) + row_('Also', linkOrText_(w.secondaryPaymentPortalUrl), true) +
      row_('Phone', w.phone) + row_('Office', w.officeAddress) +
      row_('Notes', (w.requiresMultipleAccounts ? 'This town may bill water and sewer on separate accounts. ' : '') + (w.notes || '')) +
      row_('Verified', w.verifiedOn) + '</table>';
  } else {
    utility = '<p style="background:#faeeda;padding:10px;border-radius:6px">No verified water/sewer details for this town yet. ' +
      'Check who bills water and sewer for this address and confirm the final reading is paid.</p>';
  }
  var html = '<div style="font-family:Arial,sans-serif;color:#101828;line-height:1.5;max-width:680px">' +
    '<h2 style="margin:0 0 8px">Move-out started</h2>' +
    '<p style="margin:0 0 14px">A move-out was started in AppFolio. Please confirm the final water and sewer are paid.</p>' +
    '<table role="presentation" style="border-collapse:collapse;width:100%;margin-bottom:16px">' +
    row_('Property', link, true) + row_('Address', prop.address) + row_('Unit', t.unit || 'N/A') +
    row_('Tenant', t.name) + row_('Move-out date', fmt_(t.moveOutOn) || t.moveOutOn) + '</table>' +
    '<h3 style="margin:0 0 6px">Water and sewer</h3>' + utility + footer_('Move-out alert · ' + (p.deliveryId || '')) + '</div>';
  var to = cfg.moveoutTo.length ? cfg.moveoutTo : alertTo_(cfg);
  deliver_(cfg, to, 'Move-out started: ' + title + ' - confirm final water & sewer', html);
  moveoutLog_('Move-out alert', prop, t, to, p.deliveryId);
  return { result: 'move-out alert sent for ' + title };
}

function handleLedgerReview_(p) {
  var cfg = settings_();
  var t = p.tenant || {}, prop = p.property || {}, ledger = p.ledger || {};
  var pdf = String(ledger.pdfBase64 || '');
  if (!pdf || !/^[A-Za-z0-9+/]+={0,2}$/.test(pdf)) throw new Error('Ledger PDF is missing or invalid');
  if (!/\.pdf$/i.test(ledger.filename || '')) throw new Error('Ledger PDF filename is invalid');
  var balance = Number(ledger.currentOpenBalance);
  if (!isFinite(balance)) throw new Error('Current open balance is invalid');
  var label = prop.name || prop.address || 'Property';
  var propHtml = /^https:\/\//.test(t.directoryUrl || '') ? '<a href="' + esc_(t.directoryUrl) + '" style="color:#155eef;text-decoration:none;font-weight:700">' + esc_(label) + '</a>' : '<strong>' + esc_(label) + '</strong>';
  var html = '<div style="font-family:Arial,sans-serif;color:#101828;line-height:1.5;max-width:680px">' +
    '<h2 style="margin:0 0 8px">Move-out ledger review</h2>' +
    '<p style="margin:0 0 18px">Please review the attached tenant ledger and make sure any and all charges have been added.</p>' +
    '<table role="presentation" style="border-collapse:collapse;width:100%;margin-bottom:18px">' +
    row_('Property', propHtml, true) + row_('Address', prop.address) + row_('Unit', t.unit || 'N/A') + row_('Tenant', t.name) +
    row_('Move-out date', fmt_(t.moveOutOn) || t.moveOutOn) +
    row_(balance < 0 ? 'Current credit balance' : 'Current open balance', '<b>' + (balance < 0 ? usd_(Math.abs(balance)) + ' credit' : usd_(balance)) + '</b>', true) +
    '</table><div style="background:#f2f4f7;border-radius:8px;padding:14px 16px;margin-bottom:18px"><strong>Checklist</strong>' +
    '<ul style="margin:8px 0 0;padding-left:20px"><li>Review the attached current tenant ledger.</li><li>Confirm all move-out-related charges have been added.</li>' +
    '<li>Confirm the current balance is correct.</li><li>Complete any needed updates in AppFolio.</li></ul></div>' +
    footer_('45-day move-out follow-up · ' + (p.deliveryId || '')) + '</div>';
  var blob = Utilities.newBlob(Utilities.base64Decode(pdf), 'application/pdf', ledger.filename);
  var to = cfg.ledgerTo.length ? cfg.ledgerTo : alertTo_(cfg);
  deliver_(cfg, to, 'Move-out ledger review: ' + label + ' - 45-day follow-up', html, cfg.ledgerCc, [blob]);
  moveoutLog_('45-day ledger review', prop, t, to.concat(cfg.ledgerCc), p.deliveryId);
  return { result: 'ledger review sent for ' + label };
}

function moveoutLog_(type, prop, t, to, id) {
  var sheet = ensureTab_(TAB.moveouts, ['When', 'Type', 'Property', 'Unit', 'Tenant', 'Move-out date', 'Sent to', 'Delivery ID']);
  sheet.appendRow([new Date(), type, prop.name || prop.address || '', t.unit || '', t.name || '', t.moveOutOn || '', to.join(', '), id || '']);
}

// ================================================================ alerts from the PC

function handleAlert_(p) {
  var cfg = settings_();
  var html = '<div style="font-family:Arial,sans-serif;color:#101828;max-width:680px">' +
    '<h2 style="margin:0 0 8px;color:#b42318">' + esc_(p.summary || 'Problem on the PC bridge') + '</h2>' +
    '<table role="presentation" style="border-collapse:collapse;width:100%;margin-bottom:12px">' +
    row_('Part', p.component) + row_('PC', p.host) + row_('When', p.generatedAt || new Date().toISOString()) + '</table>' +
    '<pre style="background:#f2f4f7;padding:12px;border-radius:6px;white-space:pre-wrap;font-size:12px">' + esc_(p.detail || '') + '</pre>' +
    '<p style="font-size:13px">Common fixes: if AppFolio\'s sign-in expired run <code>.\\scripts\\refresh_appfolio_session.ps1</code>; ' +
    'see the log in <code>work\\logs</code> on the PC. Docs: TROUBLESHOOTING in the README.</p>' + footer_('Bridge alert') + '</div>';
  deliver_(cfg, alertTo_(cfg), 'AppFolio Bridge alert: ' + (p.component || '') + ' - ' + (p.summary || ''), html);
  return { result: 'alert emailed' };
}

// ================================================================ bills: lists from AppFolio

function handleLists_(p) {
  var map = { vendors: 'vendors', properties: 'properties', glAccounts: 'gl', costCategories: 'categories' };
  var counts = [];
  Object.keys(map).forEach(function (key) {
    var list = p[key];
    if (!list || !list.length) return;
    var headers = LIST_HEADERS[map[key]];
    writeTable_(TAB[map[key]], [headers].concat(list.map(function (o) { return headers.map(function (h) { return o[h] == null ? '' : o[h]; }); })));
    counts.push(key + ' ' + list.length);
  });
  applyBillDropdowns_();
  return { result: 'lists updated: ' + counts.join(', ') };
}

function applyBillDropdowns_() {
  var ss = SpreadsheetApp.getActive();
  var bills = ss.getSheetByName(TAB.bills);
  if (!bills) return;
  [['Payee', TAB.vendors], ['Property', TAB.properties], ['GL Account', TAB.gl]].forEach(function (pair) {
    var list = ss.getSheetByName(pair[1]);
    if (!list || list.getLastRow() < 2) return;
    var rule = SpreadsheetApp.newDataValidation().requireValueInRange(list.getRange(2, 1, list.getLastRow() - 1, 1), true)
      .setAllowInvalid(false).build();
    bills.getRange(2, col_(BILL_HEADERS, pair[0]), 999, 1).setDataValidation(rule);
  });
}

function listLookup_(tab, labelHeader, idHeader, label) {
  var want = collapse_(label);
  if (!want) return null;
  var matches = table_(tab).filter(function (r) { return collapse_(r[key_(labelHeader)]) === want; });
  if (matches.length !== 1) return { error: matches.length ? 'matches ' + matches.length + ' rows' : 'is not in ' + tab };
  return { label: collapse_(matches[0][key_(labelHeader)]), id: collapse_(matches[0][key_(idHeader)]) };
}

// ================================================================ bills: requests and approval

function billSheet_() { return ensureTab_(TAB.bills, BILL_HEADERS); }

function billRows_() {
  var sheet = billSheet_();
  if (sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, BILL_HEADERS.length).getValues();
}

function billValue_(row, name) { return row[BILL_HEADERS.indexOf(name)]; }
function setBill_(row, name, value) { row[BILL_HEADERS.indexOf(name)] = value; }
function writeBillRow_(index, row) {
  setBill_(row, 'Last Updated', new Date());
  billSheet_().getRange(index + 2, 1, 1, BILL_HEADERS.length).setValues([row]);
}

function selectedBill_() {
  var sheet = SpreadsheetApp.getActiveSheet();
  if (sheet.getName() !== TAB.bills) throw new Error('Click a row in the "' + TAB.bills + '" tab first.');
  var index = sheet.getActiveRange().getRow() - 2;
  var rows = billRows_();
  if (index < 0 || index >= rows.length) throw new Error('Click a request row (not the header) first.');
  return { index: index, row: rows[index] };
}

function newRequestId_() {
  var props = PropertiesService.getScriptProperties();
  var n = Number(props.getProperty('BILL_SEQ') || 0) + 1;
  props.setProperty('BILL_SEQ', String(n));
  return 'BR-' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy') + '-' + ('00000' + n).slice(-6);
}

/** Build the canonical approval payload. Matches app/reimbursement_bills.py normalize_sheet_request exactly. */
function buildBillPayload_(row, cfg) {
  var errors = [];
  var text = function (name, max) {
    var v = collapse_(billValue_(row, name));
    if (!v) errors.push(name + ' is required'); else if (v.length > max) errors.push(name + ' is longer than ' + max + ' characters');
    return v;
  };
  var requestId = text('Request ID', 120);
  var reimbursable = billValue_(row, 'Reimbursable') === true || /^(true|yes|1)$/i.test(String(billValue_(row, 'Reimbursable')));
  var expenseVendor = text('Expense Vendor', 90);
  var description = text('Description of Work', 1000);
  var receipt = text('Receipt Link', 2048);
  if (receipt && !/^https:\/\//i.test(receipt)) errors.push('Receipt Link must start with https://');
  var cents = amountCents_(billValue_(row, 'Amount'));
  if (cents === null) errors.push('Amount must be a dollar amount above 0 with at most 2 decimals');
  var billDate = isoDate_(billValue_(row, 'Bill Date'));
  if (!billDate) errors.push('Bill Date must be a date');
  var dueRaw = billValue_(row, 'Due Date');
  var dueDate = dueRaw ? isoDate_(dueRaw) : (billDate ? addDaysIso_(billDate, cfg.dueDays) : '');
  if (!dueDate) errors.push('Due Date must be a date');
  if (billDate && dueDate && dueDate < billDate) errors.push('Due Date cannot be before Bill Date');

  var payeeLabel = reimbursable ? cfg.reimbursementPayee : billValue_(row, 'Payee');
  if (reimbursable && !cfg.reimbursementPayee) errors.push('Settings: "Reimbursement payee" is blank');
  var payee = listLookup_(TAB.vendors, 'Vendor', 'Vendor ID', payeeLabel);
  if (!payee) errors.push('Payee is required'); else if (payee.error) errors.push('Payee "' + payeeLabel + '" ' + payee.error);
  if (!reimbursable && payee && !payee.error && collapse_(cfg.reimbursementPayee) === payee.label) {
    errors.push('Tick Reimbursable when paying back the reimbursement payee');
  }
  var property = listLookup_(TAB.properties, 'Property', 'Property ID', billValue_(row, 'Property'));
  if (!property) errors.push('Property is required'); else if (property.error) errors.push('Property ' + property.error);
  var gl = listLookup_(TAB.gl, 'GL Account', 'GL Account ID', billValue_(row, 'GL Account'));
  if (!gl) errors.push('GL Account is required'); else if (gl.error) errors.push('GL Account ' + gl.error);
  var category = listLookup_(TAB.categories, 'Cost Category', 'Cost Category ID', cfg.costCategory);
  if (!category) errors.push('Settings: "Bill cost category" is blank'); else if (category.error) errors.push('Bill cost category ' + category.error);
  var safeId = /^[A-Za-z0-9][A-Za-z0-9_.:-]{0,119}$/;
  [['Request ID', requestId], ['Payee ID', payee && payee.id], ['Property ID', property && property.id],
   ['GL Account ID', gl && gl.id], ['Cost category ID', category && category.id]].forEach(function (pair) {
    if (pair[1] && !safeId.test(pair[1])) errors.push(pair[0] + ' has unsupported characters');
  });
  var reference = '';
  if (expenseVendor && billDate) {
    reference = (reimbursable ? 'RB' : 'VP') + ' - ' + expenseVendor + ' ' + billDate.slice(5, 7) + '/' + billDate.slice(8, 10) + '/' + billDate.slice(2, 4);
    if (reference.length > 100) errors.push('Expense Vendor is too long for the AppFolio reference');
  }
  if (errors.length) throw new Error(errors.join('; '));
  var payload = {
    schemaVersion: 1, requestId: requestId, expenseVendor: expenseVendor, propertyName: property.label,
    amountCents: cents, glAccountName: gl.label, billDate: billDate, dueDate: dueDate, reference: reference,
    description: description, receiptLink: receipt, payeeName: payee.label, payeeId: payee.id,
    propertyId: property.id, glAccountId: gl.id, costCategoryName: category.label, costCategoryId: category.id
  };
  payload.payloadHash = sha256Hex_(canonicalJson_(payload));
  return payload;
}

function approveSelectedBill() {
  renewalRequireBound_();
  var ui = SpreadsheetApp.getUi();
  var cfg = settings_();
  var sel = selectedBill_(), row = sel.row;
  var status = billValue_(row, 'Status');
  if (status !== 'NEEDS REVIEW') {
    ui.alert('Only NEEDS REVIEW requests can be approved (this one is ' + (status || 'blank') + ').' +
      (status === 'NEEDS CORRECTION' ? '\n\nUse Bills > Copy selected request to a new row, fix it, and approve the copy.' : ''));
    return;
  }
  var user = currentUser_();
  if (!user || cfg.approvers.indexOf(user) < 0) {
    ui.alert('You (' + (user || 'unknown account') + ') are not in Settings > Bill approvers.');
    return;
  }
  var props = PropertiesService.getScriptProperties();
  var projectId = props.getProperty('BRIDGE_PROJECT_ID'), key = props.getProperty('BILL_HMAC_KEY');
  if (!projectId || !key) { ui.alert('Connect the PC bridge first (AppFolio Tools > 2), then run setup on the PC.'); return; }
  var payload;
  try { payload = buildBillPayload_(row, cfg); }
  catch (err) {
    setBill_(row, 'Notes / Error', 'Fix before approving: ' + err.message);
    writeBillRow_(sel.index, row);
    ui.alert('Not approved - fix these first:\n\n' + err.message.split('; ').join('\n'));
    return;
  }
  var confirm = ui.alert('Approve this bill?', usd_(payload.amountCents / 100) + ' to ' + payload.payeeName + '\n' +
    payload.propertyName + '\n' + payload.glAccountName + '\nReference: ' + payload.reference +
    '\n\nThe PC bridge will enter it in AppFolio within a few minutes.', ui.ButtonSet.YES_NO);
  if (confirm !== ui.Button.YES) return;
  var snapshot = signApproval_(payload, { projectId: projectId, approvedBy: user, key: key });
  setBill_(row, 'Status', 'APPROVED');
  setBill_(row, 'Approved By', user);
  setBill_(row, 'Approved At', snapshot.approvedAt);
  setBill_(row, 'Payee ID', payload.payeeId);
  setBill_(row, 'Property ID', payload.propertyId);
  setBill_(row, 'GL Account ID', payload.glAccountId);
  setBill_(row, 'Reference', payload.reference);
  setBill_(row, 'Due Date', payload.dueDate);
  setBill_(row, 'Payload Hash', payload.payloadHash);
  setBill_(row, 'Event ID', snapshot.eventId);
  setBill_(row, 'Approval Snapshot', JSON.stringify(snapshot));
  setBill_(row, 'Notes / Error', 'Approved; waiting for the PC bridge');
  writeBillRow_(sel.index, row);
}

/** Envelope + HMAC exactly as app/reimbursement_intake.py validate_approved_snapshot expects. */
function signApproval_(payload, opts) {
  var envelope = {
    envelopeVersion: 1,
    eventId: 'bill-' + payload.requestId + '-' + new Date().getTime(),
    projectId: opts.projectId,
    status: 'APPROVED',
    approvedBy: opts.approvedBy,
    approvedAt: opts.approvedAt || new Date().toISOString(),
    payloadHash: payload.payloadHash
  };
  var signature = hmacHex_(canonicalJson_(envelope), opts.key);
  var snapshot = {};
  Object.keys(payload).forEach(function (k) { snapshot[k] = payload[k]; });
  Object.keys(envelope).forEach(function (k) { snapshot[k] = envelope[k]; });
  snapshot.signature = signature;
  return snapshot;
}

function rejectSelectedBill() {
  renewalRequireBound_();
  var sel = selectedBill_(), row = sel.row;
  var status = billValue_(row, 'Status');
  if (status === 'POSTED' || status === 'PAID') { SpreadsheetApp.getUi().alert('This bill is already in AppFolio.'); return; }
  setBill_(row, 'Status', 'REJECTED');
  setBill_(row, 'Approval Snapshot', '');
  setBill_(row, 'Notes / Error', appendNote_(billValue_(row, 'Notes / Error'), 'Rejected by ' + (currentUser_() || 'staff')));
  writeBillRow_(sel.index, row);
}

function duplicateSelectedBill() {
  renewalRequireBound_();
  var sel = selectedBill_();
  var copy = sel.row.slice();
  ['Approved By', 'Approved At', 'AppFolio Bill ID', 'AppFolio Bill Link', 'Payment Status', 'Payee ID', 'Property ID',
   'GL Account ID', 'Reference', 'Payload Hash', 'Event ID', 'Approval Snapshot'].forEach(function (h) { setBill_(copy, h, ''); });
  setBill_(copy, 'Request ID', newRequestId_());
  setBill_(copy, 'Status', 'NEEDS REVIEW');
  setBill_(copy, 'Notes / Error', 'Copied from ' + billValue_(sel.row, 'Request ID'));
  setBill_(copy, 'Last Updated', new Date());
  billSheet_().appendRow(copy);
}

function currentUser_() {
  var email = '';
  try { email = Session.getActiveUser().getEmail(); } catch (e) { email = ''; }
  return String(email || '').toLowerCase();
}

// ================================================================ bills: the PC bridge queue

function handleBillsQueue_(p) {
  var projectId = PropertiesService.getScriptProperties().getProperty('BRIDGE_PROJECT_ID');
  if (projectId && p.projectId && p.projectId !== projectId) {
    throw new Error('This sheet is connected to a different bridge project (' + projectId + ')');
  }
  var limit = Math.max(1, Math.min(Number(p.limit || 10), 25));
  var items = [];
  billRows_().forEach(function (row) {
    if (items.length >= limit || billValue_(row, 'Status') !== 'APPROVED') return;
    var raw = billValue_(row, 'Approval Snapshot');
    if (!raw) return;
    try { items.push(JSON.parse(raw)); } catch (e) { /* a damaged snapshot is never sent */ }
  });
  return { result: items.length + ' approved bill(s)', items: items };
}

function handleBillsResult_(p) {
  var result = p.result || {};
  var requestId = String(result.requestId || '');
  var rows = billRows_();
  for (var i = 0; i < rows.length; i++) {
    var row = rows[i];
    if (billValue_(row, 'Request ID') !== requestId) continue;
    if (billValue_(row, 'Payload Hash') !== result.payloadHash) throw new Error('Result does not match the approved bill ' + requestId);
    var posted = result.result === 'POSTED';
    var expected = posted ? 'POSTED' : 'NEEDS CORRECTION';
    var current = billValue_(row, 'Status');
    if (current === expected || (posted && current === 'PAID')) return { requestId: requestId, status: expected, result: 'already recorded' };
    if (current !== 'APPROVED') throw new Error('Bill ' + requestId + ' is ' + current + ', not APPROVED');
    setBill_(row, 'Status', expected);
    if (posted) {
      setBill_(row, 'AppFolio Bill ID', result.appfolioBillId);
      setBill_(row, 'AppFolio Bill Link', result.appfolioBillLink);
      setBill_(row, 'Payment Status', 'Waiting for payment');
      setBill_(row, 'Notes / Error', 'Entered in AppFolio');
    } else {
      setBill_(row, 'Notes / Error', String(result.error || 'The bridge could not enter this bill').slice(0, 1000));
    }
    writeBillRow_(i, row);
    var cfg = settings_();
    var to = cfg.billNotify.length ? cfg.billNotify : alertTo_(cfg);
    deliver_(cfg, to, (posted ? 'Bill entered in AppFolio: ' : 'Bill needs correction: ') + requestId,
      '<p>' + esc_(requestId) + ' - ' + esc_(billValue_(row, 'Payee')) + ' - ' + esc_(billValue_(row, 'Amount')) + '</p>' +
      (posted ? '<p><a href="' + esc_(result.appfolioBillLink) + '">Open the bill in AppFolio</a></p>'
              : '<p>' + esc_(result.error) + '</p><p>Fix it with Bills &gt; Copy selected request to a new row.</p>'));
    return { requestId: requestId, status: expected, result: expected };
  }
  throw new Error('Bill ' + requestId + ' is not in the sheet');
}

function handleBillsPayment_(p) {
  var rows = billRows_(), updated = 0, notes = [];
  var labels = { payment_confirmed: 'Paid', payment_pending: 'Waiting for payment', payment_expired: 'Not paid after 7 days', payment_review: 'Needs a look' };
  (p.events || []).forEach(function (ev) {
    for (var i = 0; i < rows.length; i++) {
      if (billValue_(rows[i], 'Request ID') !== ev.requestId) continue;
      setBill_(rows[i], 'Payment Status', (labels[ev.status] || ev.status) + (ev.detail ? ': ' + String(ev.detail).slice(0, 200) : ''));
      if (ev.status === 'payment_confirmed') setBill_(rows[i], 'Status', 'PAID');
      writeBillRow_(i, rows[i]);
      updated++;
      if (ev.status !== 'payment_pending') notes.push(ev.requestId + ': ' + (labels[ev.status] || ev.status));
    }
  });
  if (notes.length) {
    var cfg = settings_();
    deliver_(cfg, cfg.billNotify.length ? cfg.billNotify : alertTo_(cfg), 'Bill payments: ' + notes.length + ' update(s)',
      '<ul>' + notes.map(function (n) { return '<li>' + esc_(n) + '</li>'; }).join('') + '</ul>');
  }
  return { result: updated + ' payment update(s)' };
}

// ================================================================ bills: incoming emails

function promptGeminiKey() {
  renewalRequireBound_();
  var ui = SpreadsheetApp.getUi();
  var props = PropertiesService.getScriptProperties();
  var has = !!props.getProperty('GEMINI_API_KEY');
  var key = ui.prompt('Gemini API key',
    'Paste the key from aistudio.google.com/apikey (it starts with AIza). Gemini then writes the tenant ' +
    'reminder emails and texts' + (settings_().raw['Bill email search'] ? ' and pre-fills new bill emails' : '') + '.\n\n' +
    (has ? 'A key is already saved. Paste a new one to replace it, or leave blank and click OK to remove it.'
         : 'No key is saved yet.'), ui.ButtonSet.OK_CANCEL);
  if (key.getSelectedButton() !== ui.Button.OK) return;
  if (key.getResponseText().trim()) props.setProperty('GEMINI_API_KEY', key.getResponseText().trim());
  else props.deleteProperty('GEMINI_API_KEY');
  ui.alert(key.getResponseText().trim() ? 'Gemini key saved. Reminders will now use AI wording.' : 'Gemini key removed.');
}

function checkBillEmails() {
  renewalRequireBound_();
  var cfg = settings_();
  if (!cfg.billSearch) return 0;
  var label = GmailApp.getUserLabelByName('AppFolio/Bill imported') || GmailApp.createLabel('AppFolio/Bill imported');
  var threads = GmailApp.search(cfg.billSearch + ' -label:"AppFolio/Bill imported"', 0, 20);
  var created = [];
  threads.forEach(function (thread) {
    var msg = thread.getMessages()[0];
    var row = []; for (var i = 0; i < BILL_HEADERS.length; i++) row.push('');
    var requestId = newRequestId_();
    setBill_(row, 'Request ID', requestId);
    setBill_(row, 'Status', 'NEEDS REVIEW');
    setBill_(row, 'Received', msg.getDate());
    setBill_(row, 'From', msg.getFrom());
    setBill_(row, 'Email subject', msg.getSubject());
    setBill_(row, 'Reimbursable', false);
    var attachment = msg.getAttachments().filter(function (a) { return /pdf|image/i.test(a.getContentType()); })[0];
    var receipt = attachment ? saveReceipt_(attachment, requestId) : 'https://mail.google.com/mail/u/0/#all/' + thread.getId();
    setBill_(row, 'Receipt Link', receipt);
    var notes = 'From email; check every field before approving';
    try { notes = prefillWithGemini_(row, msg, attachment) || notes; } catch (err) { notes = 'Auto-fill failed (' + err.message + '); fill in by hand'; }
    setBill_(row, 'Notes / Error', notes);
    setBill_(row, 'Last Updated', new Date());
    billSheet_().appendRow(row);
    thread.addLabel(label);
    created.push(requestId + ' - ' + msg.getSubject());
  });
  if (created.length) {
    deliver_(cfg, cfg.billNotify.length ? cfg.billNotify : alertTo_(cfg), created.length + ' new bill request(s) to review',
      '<p>New in the <b>' + TAB.bills + '</b> tab of ' + esc_(SpreadsheetApp.getActive().getName()) + ':</p><ul>' +
      created.map(function (c) { return '<li>' + esc_(c) + '</li>'; }).join('') + '</ul>' +
      '<p><a href="' + esc_(SpreadsheetApp.getActive().getUrl()) + '">Open the sheet</a>, check each row, then Bills &gt; Approve selected request.</p>');
  }
  return created.length;
}

function saveReceipt_(attachment, requestId) {
  var props = PropertiesService.getScriptProperties();
  var folderId = props.getProperty('RECEIPT_FOLDER_ID');
  var folder;
  try { folder = folderId ? DriveApp.getFolderById(folderId) : null; } catch (e) { folder = null; }
  if (!folder) { folder = DriveApp.createFolder('AppFolio Bill Receipts'); props.setProperty('RECEIPT_FOLDER_ID', folder.getId()); }
  var file = folder.createFile(attachment.copyBlob().setName(requestId + ' - ' + attachment.getName()));
  return file.getUrl();
}

function prefillWithGemini_(row, msg, attachment) {
  var key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!key) return '';
  var prompt = 'Read this bill, invoice, receipt or reimbursement request. Extract only values that are clearly visible. ' +
    'Email subject: ' + msg.getSubject() + '\nEmail body: ' + msg.getPlainBody().slice(0, 4000) + '\n' +
    'Return one JSON object with keys expenseVendor (who should be paid or who was paid), amount (number), ' +
    'transactionDate (YYYY-MM-DD), description (short), propertyHint (address if stated), ' +
    'requestType ("reimbursement" if someone already paid and wants to be paid back, else "vendor_payment"). ' +
    'Use "" for anything not clearly supported. Never guess.';
  var parts = [{ text: prompt }];
  if (attachment) parts.push({ inline_data: { mime_type: attachment.getContentType(), data: Utilities.base64Encode(attachment.getBytes()) } });
  var res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/gemini-2.0-flash:generateContent?key=' + encodeURIComponent(key), {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    payload: JSON.stringify({ contents: [{ parts: parts }], generationConfig: { responseMimeType: 'application/json' } })
  });
  if (res.getResponseCode() !== 200) throw new Error('Gemini HTTP ' + res.getResponseCode());
  var body = JSON.parse(res.getContentText());
  var text = body.candidates && body.candidates[0].content.parts[0].text;
  var f = JSON.parse(text);
  if (f.expenseVendor) setBill_(row, 'Expense Vendor', String(f.expenseVendor).slice(0, 90));
  if (f.amount && amountCents_(f.amount) !== null) setBill_(row, 'Amount', Number(String(f.amount).replace(/[$,]/g, '')));
  if (f.transactionDate && isoDate_(f.transactionDate)) setBill_(row, 'Bill Date', f.transactionDate);
  if (f.description) setBill_(row, 'Description of Work', String(f.description).slice(0, 1000));
  if (f.requestType === 'reimbursement') setBill_(row, 'Reimbursable', true);
  if (f.propertyHint) {
    var hint = normalize_(f.propertyHint);
    var props = table_(TAB.properties).filter(function (p) { return hint && normalize_(p.property).indexOf(hint) === 0; });
    if (props.length === 1) setBill_(row, 'Property', props[0].property);
  }
  return 'Pre-filled by Gemini from the email; check every field before approving';
}

// ================================================================ email

function isTest_(cfg) { return !!(cfg.testEmail || cfg.forceTest); }

function deliver_(cfg, to, subject, html, cc, attachments) {
  to = (to || []).filter(String); cc = (cc || []).filter(String);
  var options = { htmlBody: html, name: cfg.company || 'AppFolio Assistant' };
  if (cfg.replyTo) options.replyTo = cfg.replyTo;
  if (attachments && attachments.length) options.attachments = attachments;
  if (isTest_(cfg)) {
    var testTo = cfg.testEmail || alertTo_(cfg)[0];
    options.htmlBody = '<p style="background:#fff3cd;padding:8px;font-family:Arial,sans-serif">TEST MODE - would have gone to: ' +
      esc_(to.concat(cc).join(', ')) + '</p>' + html;
    GmailApp.sendEmail(testTo, '[TEST] ' + subject, 'This message is best viewed in an HTML email client.', options);
    return;
  }
  if (!to.length) throw new Error('No recipient for "' + subject + '" - fill in the Settings tab');
  if (cc.length) options.cc = cc.join(',');
  GmailApp.sendEmail(to.join(','), subject, 'This message is best viewed in an HTML email client.', options);
}

function header_(title, cfg, day) {
  return '<div style="font-family:Arial,sans-serif;font-size:14px;color:#1f2933;max-width:860px">' +
    '<div style="background:#1f3864;color:#fff;padding:14px 18px;border-radius:6px 6px 0 0"><div style="font-size:20px;font-weight:bold">' +
    esc_(title) + '</div><div style="font-size:12px;opacity:.85">' + esc_(cfg.company) + ' - ' +
    Utilities.formatDate(day || new Date(), Session.getScriptTimeZone(), 'EEEE, MMMM d, yyyy') + '</div></div><div style="padding:6px 4px">';
}

function footer_(what) {
  return '<p style="color:#8a96a3;font-size:12px;margin-top:22px">' + esc_(what) + ' - sent by the AppFolio Assistant (Google Sheet).</p>';
}

function kpis_(items) {
  return '<table role="presentation" style="border-collapse:separate;border-spacing:6px;margin:8px 0 10px"><tr>' + items.map(function (k) {
    return '<td style="background:#eaf3de;border-radius:6px;padding:8px 14px;text-align:center"><div style="font-size:20px;font-weight:bold;color:#1f3864">' +
      esc_(k[1]) + '</div><div style="font-size:12px;color:#61707d">' + esc_(k[0]) + '</div></td>';
  }).join('') + '</tr></table>';
}

/** Cells are plain text and escaped here; pass isHtml when the caller already built (escaped) HTML cells. */
function section_(title, headers, rows, isHtml) {
  var h = '<h3 style="color:#1f3864;margin:18px 0 6px">' + esc_(title) + ' (' + rows.length + ')</h3>';
  if (!rows.length) return h + '<p style="color:#61707d">None.</p>';
  return h + '<table style="border-collapse:collapse;width:100%"><tr>' + headers.map(function (x) {
    return '<th style="text-align:left;background:#eef2f6;padding:5px 8px;font-size:12px">' + esc_(x) + '</th>';
  }).join('') + '</tr>' + rows.map(function (r) {
    return '<tr>' + r.map(function (c) {
      return '<td style="padding:5px 8px;border-bottom:1px solid #eef2f6;vertical-align:top">' + (isHtml ? c : esc_(c)) + '</td>';
    }).join('') + '</tr>';
  }).join('') + '</table>';
}

function row_(label, value, raw) {
  if (value === undefined || value === null || value === '') return '';
  return '<tr><td style="padding:7px 10px;background:#f2f4f7;width:170px"><strong>' + esc_(label) +
    '</strong></td><td style="padding:7px 10px;border-bottom:1px solid #eaecf0">' + (raw ? value : esc_(value)) + '</td></tr>';
}

function linkOrText_(url) { return /^https:\/\/[^\s"<>]+$/.test(url || '') ? '<a href="' + esc_(url) + '" style="color:#155eef">' + esc_(url) + '</a>' : ''; }

// ================================================================ helpers

function log_(row) { (SpreadsheetApp.getActive().getSheetByName(TAB.log) || ensureTab_(TAB.log, ['When', 'Unit', 'To', 'Reminder #', 'Result', 'Detail'])).appendRow(row); }
function splitEmails_(v) { return String(v || '').split(/[,;\s]+/).filter(function (e) { return e.indexOf('@') > 0; }); }
function collapse_(v) { return String(v == null ? '' : v).replace(/\s+/g, ' ').trim(); }
/** "24 Locust Ave, - First Floor" -> "24 locust|first floor": house number + street word, plus the unit if there is one. */
function normalize_(v) {
  var words = function (s) {
    return String(s || '').toLowerCase().replace(/[^a-z0-9 ]/g, ' ')
      .replace(/\bavenue\b/g, 'ave').replace(/\bstreet\b/g, 'st').replace(/\broad\b/g, 'rd').replace(/\bdrive\b/g, 'dr')
      .replace(/\bcourt\b/g, 'ct').replace(/\blane\b/g, 'ln').split(/\s+/).filter(String);
  };
  var parts = String(v || '').split(/\s+-\s+/);
  var key = words(parts[0]).slice(0, 2).join(' ');
  var unit = words(parts.slice(1).join(' ')).join(' ');
  return unit ? key + '|' + unit : key;
}
function isDate_(v) { return Object.prototype.toString.call(v) === '[object Date]'; }
function todayDate_() { var d = new Date(); d.setHours(0, 0, 0, 0); return d; }
function asDate_(v) {
  if (!v) return null;
  if (isDate_(v)) return v;
  var m = String(v).match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (m) return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  var d = new Date(v); return isNaN(d.getTime()) ? null : d;
}
function latest_(dates) { return dates.filter(Boolean).sort(function (a, b) { return b - a; })[0] || null; }
function days_(a, b) { return Math.floor((b.getTime() - a.getTime()) / 86400000); }
function fmt_(v) { var d = asDate_(v); return d ? Utilities.formatDate(d, Session.getScriptTimeZone(), 'MMM d, yyyy') : ''; }
function money_(v) { var s = String(v == null ? '0' : v); var neg = /^\(.*\)$/.test(s.trim()); var n = Number(s.replace(/[$,()\s]/g, '')) || 0; return neg ? -n : n; }
function usd_(n) { n = Number(n || 0); return (n < 0 ? '-$' : '$') + Math.abs(n).toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ','); }
function esc_(v) {
  return String(v == null ? '' : v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function amountCents_(v) {
  var text = typeof v === 'number' ? String(v) : String(v == null ? '' : v).replace(/[$,\s]/g, '');
  var m = text.match(/^(\d+)(?:\.(\d{1,2}))?$/);
  if (!m) return null;
  var cents = Number(m[1]) * 100 + Number(((m[2] || '') + '00').slice(0, 2));
  return cents > 0 && cents <= 10000000000 ? cents : null;
}

function isoDate_(v) {
  if (isDate_(v)) return isNaN(v.getTime()) ? '' : Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  var text = collapse_(v), y, mo, d, m;
  if ((m = text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/))) { y = +m[1]; mo = +m[2]; d = +m[3]; }
  else if ((m = text.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4}|\d{2})$/))) { mo = +m[1]; d = +m[2]; y = +m[3]; if (y < 100) y += y < 69 ? 2000 : 1900; }
  else return '';
  var date = new Date(Date.UTC(y, mo - 1, d));
  if (date.getUTCFullYear() !== y || date.getUTCMonth() !== mo - 1 || date.getUTCDate() !== d) return '';
  return ('000' + y).slice(-4) + '-' + ('0' + mo).slice(-2) + '-' + ('0' + d).slice(-2);
}

function addDaysIso_(iso, n) {
  var p = iso.split('-');
  var d = new Date(Date.UTC(+p[0], +p[1] - 1, +p[2] + Number(n || 0)));
  return d.toISOString().slice(0, 10);
}

/** JSON with sorted keys and no spaces - the same bytes as Python json.dumps(sort_keys=True, separators=(",", ":"), ensure_ascii=False). */
function canonicalJson_(obj) {
  return '{' + Object.keys(obj).sort().map(function (k) { return JSON.stringify(k) + ':' + JSON.stringify(obj[k]); }).join(',') + '}';
}

function hex_(bytes) {
  return bytes.map(function (b) { return ('0' + ((b + 256) % 256).toString(16)).slice(-2); }).join('');
}

function sha256Hex_(text) {
  return hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8));
}

function hmacHex_(text, key) {
  return hex_(Utilities.computeHmacSha256Signature(text, key, Utilities.Charset.UTF_8));
}
