/** Opt-in handoff: Tzipora's own triggers send mail; no Gmail aliases or impersonation. */
var RENEWAL_OWNER_EMAIL = 'tzipora@westmarq.com';
var RENEWAL_OWNER_QUEUE = 'Renewal Mail Queue';
var RENEWAL_OWNER_QUEUE_HEADERS = ['Job ID', 'Queued on', 'Payload JSON', 'State', 'Result'];

function renewalEffectiveEmail_() {
  return String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
}

function renewalOwnerReady_() {
  return PropertiesService.getScriptProperties().getProperty('RENEWAL_OWNER_READY') === RENEWAL_OWNER_EMAIL;
}

function renewalOwnerQueue_() {
  var ss = renewalSS_(), sheet = ss.getSheetByName(RENEWAL_OWNER_QUEUE);
  if (!sheet) {
    sheet = ss.insertSheet(RENEWAL_OWNER_QUEUE);
    sheet.getRange(1, 1, 1, RENEWAL_OWNER_QUEUE_HEADERS.length).setValues([RENEWAL_OWNER_QUEUE_HEADERS]).setFontWeight('bold');
    sheet.setFrozenRows(1); sheet.hideSheet();
  }
  return sheet;
}

function ensureRenewalOwnerWorker_() {
  if (renewalEffectiveEmail_() !== RENEWAL_OWNER_EMAIL) throw new Error('Only Tzipora can authorize her renewal sender.');
  var existing = ScriptApp.getProjectTriggers().filter(function (t) { return t.getHandlerFunction() === 'processOwnerRenewalMail'; });
  if (!existing.length) ScriptApp.newTrigger('processOwnerRenewalMail').timeBased().everyMinutes(1).create();
  existing.slice(1).forEach(function (t) { ScriptApp.deleteTrigger(t); });
}

function authorizeRenewalOwner() {
  renewalRequireBound_();
  if (renewalEffectiveEmail_() !== RENEWAL_OWNER_EMAIL) {
    SpreadsheetApp.getUi().alert('Tzipora must do this while signed into tzipora@westmarq.com. No settings were changed.');
    return;
  }
  ScriptApp.requireScopes(ScriptApp.AuthMode.FULL, [
    'https://mail.google.com/',
    'https://www.googleapis.com/auth/spreadsheets',
    'https://www.googleapis.com/auth/script.scriptapp'
  ]);
  // Complete both triggers and storage before switching the shared sending path.
  renewalSchema_(); renewalReviewSheet_(); renewalOwnerQueue_();
  ensureRenewalOwnerWorker_();
  enableLeaseRenewals();
  PropertiesService.getScriptProperties().setProperty('RENEWAL_OWNER_READY', RENEWAL_OWNER_EMAIL);
  PropertiesService.getScriptProperties().setProperty('RENEWAL_OWNER_AUTHORIZED_ON', new Date().toISOString());
  SpreadsheetApp.getUi().alert('Renewal sender authorized',
    'Ready. Renewal emails will now be sent from tzipora@westmarq.com to Jacob, addressed to Mr. Furst.\n\n' +
    'Manual sends and decision summaries are sent by your background job, usually within one minute. No email was sent by this setup.', SpreadsheetApp.getUi().ButtonSet.OK);
}

/** Called while sendRenewalBatch_ holds the shared script lock. */
function enqueueOwnerRenewalRequest_(cycle, approval) {
  var cfg = settings_(), test = !!cfg.testEmail;
  var props = PropertiesService.getScriptProperties();
  if (approval && approval.manual) {
    var latest = renewalLastDelivery_(test);
    if ((latest ? latest.fingerprint : '') !== approval.expectedLatest)
      return 'No email queued: a renewal email ran while this confirmation was open. Reopen the send menu to check the new warning.';
  } else if (props.getProperty('RENEWALS_' + (test ? 'TEST_' : 'LIVE_') + cycle.target)) {
    return 'No email queued: this expiration month already has a delivery record.';
  }
  var queue = renewalOwnerQueue_(), values = queue.getLastRow() > 1 ? queue.getRange(2, 1, queue.getLastRow() - 1, 5).getValues() : [];
  if (values.some(function (r) {
    if (r[3] !== 'QUEUED' && r[3] !== 'PROCESSING') return false;
    var payload = JSON.parse(r[2]);
    return payload.cycle.target === cycle.target && payload.testEmail === (cfg.testEmail || '');
  })) return 'A renewal email for ' + cycle.label + ' is already queued. No second email was queued.';
  queue.appendRow([Utilities.getUuid(), new Date(), JSON.stringify({cycle:cycle, approval:approval || null,
    testEmail:cfg.testEmail || ''}), 'QUEUED', '']);
  return 'Queued for Tzipora’s account to send, usually within one minute. Check Renewal Email Log for delivery.';
}

function renewalOwnerMailOptions_(html) {
  if (renewalEffectiveEmail_() !== RENEWAL_OWNER_EMAIL) throw new Error('Renewal mail must run under Tzipora’s account.');
  return {htmlBody:html, name:'Tzipora Baer', replyTo:RENEWAL_OWNER_EMAIL};
}

/** Tzipora installs this trigger. Other accounts cannot send through it directly. */
function processOwnerRenewalMail() {
  renewalRequireBound_();
  if (!renewalOwnerReady_() || renewalEffectiveEmail_() !== RENEWAL_OWNER_EMAIL) return;
  for (var n = 0; n < 3; n++) {
    var request = claimOwnerRenewalRequest_();
    if (!request) break;
    try {
      if ((settings_().testEmail || '') !== request.payload.testEmail) throw new Error('Recipient test settings changed after this request was queued. Reopen the send menu.');
      var result = sendRenewalBatch_(request.payload.cycle, request.payload.approval);
      request.sheet.getRange(request.row, 4, 1, 2).setValues([['DONE', result]]);
    } catch (err) { request.sheet.getRange(request.row, 4, 1, 2).setValues([['NEEDS REVIEW', String(err.message || err)]]); }
  }
  for (var i = 0; i < 3; i++) {
    var summary = claimOwnerRenewalSummary_();
    if (!summary) break;
    try {
      var msg = renewalResponseSummary_(summary.label, summary.answers);
      GmailApp.sendEmail(RENEWAL_TO.join(','), msg.subject, msg.body, renewalOwnerMailOptions_(msg.html));
      summary.sheet.getRange(summary.row, 11).setValue('SENT');
    } catch (err) { summary.sheet.getRange(summary.row, 11).setValue('NEEDS REVIEW'); console.error('Renewal summary failed: ' + String(err.stack || err)); }
  }
  PropertiesService.getScriptProperties().setProperty('RENEWAL_OWNER_LAST_RUN', new Date().toISOString());
}

function claimOwnerRenewalRequest_() {
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var sheet = renewalOwnerQueue_(), values = sheet.getLastRow() > 1 ? sheet.getRange(2, 1, sheet.getLastRow() - 1, 5).getValues() : [];
    for (var i = 0; i < values.length; i++) {
      if (values[i][3] !== 'QUEUED') continue;
      sheet.getRange(i + 2, 4).setValue('PROCESSING'); SpreadsheetApp.flush();
      return {sheet:sheet, row:i + 2, payload:JSON.parse(values[i][2])};
    }
    return null;
  } finally { lock.releaseLock(); }
}

function claimOwnerRenewalSummary_() {
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var sheet = renewalReviewSheet_(), values = sheet.getLastRow() > 1 ? sheet.getRange(2, 1, sheet.getLastRow() - 1, 11).getValues() : [];
    for (var i = 0; i < values.length; i++) {
      var r = values[i];
      if (r[7] !== 'SUBMITTED' || r[10] !== 'QUEUED' || r[6]) continue;
      sheet.getRange(i + 2, 11).setValue('SENDING'); SpreadsheetApp.flush();
      var target = isDate_(r[1]) ? Utilities.formatDate(r[1], RENEWAL_ZONE, 'yyyy-MM') : String(r[1]);
      return {sheet:sheet, row:i + 2, label:Utilities.formatDate(new Date(target + '-01T12:00:00Z'), 'UTC', 'MMMM yyyy'), answers:JSON.parse(r[9])};
    }
    return null;
  } finally { lock.releaseLock(); }
}
