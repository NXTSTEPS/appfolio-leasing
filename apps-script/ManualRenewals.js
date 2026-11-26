/** The menu and the visible sheet button share the same confirmation and history. */
function renewalLastDelivery_(test) {
  var sheet = renewalSS_().getSheetByName(RENEWAL_LOG);
  if (!sheet || sheet.getLastRow() < 2) return null;
  var values = sheet.getRange(2, 1, sheet.getLastRow() - 1, RENEWAL_LOG_HEADERS.length).getValues();
  var latest = null;
  values.forEach(function (r, i) {
    var state = String(r[2] || ''), isTest = /^TEST /.test(state);
    if (isTest !== test || !/^(TEST )?(SENT|SENDING|NEEDS REVIEW)$/.test(state)) return;
    var when = asDate_(r[0]);
    if (!when || isNaN(when.getTime())) return;
    if (!latest || when.getTime() >= latest.when) latest = {when:when.getTime(), state:state,
      fingerprint:[i + 2, when.getTime(), String(r[1]), state].join('|')};
  });
  return latest;
}

function renewalSendModel_(cycle, cfg, rows, latest, now) {
  var stamp = latest ? Utilities.formatDate(new Date(latest.when), RENEWAL_ZONE, 'MMM d, yyyy h:mm a') + ' Eastern' : '';
  var recent = latest && now - latest.when <= 5 * 86400000;
  var uncertain = latest && !/^(TEST )?SENT$/.test(latest.state);
  return {label:cycle.label, count:rows.length, to:cfg.testEmail || RENEWAL_REQUEST_TO.join(', '), test:!!cfg.testEmail,
    lastText:latest ? 'Last renewal email run: ' + stamp + '.' : 'No previous renewal email is recorded.',
    warning:uncertain ? 'The previous send needs checking (' + latest.state + '). Sending again could create a duplicate. Cancel to check the log, or choose Send anyway.' :
      recent ? 'A renewal email was already sent within the past five days. Cancel to avoid a duplicate, or choose Send anyway.' : '',
    expectedLatest:latest ? latest.fingerprint : ''};
}

function showRenewalSendConfirmation_() {
  var cycle = renewalCycle_(new Date()), cfg = settings_(), rows = renewalCandidates_(cycle), ui = SpreadsheetApp.getUi();
  if (!rows.length) { ui.alert('No eligible leases expire in ' + cycle.label + '. No email sent.'); return; }
  var latest = renewalLastDelivery_(!!cfg.testEmail), model = renewalSendModel_(cycle, cfg, rows, latest, Date.now());
  var token = Utilities.getUuid() + Utilities.getUuid();
  CacheService.getUserCache().put('RENEWAL_CONFIRM_' + token, JSON.stringify({target:cycle.target,
    expectedLatest:model.expectedLatest, testEmail:cfg.testEmail || ''}), 900);
  model.token = token;
  var json = JSON.stringify(model).replace(/</g, '\\u003c').replace(/>/g, '\\u003e').replace(/&/g, '\\u0026');
  var html = HtmlService.createHtmlOutputFromFile('RenewalSend').getContent().replace('__RENEWAL_SEND_MODEL__', function () { return json; });
  ui.showModalDialog(HtmlService.createHtmlOutput(html).setWidth(560).setHeight(model.warning ? 540 : 450), 'Send renewal review');
}

function sendRenewalReviewConfirmed(token) {
  renewalRequireBound_();
  if (!/^[a-f0-9-]{72}$/i.test(String(token || ''))) throw new Error('Reopen Send renewal review to confirm.');
  var cache = CacheService.getUserCache(), key = 'RENEWAL_CONFIRM_' + token, value = cache.get(key);
  if (!value) throw new Error('This confirmation expired or was already used. Reopen Send renewal review.');
  cache.remove(key);
  var approval = JSON.parse(value), cycle = renewalCycle_(new Date()), cfg = settings_();
  if (cycle.target !== approval.target || (cfg.testEmail || '') !== approval.testEmail)
    throw new Error('The month or recipient settings changed. Reopen Send renewal review.');
  return sendRenewalBatch_(cycle, {manual:true, expectedLatest:approval.expectedLatest});
}

function installRenewalSendButton() {
  renewalRequireBound_();
  var sheet = renewalSS_().getSheetByName(TAB.tracker), title = 'Send renewal review';
  var existing = sheet.getImages().filter(function (image) { return image.getAltTextTitle() === title; });
  var image = existing[0];
  if (!image) image = sheet.insertImage(Utilities.newBlob(Utilities.base64Decode(RENEWAL_BUTTON_PNG_), 'image/png', 'renewal-send.png'), 2, 1, 4, 30);
  image.setAltTextTitle(title).setAltTextDescription('Generate and email the renewal review to Jacob and Tzipora; warns if sent within five days.')
    .assignScript('sendRenewalQuestionsNow').setWidth(240).setHeight(40);
  sheet.setRowHeight(1, Math.max(sheet.getRowHeight(1), 78));
  sheet.getRange(1, 1, 1, TRACKER_HEADERS.length).setVerticalAlignment('top');
  Logger.log('Visible Send renewal review button installed on Lease Tracker. No email sent.');
}

var RENEWAL_BUTTON_PNG_ = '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';
