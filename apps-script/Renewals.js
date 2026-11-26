/** Monthly renewal decisions. Separate from tenant signature reminders and the PC bridge. */
var RENEWAL_TO = ['jacob@westmarq.com', 'tzipora@westmarq.com'];
var RENEWAL_ZONE = 'America/New_York';
var RENEWAL_LOG = 'Renewal Email Log';
var RENEWAL_LOG_HEADERS = ['When', 'Expiration month', 'Result', 'Properties', 'To', 'Detail'];

function renewalMenu_() {
  SpreadsheetApp.getUi().createMenu('Lease Renewals')
    .addItem('Authorize Tzipora as renewal sender', 'authorizeRenewalOwner')
    .addSeparator()
    .addItem('Preview next month’s renewal questions', 'previewRenewalQuestions')
    .addItem('Preview the Review renewals page', 'previewRenewalReviewPage')
    .addItem('Generate summary & send renewal review', 'sendRenewalQuestionsNow')
    .addSeparator()
    .addItem('Turn on monthly renewal emails', 'enableLeaseRenewals')
    .addItem('Turn off monthly renewal emails', 'disableLeaseRenewals')
    .addItem('Renewal automation status', 'leaseRenewalStatus')
    .addToUi();
}

// Pure calendar arithmetic: November 30 minus 10 days = November 20.
function renewalCycle_(date) {
  var parts = Utilities.formatDate(date, RENEWAL_ZONE, 'yyyy-MM-dd').split('-').map(Number);
  var year = parts[0], month = parts[1];
  var endDay = new Date(Date.UTC(year, month, 0)).getUTCDate();
  var target = new Date(Date.UTC(year, month, 1));
  return { today: parts.join('-'), year: year, month: month, day: parts[2], dueDay: endDay - 10,
    due: year + '-' + ('0' + month).slice(-2) + '-' + ('0' + (endDay - 10)).slice(-2),
    target: target.toISOString().slice(0, 7),
    label: Utilities.formatDate(target, 'UTC', 'MMMM yyyy') };
}

/** Idempotent installation; never sends an email while enabling. */
function enableLeaseRenewals() {
  renewalRequireBound_();
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var props = PropertiesService.getScriptProperties();
    ensureTab_(RENEWAL_LOG, RENEWAL_LOG_HEADERS);
    var existing = ScriptApp.getProjectTriggers().filter(function (t) {
      return t.getHandlerFunction() === 'leaseRenewalDaily';
    });
    if (!existing.length) ScriptApp.newTrigger('leaseRenewalDaily').timeBased()
      .everyDays(1).atHour(9).inTimezone(RENEWAL_ZONE).create();
    existing.slice(1).forEach(function (t) { ScriptApp.deleteTrigger(t); });
    if (props.getProperty('RENEWALS_ENABLED') !== 'YES') {
      var cycle = renewalCycle_(new Date());
      // Enabling after this month's send date starts with the next cycle, without a surprise late email.
      var first = cycle.day <= cycle.dueDay ? cycle.target :
        new Date(Date.UTC(cycle.year, cycle.month + 1, 1)).toISOString().slice(0, 7);
      props.setProperty('RENEWALS_FIRST_MONTH', first);
    }
    props.setProperty('RENEWALS_ENABLED', 'YES');
    var result = renewalStatus_();
    Logger.log(JSON.stringify(result));
    return result;
  } finally { lock.releaseLock(); }
}

function disableLeaseRenewals() {
  renewalRequireBound_();
  PropertiesService.getScriptProperties().setProperty('RENEWALS_ENABLED', 'NO');
  ScriptApp.getProjectTriggers().filter(function (t) { return t.getHandlerFunction() === 'leaseRenewalDaily'; })
    .forEach(function (t) { ScriptApp.deleteTrigger(t); });
  SpreadsheetApp.getUi().alert('Monthly renewal emails are off.');
}

function renewalStatus_() {
  var props = PropertiesService.getScriptProperties();
  return { enabled: props.getProperty('RENEWALS_ENABLED') === 'YES',
    triggers: ScriptApp.getProjectTriggers().filter(function (t) { return t.getHandlerFunction() === 'leaseRenewalDaily'; }).length,
    firstExpirationMonth: props.getProperty('RENEWALS_FIRST_MONTH') || '',
    schedule: '10 days before month-end, 9–10 AM America/New_York',
    sender: renewalOwnerReady_() ? RENEWAL_OWNER_EMAIL : 'Owner authorization pending',
    recipients: RENEWAL_REQUEST_TO.join(', '), testMode: !!settings_().testEmail };
}

function leaseRenewalStatus() {
  renewalRequireBound_();
  SpreadsheetApp.getUi().alert(JSON.stringify(renewalStatus_(), null, 2));
}

function leaseRenewalDaily() {
  renewalRequireBound_();
  var props = PropertiesService.getScriptProperties();
  var cycle = renewalCycle_(new Date());
  if (renewalOwnerReady_() && renewalEffectiveEmail_() !== RENEWAL_OWNER_EMAIL) return;
  if (props.getProperty('RENEWALS_ENABLED') !== 'YES' || cycle.day < cycle.dueDay ||
      cycle.target < (props.getProperty('RENEWALS_FIRST_MONTH') || '9999-99')) return;
  // Daily check supports short outages; the month reservation prevents repeated sends.
  return sendRenewalBatch_(cycle);
}

function renewalUnitKey_(unit) {
  // Keep the entire address and unit; the legacy normalize_ truncates street names.
  return collapse_(unit).toLowerCase().replace(/\s+/g, ' ');
}

/** Detail report is authoritative; current tenants and tracker fill gaps in that report. */
function renewalCandidates_(cycle) {
  var rows = trackerRows_(renewalSS_().getSheetByName(TAB.tracker)), ownerByUnit = {}, detailUnits = {}, tenantUnits = {}, byLease = {};
  rows.forEach(function (r) {
    if (r[C.owner]) ownerByUnit[renewalUnitKey_(r[C.unit])] = collapse_(r[C.owner]);
  });
  function add(unit, end, owner) {
    unit = collapse_(unit);
    end = asDate_(end);
    if (!unit || !end || isNaN(end.getTime())) return;
    var iso = Utilities.formatDate(end, RENEWAL_ZONE, 'yyyy-MM-dd');
    if (iso.slice(0, 7) !== cycle.target) return;
    var key = renewalUnitKey_(unit) + '|' + iso;
    if (!byLease[key]) byLease[key] = { unit: unit, end: iso,
      owner: collapse_(owner) || ownerByUnit[renewalUnitKey_(unit)] || 'Owner not listed' };
  }
  renewalTable_(TAB.leases).forEach(function (d) {
    var unit = pick_(d, ['Unit', 'Unit / Property', 'Property', 'Address']);
    if (!collapse_(unit)) return;
    detailUnits[renewalUnitKey_(unit)] = true;
    if (/^y/i.test(String(pick_(d, ['Month-to-month'])))) return;
    var status = collapse_(pick_(d, ['Status', 'Tenant Status'])).toLowerCase();
    if (status && !/^(current|active|eligible|renewed)$/.test(status)) return;
    add(unit, pick_(d, ['Lease Expires', 'Lease To', 'Lease End', 'Lease Expiration']), pick_(d, ['Owner']));
  });
  renewalTable_(TAB.tenants).forEach(function (t) {
    var unit = pick_(t, ['Unit', 'Property', 'Property Name', 'Address']);
    var key = renewalUnitKey_(unit);
    if (detailUnits[key]) return;
    var status = collapse_(pick_(t, ['Status', 'Tenant Status'])).toLowerCase();
    if (status && !/^(current|active|eligible|renewed)$/.test(status)) return;
    tenantUnits[key] = true;
    if (/^y/i.test(String(pick_(t, ['Month-to-month'])))) return;
    add(unit, pick_(t, ['Lease To', 'Lease End', 'LeaseTo', 'Lease Expiration']), pick_(t, ['Owner']));
  });
  rows.forEach(function (r) {
    var key = renewalUnitKey_(r[C.unit]);
    if (detailUnits[key] || tenantUnits[key]) return;
    if (['Renewal due', 'Out for signing', 'Ready to countersign'].indexOf(String(r[C.status])) < 0) return;
    add(r[C.unit], r[C.oldEnd], r[C.owner]);
  });
  return Object.keys(byLease).map(function (k) { return byLease[k]; }).sort(function (a, b) {
    return a.owner.localeCompare(b.owner) || a.unit.localeCompare(b.unit) || a.end.localeCompare(b.end);
  });
}

function renewalEmail_(cycle, rows, reviewUrl) {
  var body = '<p style="margin:0 0 14px">Dear Mr. Furst,</p>' +
    '<p style="margin:0 0 20px">The leases below expire in ' + esc_(cycle.label) +
    '. Please confirm whether we should offer a renewal for each property and, if so, the new monthly rent.</p>' +
    '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" bgcolor="#e6f1fb" style="background-color:#e6f1fb;border-radius:7px">' +
    '<tr><td style="padding:14px 18px;color:#0c447c;font-size:14px"><strong>Review all properties on one page.</strong><br>' +
    'Choose Yes or No and enter the new monthly rent. Save once to update the tracker and email the summary.</td></tr></table>' +
    '<p style="margin:20px 0">' + (reviewUrl ? '<a href="' + esc_(reviewUrl) + '" style="display:inline-block;padding:14px 22px;background-color:#1f3864;color:#ffffff;text-decoration:none;border-radius:7px;font-weight:bold">Review renewals</a>' : '<span style="display:inline-block;padding:14px 22px;background-color:#1f3864;color:#ffffff;border-radius:7px;font-weight:bold">Review renewals (preview)</span>') + '</p>';
  var lastOwner = null;
  rows.forEach(function (r) {
    if (r.owner !== lastOwner) {
      if (lastOwner !== null) body += '</table>';
      body += '<h3 style="font-size:16px;color:#1f3864;margin:25px 0 10px">Owner: ' + esc_(r.owner) + '</h3>' +
        '<table width="100%" cellspacing="0" cellpadding="0" style="border-collapse:collapse;font-size:14px">' +
        '<tr bgcolor="#eef2f6"><th align="left" style="padding:10px 12px">Property / Unit</th>' +
        '<th align="left" style="padding:10px 12px;width:120px">Lease expires</th></tr>';
      lastOwner = r.owner;
    }
    body += '<tr><td style="padding:13px 12px;border-bottom:1px solid #eef2f6">' + esc_(r.unit) +
      '</td><td style="padding:13px 12px;border-bottom:1px solid #eef2f6">' + esc_(fmt_(r.end)) + '</td></tr>';
  });
  if (lastOwner !== null) body += '</table>';
  else body += '<p>No eligible leases expire next month.</p>';
  body += '<p style="margin:23px 0 0">Best,<br>Tzipora Baer</p>';
  var html = '<!doctype html><html><head><meta charset="utf-8"></head><body style="margin:0;background-color:#f4f5f7">' +
    '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" bgcolor="#f4f5f7"><tr><td align="center" style="padding:24px 12px">' +
    '<!--[if mso]><table width="640"><tr><td><![endif]-->' +
    '<table role="presentation" width="640" cellspacing="0" cellpadding="0" bgcolor="#ffffff" style="width:100%;max-width:640px;border:1px solid #e3e4e8;border-radius:12px;font-family:Arial,Helvetica,sans-serif">' +
    '<tr><td bgcolor="#1f3864" style="background-color:#1f3864;padding:26px 30px;color:#ffffff;border-radius:12px 12px 0 0">' +
    '<div style="font-size:23px;font-weight:bold">Lease renewal decisions</div>' +
    '<div style="font-size:14px;color:#b9c4dc;margin-top:8px">Westmarq &middot; Leases expiring ' + esc_(cycle.label) + '</div></td></tr>' +
    '<tr><td style="padding:27px 30px;font-size:15px;line-height:1.65;color:#2c2c2a">' + body + '</td></tr>' +
    '<tr><td bgcolor="#f4f5f7" style="padding:15px 30px;font-size:12px;color:#888780;border-top:1px solid #e3e4e8">Leasing Tracker &middot; Monthly renewal review</td></tr>' +
    '</table><!--[if mso]></td></tr></table><![endif]--></td></tr></table></body></html>';
  var plain = 'Dear Mr. Furst,\n\nThe leases below expire in ' + cycle.label +
    '. Please confirm whether to offer a renewal and the new monthly rent for each property.\n\n';
  lastOwner = null;
  rows.forEach(function (r) {
    if (lastOwner !== r.owner) { plain += '\nOwner: ' + r.owner + '\n'; lastOwner = r.owner; }
    plain += r.unit + ' | Expires: ' + r.end + ' | Renew: Yes / No | New monthly rent: $_____\n';
  });
  return { subject: cycle.label + ' lease expirations — renewal decisions needed', html: html, body: plain + '\nBest,\nTzipora Baer' };
}

function previewRenewalQuestions() {
  renewalRequireBound_();
  var cycle = renewalCycle_(new Date()), rows = renewalCandidates_(cycle);
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(renewalEmail_(cycle, rows).html)
    .setWidth(760).setHeight(650), 'Renewal questions preview — ' + cycle.label);
}

function sendRenewalQuestionsNow() {
  renewalRequireBound_();
  showRenewalSendConfirmation_();
}

function sendRenewalBatch_(cycle, approval) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    if (renewalOwnerReady_() && renewalEffectiveEmail_() !== RENEWAL_OWNER_EMAIL) return enqueueOwnerRenewalRequest_(cycle, approval);
    var props = PropertiesService.getScriptProperties(), cfg = settings_();
    var test = !!cfg.testEmail;
    var key = 'RENEWALS_' + (test ? 'TEST_' : 'LIVE_') + cycle.target;
    var prior = props.getProperty(key);
    if (approval && approval.manual) {
      var latest = renewalLastDelivery_(test);
      if ((latest ? latest.fingerprint : '') !== approval.expectedLatest) {
        return 'No email sent: another renewal email ran while this confirmation was open. Reopen Send renewal review to check the updated warning.';
      }
    }
    if (prior && !(approval && approval.manual)) return 'No email sent: ' + cycle.label + ' already has a delivery record (' + prior + '). Check Renewal Email Log.';
    var rows = renewalCandidates_(cycle);
    if (!rows.length) return 'No eligible leases in ' + cycle.label + '. No email sent.';
    var review = createRenewalReviewBatch_(cycle, rows, cfg);
    var msg = renewalEmail_(cycle, rows, review.url), to = test ? cfg.testEmail : RENEWAL_REQUEST_TO.join(',');
    msg.body += '\nReview renewals: ' + review.url + '\n';
    var log = ensureTab_(RENEWAL_LOG, RENEWAL_LOG_HEADERS);
    // Reserve before contacting Gmail: ambiguous send failures require human review, never an automatic duplicate.
    props.setProperty(key, 'SENDING ' + new Date().toISOString());
    log.appendRow([new Date(), cycle.target, test ? 'TEST SENDING' : 'SENDING', rows.length, to, '']);
    var logRow = log.getLastRow();
    try {
      var options = renewalOwnerReady_() ? renewalOwnerMailOptions_(msg.html) : { htmlBody: msg.html, name: 'Westmarq' };
      options.replyTo = 'tzipora@westmarq.com';
      if (test) options.htmlBody = '<p style="padding:12px;background:#fff3cd">TEST MODE — intended recipients: ' + esc_(RENEWAL_REQUEST_TO.join(', ')) + '</p>' + options.htmlBody;
      GmailApp.sendEmail(to, (test ? '[TEST] ' : '') + msg.subject, msg.body, options);
      props.setProperty(key, 'SENT ' + new Date().toISOString());
      log.getRange(logRow, 3).setValue(test ? 'TEST SENT' : 'SENT');
      return (test ? 'Test email' : 'Renewal questions') + ' sent for ' + rows.length + ' properties to ' + to + '.';
    } catch (err) {
      props.setProperty(key, 'NEEDS REVIEW ' + new Date().toISOString());
      log.getRange(logRow, 3).setValue(test ? 'TEST NEEDS REVIEW' : 'NEEDS REVIEW');
      log.getRange(logRow, 6).setValue(String(err && err.message || err));
      throw err;
    }
  } finally { lock.releaseLock(); }
}

/** Read-only verification from the editor. Does not send or change tracker rows. */
function verifyLeaseRenewals() {
  renewalRequireBound_();
  var cycle = renewalCycle_(new Date()), rows = renewalCandidates_(cycle);
  var result = renewalStatus_();
  result.previewMonth = cycle.target;
  result.previewProperties = rows.length;
  result.owners = rows.reduce(function (out, r) { out[r.owner] = (out[r.owner] || 0) + 1; return out; }, {});
  result.sourceHeaders = {};
  [TAB.leases, TAB.tenants].forEach(function (name) {
    var sheet = SpreadsheetApp.getActive().getSheetByName(name);
    result.sourceHeaders[name] = sheet ? sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0] : [];
  });
  Logger.log(JSON.stringify(result));
  return result;
}
