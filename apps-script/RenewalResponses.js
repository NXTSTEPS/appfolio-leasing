/** Scoped review links; opening an email never saves a decision or sends a summary. */
var RENEWAL_SPREADSHEET_ID = '1C-MwG7RLXeIjPb1-Z1FkXMmsJBQb8c1CMC4jHdnfoI4';
var RENEWAL_BATCH_TAB = 'Renewal Reviews';
var RENEWAL_BATCH_HEADERS = ['Batch ID', 'Expiration month', 'Month label', 'Token hash', 'Link expires',
  'Properties JSON', 'Test recipient', 'State', 'Submitted on', 'Decisions JSON', 'Summary state'];
var RENEWAL_RESPONSE_HEADERS = ['Renewal decision', 'Renewal monthly rent', 'Renewal response on', 'Renewal review ID'];

function renewalSS_() { return SpreadsheetApp.openById(RENEWAL_SPREADSHEET_ID); }

/** Public menu/trigger callbacks must not be callable through an anonymous HTML-service RPC. */
function renewalRequireBound_() {
  var ss = SpreadsheetApp.getActive();
  if (!ss || ss.getId() !== RENEWAL_SPREADSHEET_ID) throw new Error('Open Leasing Tracker to use this action.');
}

function renewalTable_(name) {
  var sheet = renewalSS_().getSheetByName(name);
  if (!sheet || sheet.getLastRow() < 2) return [];
  var values = sheet.getDataRange().getValues(), headers = values.shift().map(key_);
  return values.map(function (r) { var out = {}; headers.forEach(function (h, i) { out[h] = r[i]; }); return out; });
}

function renewalReviewSheet_() {
  var ss = renewalSS_(), sheet = ss.getSheetByName(RENEWAL_BATCH_TAB);
  if (!sheet) {
    sheet = ss.insertSheet(RENEWAL_BATCH_TAB);
    sheet.getRange(1, 1, 1, RENEWAL_BATCH_HEADERS.length).setValues([RENEWAL_BATCH_HEADERS]).setFontWeight('bold');
    sheet.setFrozenRows(1);
    sheet.hideSheet();
  }
  return sheet;
}

function renewalSchema_() {
  var sheet = renewalSS_().getSheetByName(TAB.tracker);
  if (!sheet) throw new Error('Lease Tracker tab is missing.');
  var width = TRACKER_HEADERS.length;
  if (sheet.getMaxColumns() < width) sheet.insertColumnsAfter(sheet.getMaxColumns(), width - sheet.getMaxColumns());
  var actual = sheet.getRange(1, 1, 1, width).getDisplayValues()[0];
  RENEWAL_RESPONSE_HEADERS.forEach(function (name, i) {
    var index = 21 + i;
    if (actual[index] && actual[index] !== name) throw new Error('Column ' + (index + 1) + ' is already used: ' + actual[index]);
  });
  sheet.getRange(1, 22, 1, 4).setValues([RENEWAL_RESPONSE_HEADERS]).setFontWeight('bold');
  sheet.setColumnWidth(22, 150); sheet.setColumnWidth(23, 170); sheet.setColumnWidth(24, 175);
  var height = Math.max(1, sheet.getMaxRows() - 1);
  sheet.getRange(2, 22, height, 1).setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['Yes', 'No'], true).setAllowInvalid(false).build());
  sheet.getRange(2, 23, height, 1).setNumberFormat('$#,##0.00');
  sheet.getRange(2, 24, height, 1).setNumberFormat('mmm d, yyyy h:mm AM/PM');
  return sheet;
}

function renewalWebUrl_() {
  var url = PropertiesService.getScriptProperties().getProperty('WEB_APP_URL') || '';
  if (!WEB_APP_URL_RE.test(url)) throw new Error('The deployed web app URL is missing. Connect the PC bridge first.');
  return url;
}

function renewalLeaseKey_(r) { return renewalUnitKey_(r.unit) + '|' + r.end; }

function renewalTrackerMatches_(rows, r) {
  var matches = [];
  rows.forEach(function (row, index) {
    var date = asDate_(row[C.oldEnd]);
    if (renewalUnitKey_(row[C.unit]) === renewalUnitKey_(r.unit) && date &&
        Utilities.formatDate(date, RENEWAL_ZONE, 'yyyy-MM-dd') === r.end) matches.push(index);
  });
  return matches;
}

function createRenewalReviewBatch_(cycle, candidates, cfg) {
  var sheet = renewalSchema_(), tracker = trackerRows_(sheet);
  var rows = candidates.map(function (r) {
    var item = {unit:r.unit, owner:r.owner, end:r.end};
    var matches = renewalTrackerMatches_(tracker, r);
    if (matches.length > 1) throw new Error('Duplicate tracker rows for ' + r.unit + '. Resolve them before sending the review.');
    item.base = matches.length ? tracker[matches[0]].slice(21, 25).map(function (v) { return isDate_(v) ? v.toISOString() : String(v || ''); }) : ['', '', '', ''];
    return item;
  });
  var serialized = JSON.stringify(rows);
  if (serialized.length > 40000) throw new Error('Too many leases in one review. Split this review before sending.');
  var id = Utilities.getUuid(), secret = Utilities.getUuid() + Utilities.getUuid();
  var token = id + '.' + secret;
  var record = [id, cycle.target, cycle.label, sha256Hex_(token), new Date(Date.now() + 60 * 86400000).toISOString(),
    serialized, cfg.testEmail || '', 'OPEN', '', '', ''];
  // Sheets otherwise interprets "December 2026" and "2026-12" as dates.
  var reviews = renewalReviewSheet_(), nextRow = reviews.getLastRow() + 1;
  reviews.getRange(nextRow, 1, 1, record.length).setNumberFormat('@').setValues([record]);
  return {url:renewalWebUrl_() + '?page=renewals&token=' + encodeURIComponent(token), id:id};
}

function findRenewalReview_(token) {
  token = String(token || '');
  if (!/^[a-f0-9-]{36}\.[a-f0-9-]{72}$/i.test(token)) throw new Error('This review link is invalid. Open the link from your renewal email.');
  var id = token.split('.')[0], sheet = renewalSS_().getSheetByName(RENEWAL_BATCH_TAB);
  var values = sheet && sheet.getLastRow() > 1 ? sheet.getRange(2, 1, sheet.getLastRow() - 1, RENEWAL_BATCH_HEADERS.length).getValues() : [];
  for (var i = 0; i < values.length; i++) {
    var r = values[i];
    if (r[0] !== id) continue;
    if (!safeEqual_(sha256Hex_(token), String(r[3]))) break;
    if (Date.now() > new Date(r[4]).getTime()) throw new Error('This review link has expired. Ask the leasing team for a new review.');
    if (isDate_(r[1])) r[1] = Utilities.formatDate(r[1], RENEWAL_ZONE, 'yyyy-MM');
    r[1] = String(r[1]);
    r[2] = Utilities.formatDate(new Date(r[1] + '-01T12:00:00Z'), 'UTC', 'MMMM yyyy');
    return {sheet:sheet, index:i + 2, record:r, rows:JSON.parse(r[5]), token:token};
  }
  throw new Error('This review link is invalid. Open the link from your renewal email.');
}

function renewalPageHtml_(model) {
  var json = JSON.stringify(model).replace(/</g, '\\u003c').replace(/>/g, '\\u003e')
    .replace(/&/g, '\\u0026').replace(/\u2028/g, '\\u2028').replace(/\u2029/g, '\\u2029');
  return HtmlService.createHtmlOutputFromFile('RenewalReview').getContent().replace('__RENEWAL_BOOTSTRAP__', function () { return json; });
}

function renewalReviewPage_(token, message, error) {
  try {
    var batch = findRenewalReview_(token), r = batch.record;
    var answers = r[9] ? JSON.parse(r[9]) : [];
    var rows = batch.rows.map(function (item, i) {
      return {unit:item.unit, owner:item.owner, end:fmt_(item.end),
        decision:answers[i] ? answers[i].decision : '', amount:answers[i] ? answers[i].amount : '', notes:answers[i] ? (answers[i].notes || '') : ''};
    });
    var closed = r[7] === 'SUBMITTED';
    var savedMessage = closed ? (r[10] === 'QUEUED' ? 'Decisions saved to Lease Tracker. The summary is queued for Tzipora’s account to send, usually within one minute.' : r[10] === 'SENT' ? 'Decisions saved to Lease Tracker. The summary was emailed to Jacob and Tzipora.' :
      'Decisions saved to Lease Tracker. Summary delivery needs checking; please contact the leasing team.') : '';
    return HtmlService.createHtmlOutput(renewalPageHtml_({label:r[2], rows:rows, token:token,
      action:renewalWebUrl_(), closed:closed, message:message || savedMessage, error:!!error,
      preview:false, test:!!r[6], senderAuthorized:renewalOwnerReady_(),
      senderLastRun:PropertiesService.getScriptProperties().getProperty('RENEWAL_OWNER_LAST_RUN') || ''})).setTitle('Review lease renewals · Westmarq').addMetaTag('viewport', 'width=device-width, initial-scale=1');
  } catch (err) { return renewalReviewError_(err.message); }
}

function renewalReviewError_(message) {
  return HtmlService.createHtmlOutput('<!doctype html><html><head><meta name="referrer" content="no-referrer"></head>' +
    '<body style="font-family:Arial;background:#f4f6f9;padding:40px"><main style="max-width:600px;margin:auto;background:white;padding:32px;border-radius:12px">' +
    '<h1 style="color:#1f3864">Lease renewal review</h1><p>' + esc_(message) + '</p></main></body></html>').setTitle('Lease renewal review');
}

function renewalValidatedAnswers_(batch, params) {
  return batch.rows.map(function (r, i) {
    var decision = String(params['decision_' + i] || ''), amount = String(params['rent_' + i] || '').trim();
    if (decision !== 'Yes' && decision !== 'No') throw new Error('Choose Yes or No for ' + r.unit + '.');
    if (decision === 'Yes' && (!/^\d+(\.\d{1,2})?$/.test(amount) || Number(amount) <= 0 || Number(amount) > 1000000))
      throw new Error('Enter a valid monthly rent for ' + r.unit + '.');
    var notes = decision === 'No' ? String(params['notes_' + i] || '').trim() : '';
    if (notes.length > 1000) throw new Error('Keep notes under 1,000 characters for ' + r.unit + '.');
    var answer = {unit:r.unit, owner:r.owner, end:r.end, decision:decision, amount:decision === 'Yes' ? Number(amount) : ''};
    if (notes) answer.notes = notes;
    return answer;
  });
}

/** Legacy POST links retain compatibility; new pages save without navigating away. */
function submitRenewalReview_(params) {
  try {
    var receipt = saveRenewalReview(params);
    return renewalReviewPage_(params.token, receipt.message, !receipt.saved && !receipt.test);
  } catch (err) { return renewalReviewPage_(params.token, err.message, true); }
}

function renewalResponseValue_(answer) { return answer.decision === 'Yes' ? answer.amount : (answer.notes || ''); }

function renewalSaveReceipt_(batch) {
  var r = batch.record, state = r[10];
  var message = 'Decisions saved to Lease Tracker. ' + (state === 'SENT' ?
    'The summary was emailed to Jacob and Tzipora.' : state === 'QUEUED' ?
    'The summary is queued for Tzipora to send, usually within one minute.' :
    'The summary email needs checking. Your decisions are saved; contact the leasing team.');
  return {saved:true, batchId:String(r[0]), count:batch.rows.length, summaryState:String(state), message:message};
}

/** Public RPC is authorized only by the scoped, expiring emailed review token. */
function saveRenewalReview(params) {
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var batch = findRenewalReview_(params.token), record = batch.record;
    if (record[7] === 'SUBMITTED') return renewalSaveReceipt_(batch);
    var answers = renewalValidatedAnswers_(batch, params);
    if (record[6]) {
      return {saved:false, test:true, message:'Test review validated. No tracker data was changed and no summary was emailed.'};
    }
    if (record[7] === 'SAVING' && record[9] !== JSON.stringify(answers))
      throw new Error('An interrupted save exists. Reload this link to recover the original answers before retrying.');
    var current = renewalCandidates_({target:record[1]}), live = {};
    current.forEach(function (r) { live[renewalLeaseKey_(r)] = r; });
    var sheet = renewalSS_().getSheetByName(TAB.tracker), tracker = trackerRows_(sheet), stamp = new Date();
    // Validate the entire batch before making any spreadsheet changes.
    answers.forEach(function (answer, i) {
      if (!live[renewalLeaseKey_(answer)]) throw new Error(answer.unit + ': the lease dates or status changed. Ask for a refreshed review.');
      var matches = renewalTrackerMatches_(tracker, answer);
      if (matches.length > 1) throw new Error(answer.unit + ': duplicate tracker rows need checking.');
      var row = matches.length ? tracker[matches[0]] : null;
      var before = row ? row.slice(21, 25).map(function (v) { return isDate_(v) ? v.toISOString() : String(v || ''); }) : ['', '', '', ''];
      if (row && String(row[24]) === record[0]) return; // Recover a previous interrupted write without overwriting it.
      if (JSON.stringify(before) !== JSON.stringify(batch.rows[i].base)) throw new Error(answer.unit + ': a renewal decision changed since this review was sent. Ask for a refreshed review.');
    });
    // Journal answers first so an interrupted write can resume with exactly the same decisions.
    record[7] = 'SAVING'; record[8] = stamp.toISOString(); record[9] = JSON.stringify(answers);
    batch.sheet.getRange(batch.index, 1, 1, record.length).setValues([record]);
    SpreadsheetApp.flush();
    answers.forEach(function (answer) {
      var matches = renewalTrackerMatches_(tracker, answer), index;
      if (matches.length) index = matches[0];
      else {
        var row = blankTrackerRow_(); row[C.status] = 'Renewal due'; row[C.unit] = answer.unit;
        row[C.oldEnd] = asDate_(answer.end); row[C.owner] = answer.owner;
        index = tracker.length; tracker.push(row);
        sheet.getRange(index + 2, 1, 1, row.length).setValues([row]);
      }
      var response = [answer.decision, answer.decision === 'Yes' ? answer.amount : '', stamp, record[0]];
      sheet.getRange(index + 2, 22, 1, 4).setValues([response]);
      // Rich text stores notes literally, even when they start with an equals sign.
      if (answer.decision === 'No' && answer.notes)
        sheet.getRange(index + 2, 23).setRichTextValue(SpreadsheetApp.newRichTextValue().setText(answer.notes).build());
      response[1] = renewalResponseValue_(answer);
      tracker[index] = tracker[index].slice();
      response.forEach(function (v, i) { tracker[index][21 + i] = v; });
    });
    SpreadsheetApp.flush();
    var persisted = trackerRows_(sheet);
    answers.forEach(function (answer) {
      var matches = renewalTrackerMatches_(persisted, answer), row = matches.length === 1 ? persisted[matches[0]] : null;
      if (!row || row[21] !== answer.decision || String(row[22]) !== String(renewalResponseValue_(answer)) || row[24] !== record[0])
        throw new Error('Save could not be verified for ' + answer.unit + '. Your answers are retained; please retry.');
    });
    record[7] = 'SUBMITTED'; record[8] = stamp.toISOString(); record[9] = JSON.stringify(answers); record[10] = renewalOwnerReady_() ? 'QUEUED' : 'SENDING';
    batch.sheet.getRange(batch.index, 1, 1, record.length).setValues([record]);
    SpreadsheetApp.flush();
    if (record[10] === 'QUEUED') return renewalSaveReceipt_(batch);
    try {
      var summary = renewalResponseSummary_(record[2], answers);
      // No CC/BCC and no owner/session-derived recipients.
      GmailApp.sendEmail(RENEWAL_TO.join(','), summary.subject, summary.body, {htmlBody:summary.html, name:'Westmarq'});
      batch.sheet.getRange(batch.index, 11).setValue('SENT');
    } catch (err) {
      batch.sheet.getRange(batch.index, 11).setValue('NEEDS REVIEW');
      record[10] = 'NEEDS REVIEW';
      console.error('Renewal summary failed for batch ' + record[0] + ': ' + String(err.stack || err));
      return renewalSaveReceipt_(batch);
    }
    record[10] = 'SENT';
    return renewalSaveReceipt_(batch);
  } catch (err) {
    console.error('Renewal save failed: ' + String(err.stack || err));
    throw err;
  } finally { lock.releaseLock(); }
}

function renewalResponseSummary_(label, answers) {
  var yes = answers.filter(function (r) { return r.decision === 'Yes'; }).length;
  var html = '<div style="font:15px Arial;color:#202c3c;max-width:760px;margin:auto">' +
    '<div style="padding:24px;background:#1f3864;color:white"><h2 style="margin:0 0 8px">Renewal decisions saved</h2>' + esc_(label) + '</div>' +
    '<div style="padding:24px"><p>Hi Jacob and Tzipora,</p><p>The following decisions were saved to Lease Tracker.</p>' +
    '<p><b>' + yes + ' renewals</b> &middot; <b>' + (answers.length - yes) + ' non-renewals</b></p>';
  var plain = 'Renewal decisions saved — ' + label + '\n\n', last = null;
  answers.forEach(function (r) {
    if (last !== r.owner) {
      if (last !== null) html += '</table>';
      html += '<h3 style="color:#1f3864">' + esc_(r.owner) + '</h3><table style="width:100%;border-collapse:collapse"><tr style="background:#eef2f6">' +
        '<th style="text-align:left;padding:10px">Property</th><th style="text-align:left;padding:10px">Renew?</th><th style="text-align:left;padding:10px">New monthly rent / Notes</th></tr>';
      plain += '\nOwner: ' + r.owner + '\n'; last = r.owner;
    }
    var rent = r.decision === 'Yes' ? usd_(r.amount) : (r.notes || '—');
    html += '<tr><td style="padding:10px;border-bottom:1px solid #eee">' + esc_(r.unit) + '</td><td style="padding:10px;border-bottom:1px solid #eee">' +
      r.decision + '</td><td style="padding:10px;border-bottom:1px solid #eee">' + esc_(rent) + '</td></tr>';
    plain += r.unit + ' | Renew: ' + r.decision + (r.decision === 'Yes' ? ' | New monthly rent: ' : ' | Notes: ') + rent + '\n';
  });
  if (last !== null) html += '</table>';
  html += '<p style="color:#66768a;font-size:13px">These are internal leasing instructions. AppFolio leases and tenant notices have not been sent or changed.</p></div></div>';
  return {subject:label + ' renewal decisions — summary', html:html, body:plain};
}

function previewRenewalReviewPage() {
  renewalRequireBound_();
  var cycle = renewalCycle_(new Date()), rows = renewalCandidates_(cycle);
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(renewalPageHtml_({label:cycle.label,
    rows:rows, preview:true, closed:false})).setWidth(1000).setHeight(720), 'Review renewals — preview only');
}

/** Installs the schema and schedule, without sending a renewal email. */
function activateRenewalReview() {
  renewalRequireBound_();
  renewalWebUrl_(); renewalSchema_(); renewalReviewSheet_();
  var result = enableLeaseRenewals();
  result.reviewPage = 'Ready';
  result.previewProperties = renewalCandidates_(renewalCycle_(new Date())).length;
  Logger.log(JSON.stringify(result));
  return result;
}

/** Editor smoke test: creates a sample-only link; submissions cannot write or email. */
function createRenewalReviewTest() {
  renewalRequireBound_();
  var cycle = renewalCycle_(new Date());
  var review = createRenewalReviewBatch_(cycle, [
    {unit:'123 Example Street — Unit 1', owner:'Sample Owner A', end:cycle.target + '-15'},
    {unit:'456 Sample Avenue — Unit 2', owner:'Sample Owner A', end:cycle.target + '-20'}
  ], {testEmail:'PREVIEW_ONLY'});
  Logger.log(review.url);
  return review.url;
}
