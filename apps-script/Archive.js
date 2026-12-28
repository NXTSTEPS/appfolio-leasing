/**
 * Signed-lease archive: an add-on file. Code.gs is not changed.
 *
 * Moves a Lease Tracker row to the "Signed Leases" tab only when the lease is
 * really countersigned. Evidence: the row is "Fully executed" with its verification
 * recorded (or a hand-typed "Signed" row with no AppFolio lease ID), AND AppFolio's lease list
 * ("Data: Leases") shows that unit with the NEW lease dates (Lease Expires later
 * than the old lease end, or Last Lease Renewal on/after the new lease start).
 * AppFolio updates those only after the countersignature, so a cancelled lease,
 * or a month-to-month row that ended, stays on the tracker.
 *
 *   previewSignedArchive()        lists what would move and why the rest stay; changes nothing
 *   archiveSignedLeases()         moves the confirmed rows
 *   installSignedArchiveTrigger() run once: archives every night
 */
var ARCHIVE = {
  tracker: 'Lease Tracker',
  leases: 'Data: Leases',
  archive: 'Signed Leases',
  keepDays: 7,   // a finished row stays this many days so it still appears in the summary's "Execution verified in the last 7 days"
  hour: 22       // nightly run, away from the 9 AM bridge sync
};

function previewSignedArchive() { return archiveSigned_(false); }
function archiveSignedLeases() { return archiveSigned_(true); }

function installSignedArchiveTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'archiveSignedLeases') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('archiveSignedLeases').timeBased().everyDays(1).atHour(ARCHIVE.hour).create();
  Logger.log('Nightly signed-lease archive installed (runs around ' + ARCHIVE.hour + ':00).');
}

function archiveSigned_(move) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(60000)) { Logger.log('Another run of this sheet\'s scripts is busy; nothing done. Try again in a few minutes.'); return []; }
  try {
    var ss = SpreadsheetApp.getActive();
    var tracker = ss.getSheetByName(ARCHIVE.tracker);
    if (!tracker || tracker.getLastRow() < 2) { Logger.log('No rows on "' + ARCHIVE.tracker + '".'); return []; }
    var width = tracker.getLastColumn();
    var all = tracker.getRange(1, 1, tracker.getLastRow(), width).getValues();
    var head = all[0];
    var col = {
      status: arcCol_(head, ['status']),
      unit: arcCol_(head, ['unit / property', 'unit', 'property']),
      signed: arcCol_(head, ['signed on']),
      notes: arcCol_(head, ['notes']),
      newStart: arcCol_(head, ['new lease start']),
      oldEnd: arcCol_(head, ['old lease end'])
    };
    var missing = ['status', 'unit', 'signed', 'notes'].filter(function (k) { return col[k] < 0; });
    if (missing.length || (col.newStart < 0 && col.oldEnd < 0)) {
      Logger.log('Lease Tracker is missing a column this needs (' + (missing.join(', ') || 'New lease start / Old lease end') + '). Nothing moved.');
      return [];
    }
    var leases = arcLeaseIndex_(ss);
    if (!leases) { Logger.log('"' + ARCHIVE.leases + '" tab or its Unit / Lease Expires / Last Lease Renewal columns not found, so no lease can be confirmed. Nothing moved.'); return []; }

    var today = new Date(); today.setHours(0, 0, 0, 0);
    var lines = [], moveIdx = [];
    for (var i = 1; i < all.length; i++) {
      var r = all[i];
      var status = String(r[col.status]).trim();
      if (status !== 'Signed' && status !== 'Fully executed') continue;
      var unit = String(r[col.unit]);
      var why = arcKeepReason_(r, col, leases, today);
      if (why) { lines.push('KEEP  ' + unit + ': ' + why); continue; }
      lines.push((move ? 'MOVED ' : 'WOULD MOVE ') + unit);
      moveIdx.push(i);
    }

    if (move && moveIdx.length) {
      var arch = ss.getSheetByName(ARCHIVE.archive);
      if (!arch) {
        arch = ss.insertSheet(ARCHIVE.archive);
      }
      arcAppend_(arch, head, moveIdx.map(function (k) { return all[k]; }), today);
      // Delete from the bottom up so earlier row numbers stay valid.
      for (var j = moveIdx.length - 1; j >= 0; j--) tracker.deleteRow(moveIdx[j] + 1);
    }
    Logger.log((move ? 'Archive run' : 'PREVIEW (nothing changed)') + ': ' + moveIdx.length + ' row(s) ' +
               (move ? 'moved to "' + ARCHIVE.archive + '"' : 'would move') + '\n' + (lines.join('\n') || 'No finished rows.'));
    return lines;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Copies rows into the archive by column name, so a column added to the tracker later
 * never shifts older archive columns. New columns go at the end of the archive.
 */
function arcAppend_(arch, head, rows, today) {
  var seen = {};
  var names = head.map(function (h, i) {
    var name = String(h).trim() || 'Column ' + (i + 1);
    if (seen[name]) name += ' (' + (i + 1) + ')';
    seen[name] = true;
    return name;
  }).concat(['Archived on']);
  var last = arch.getLastRow() ? arch.getLastColumn() : 0;
  var archHead = last ? arch.getRange(1, 1, 1, last).getValues()[0].map(function (h) { return String(h).trim(); }) : [];
  names.forEach(function (n) { if (archHead.indexOf(n) < 0) archHead.push(n); });
  var width = archHead.length;
  if (arch.getMaxColumns() < width) arch.insertColumnsAfter(arch.getMaxColumns(), width - arch.getMaxColumns());
  if (width > last) {
    arch.getRange(1, 1, 1, width).setValues([archHead]).setFontWeight('bold');
    arch.setFrozenRows(1);
  }
  var out = rows.map(function (r) {
    var values = r.concat([today]);
    var line = archHead.map(function () { return ''; });
    names.forEach(function (n, i) { line[archHead.indexOf(n)] = values[i]; });
    return line;
  });
  arch.getRange(arch.getLastRow() + 1, 1, out.length, width).setValues(out);
}

/** Returns '' when the row is confirmed countersigned and old enough to move; otherwise why it stays. */
function arcKeepReason_(r, col, leases, today) {
  var notes = String(r[col.notes] || '').toLowerCase();
  if (notes.indexOf('month-to-month ended') >= 0) return 'month-to-month that ended (not a countersigned lease)';
  var executed = String(r[col.status]).trim() === 'Fully executed';
  if (executed && !verifiedLeaseExecution_(r)) return 'marked Fully executed without a matching verification';
  if (!executed && String(r[C.docId] || '').trim()) return 'AppFolio lease not verified yet (AppFolio Tools > Verify execution for selected lease)';
  var signedOn = arcDate_(executed ? r[C.verifiedAt] : r[col.signed]);
  if (!signedOn) return 'no "Signed on" date';
  var age = Math.floor((today.getTime() - signedOn.getTime()) / 86400000);
  if (age < ARCHIVE.keepDays) return 'signed ' + age + ' day(s) ago; moves after ' + ARCHIVE.keepDays;
  var newStart = col.newStart >= 0 ? arcDate_(r[col.newStart]) : null;
  var oldEnd = col.oldEnd >= 0 ? arcDate_(r[col.oldEnd]) : null;
  if (!newStart && !oldEnd) return 'no New lease start / Old lease end to check against AppFolio';
  var found = leases[arcNorm_(r[col.unit])];
  if (!found) return 'unit not found in "' + ARCHIVE.leases + '" (check the address spelling)';
  var confirmed = found.some(function (l) {
    return (newStart && l.from && l.from.getTime() >= newStart.getTime()) ||
           (oldEnd && l.to && l.to.getTime() > oldEnd.getTime());
  });
  return confirmed ? '' : 'AppFolio does not show the new lease yet (cancelled, or not countersigned)';
}

function arcLeaseIndex_(ss) {
  var sh = ss.getSheetByName(ARCHIVE.leases);
  if (!sh || sh.getLastRow() < 2) return null;
  var data = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  var head = data[0];
  var unitCols = ['unit', 'property', 'property name', 'address'].map(function (n) { return arcColExact_(head, n); })
    .filter(function (c) { return c >= 0; });
  var fromCol = arcCol_(head, ['lease from', 'lease start', 'leasefrom', 'last lease ren']);
  var toCol = arcCol_(head, ['lease to', 'lease end', 'leaseto', 'lease expiration', 'lease expires']);
  if (!unitCols.length || (fromCol < 0 && toCol < 0)) return null;
  var index = {};
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    var unit = '';
    for (var k = 0; k < unitCols.length && !unit; k++) unit = String(row[unitCols[k]] || '').trim();
    if (!unit) continue;
    var key = arcNorm_(unit);
    (index[key] = index[key] || []).push({
      from: fromCol >= 0 ? arcDate_(row[fromCol]) : null,
      to: toCol >= 0 ? arcDate_(row[toCol]) : null
    });
  }
  return index;
}

function arcCol_(head, names) {
  for (var i = 0; i < head.length; i++) {
    var h = String(head[i]).trim().toLowerCase();
    for (var n = 0; n < names.length; n++) if (h.indexOf(names[n]) === 0) return i;
  }
  return -1;
}

function arcColExact_(head, name) {
  for (var i = 0; i < head.length; i++) if (String(head[i]).trim().toLowerCase() === name) return i;
  return -1;
}

function arcDate_(v) {
  if (v instanceof Date && !isNaN(v)) { var d = new Date(v); d.setHours(0, 0, 0, 0); return d; }
  if (!v) return null;
  // "2026-10-31" text: read as a local date (new Date() would treat it as UTC and land on the day before).
  var m = String(v).trim().match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  var p = new Date(v);
  if (isNaN(p)) return null;
  p.setHours(0, 0, 0, 0);
  return p;
}

var ARC_WORDS = { street: 'st', avenue: 'ave', av: 'ave', road: 'rd', drive: 'dr', court: 'ct', lane: 'ln',
  boulevard: 'blvd', place: 'pl', circle: 'cir', terrace: 'ter', parkway: 'pkwy', highway: 'hwy',
  first: '1st', floor: 'fl', apartment: 'apt', unit: 'apt' };

function arcNorm_(s) {
  return String(s || '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim().split(/\s+/)
    .map(function (w) { return ARC_WORDS[w] || w; }).join(' ');
}