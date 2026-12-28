// Runs apps-script/Archive.js with the real Code.gs against in-memory sheets.
//   node tests/archive.test.mjs
import { readFileSync } from 'node:fs';
import assert from 'node:assert/strict';
import vm from 'node:vm';

class Sheet {
  constructor(data = []) { this.data = data; this.max = 40; }
  getLastRow() { return this.data.length; }
  getLastColumn() { return Math.max(0, ...this.data.map((r) => r.length)); }
  getMaxColumns() { return this.max; }
  insertColumnsAfter(_, n) { this.max += n; }
  deleteRow(n) { this.data.splice(n - 1, 1); }
  setFrozenRows() {}
  getRange(r, c, h = 1, w = 1) {
    assert.ok(c + w - 1 <= this.max, 'range outside the sheet');
    const range = {
      getValues: () => Array.from({ length: h }, (_, i) => Array.from({ length: w }, (_, j) => this.data[r - 1 + i]?.[c - 1 + j] ?? '')),
      setValues: (v) => { v.forEach((line, i) => { const row = (this.data[r - 1 + i] ||= []); line.forEach((x, j) => { row[c - 1 + j] = x; }); }); return range; },
      setFontWeight: () => range,
    };
    return range;
  }
}

const sheets = {};
const logs = [];
const ctx = vm.createContext({
  console, Date,
  Logger: { log: (s) => logs.push(s) },
  LockService: { getScriptLock: () => ({ tryLock: () => true, waitLock() {}, releaseLock() {} }) },
  SpreadsheetApp: { getActive: () => ({
    getSheetByName: (n) => sheets[n] || null,
    insertSheet: (n) => (sheets[n] = new Sheet()),
  }) },
});
for (const f of ['Code.gs', 'Archive.js']) vm.runInContext(readFileSync(new URL('../apps-script/' + f, import.meta.url), 'utf8'), ctx, { filename: f });
const HEAD = vm.runInContext('TRACKER_HEADERS.slice()', ctx);
const C = vm.runInContext('C', ctx);
const ago = (n) => vm.runInContext(`(function () { var d = new Date(); d.setHours(0,0,0,0); d.setDate(d.getDate() - ${n}); return d; })()`, ctx);

function row(unit, status, extra = {}) {
  const r = HEAD.map(() => '');
  Object.assign(r, { [C.unit]: unit, [C.status]: status, [C.newStart]: ago(5), [C.oldEnd]: ago(6) });
  for (const [k, v] of Object.entries(extra)) r[C[k]] = v;
  return r;
}
const verified = (id, days) => ({ docId: id, verifiedLeaseId: id, verifiedAt: ago(days), executionEvidence: 'https://x.appfolio.com/lease_documents/' + id });

function reset(rows) {
  for (const k of Object.keys(sheets)) delete sheets[k];
  sheets['Lease Tracker'] = new Sheet([HEAD.slice(), ...rows]);
  sheets['Data: Leases'] = new Sheet([['Unit', 'Last Lease Renewal', 'Lease Expires'],
    ...rows.map((r) => [r[C.unit], r[C.unit] === '9 Old St' ? ago(400) : ago(5), r[C.unit] === '9 Old St' ? ago(6) : ago(-360)])]);
}
const units = () => sheets['Lease Tracker'].data.slice(1).map((r) => r[C.unit]);

// Which rows move
const rows = () => [
  row('1 Verified St', 'Fully executed', verified('101', 8)),
  row('2 Recent St', 'Fully executed', verified('102', 2)),
  row('3 NoProof St', 'Fully executed', { docId: '103' }),
  row('4 Mismatch St', 'Fully executed', { ...verified('104', 8), verifiedLeaseId: '999' }),
  row('5 Review St', 'Needs execution review', { docId: '105', signed: ago(20) }),
  row('6 OldSigned St', 'Signed', { docId: '106', signed: ago(20) }),
  row('7 HandTyped St', 'Signed', { signed: ago(20) }),
  row('8 Out St', 'Out for signing', { docId: '108' }),
  row('9 Old St', 'Fully executed', verified('109', 8)),
];
reset(rows());
ctx.previewSignedArchive();
assert.equal(units().length, 9, 'preview changes nothing');
assert.equal(sheets['Signed Leases'], undefined, 'preview creates no tab');
ctx.archiveSignedLeases();
assert.deepEqual(units(), ['2 Recent St', '3 NoProof St', '4 Mismatch St', '5 Review St', '6 OldSigned St', '8 Out St', '9 Old St']);
let arch = sheets['Signed Leases'].data;
assert.deepEqual(arch[0], [...HEAD, 'Archived on']);
assert.deepEqual(arch.slice(1).map((r) => r[C.unit]), ['1 Verified St', '7 HandTyped St']);
assert.equal(arch[1][C.executionEvidence], 'https://x.appfolio.com/lease_documents/101');

// An archive made before 2.7.3 (25 tracker columns, then "Archived on") keeps its columns
reset(rows());
const oldHead = [...HEAD.slice(0, 25), 'Archived on'];
const oldRow = oldHead.map((h) => 'old ' + h);
sheets['Signed Leases'] = new Sheet([oldHead.slice(), oldRow.slice()]);
sheets['Signed Leases'].max = 26;
ctx.archiveSignedLeases();
arch = sheets['Signed Leases'].data;
assert.deepEqual(arch[0], [...oldHead, ...HEAD.slice(25)]);
assert.deepEqual(arch[1], oldRow, 'older archive rows untouched');
assert.equal(arch[2][arch[0].indexOf('Verified lease ID')], '101');
assert.equal(arch[2][25].getTime(), ago(0).getTime(), 'Archived on stays in its own column');
// A 26-column tracker from before 2.7.3 is widened by the first read, not an error
reset(rows());
const narrow = new Sheet([HEAD.slice(0, 25), row('1 Verified St', 'Signed').slice(0, 25)]);
narrow.max = 26;
sheets['Lease Tracker'] = narrow;
assert.equal(vm.runInContext('trackerRows_()', ctx)[0].length, HEAD.length);
assert.equal(narrow.max, HEAD.length);

console.log('signed-lease archive: all passed');
