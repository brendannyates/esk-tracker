// Schedule visit table: "Needs assignment · On hand", the Alerts filter, Pulled behind the Admin switch, header sort,
// and "Before these visits" keeping only rows that ask for something.
//   node tests/schedule-table.test.js
// Runs functions of src/taskpane.html in Node with the models they read stubbed. FICTIONAL MRNs only.
const fs = require('fs'), path = require('path'), vm = require('vm'), assert = require('assert');
const html = fs.readFileSync(path.join(__dirname, '..', 'src', 'taskpane.html'), 'utf8').replace(/\r\n/g, '\n');
const app = html.slice(html.indexOf("<script>\n'use strict';"), html.lastIndexOf('</script>'));
const BOUND = /^(async function |function |const |let |var |class |document\.|window\.|setInterval|\(function|\/\/ -{5,}|\/\/ ={5,}|Object\.assign\()/;
const CH = new Map(); { let cur = null;
  for (const l of app.split('\n')){
    if (BOUND.test(l)){ const m = /^(?:async )?function\s+([A-Za-z0-9_$]+)/.exec(l) || /^(?:const|let|var|class)\s+([A-Za-z0-9_$]+)/.exec(l); cur = m && !CH.has(m[1]) ? (CH.set(m[1], []), CH.get(m[1])) : null; }
    if (cur) cur.push(l);
  } }
const chunk = n => { assert(CH.has(n), 'top-level definition not found: ' + n); return CH.get(n).join('\n'); };
const NEED = ['MS', 'ymd', 'todaySerial', 'sDate', 'dowOf', 'isoOf', 'PS', 'fifo', 'besseKitMg', 'pickBesse', 'rangeModel', 'ST_LABEL', 'SCH_ALERT', 'schAlert', 'schNotes', 'schMin', 'SCH_COLS', 'schSortOf', 'schPulledOn',
  'filterSort', 'sortRows', 'schNeedsAct'];

const ser = (y, m, d) => Math.round(Date.UTC(y, m - 1, d) / 864e5) + 25569, N = d => ser(2026, 12, d);
const J = v => JSON.parse(JSON.stringify(v));
function make({ A = [], K = [], P = {}, notes = {}, shared = {}, fSt = 'all', schSort = null } = {}){
  const NOW = Date.UTC(2026, 11, 9, 15, 0, 0);
  class FixedDate extends Date { constructor(...a){ if (a.length) super(...a); else super(NOW); } static now(){ return NOW; } }
  const C = { Date: FixedDate, console }; vm.createContext(C);
  Object.assign(C, { S: { A, K, pull: {}, shared, fQ: '', fPh: 'all', fSt, schSort, byMrn: new Map(Object.entries(P)) }, CFG: { schedDays: 14 },
    apptInfo: a => ({ pharm: a.ph || 'BESSE', mg: 84 }), scheduledThru: () => null, pendingAppt: () => true, nm: m => ({ 900201: 'BAKAMY', 900202: 'ADAZOE', 900203: 'CRUBEN' })[m] || m,
    notesFor: m => notes[m] || [] });
  vm.runInContext(NEED.map(chunk).join('\n') + '\nObject.assign(globalThis, { rangeModel, filterSort, schNeedsAct, ST_LABEL });', C);
  return C;
}
const ap = (mrn, d, time = 600, o = {}) => ({ key: `${mrn}|${d}|${time}`, mrn, date: N(d), time, active: true, ...o });
const kit = (id, o = {}) => ({ id, r: +id.slice(1), pharm: 'BESSE', recv: 84, available: true, received: N(1), expDate: N(30), mrn: '', ...o });
let n = 0; const t = (name, fn) => { fn(); n++; console.log('ok', name); };

t('Besse visit: labeled kit = On hand, unlabeled stock = Needs assignment · On hand, none = Besse stock', () => {
  const C = make({ A: [ap('900201', 10), ap('900202', 10, 660), ap('900203', 11)], K: [kit('k1', { mrn: '900201' }), kit('k2')] });
  assert.deepStrictEqual(J(C.rangeModel(N(9), N(12)).map(r => [r.a.mrn, r.st])), [['900201', 'avail'], ['900202', 'unasg'], ['900203', 'bstock']]);
  assert.strictEqual(C.ST_LABEL.unasg[1], 'Needs assignment · On hand'); assert.strictEqual(C.ST_LABEL.avail[1], 'On hand'); assert.strictEqual(C.ST_LABEL.done[1], 'Administered');
});
const rows = sts => sts.map(([mrn, st, d = 10, time = 600]) => ({ a: ap(mrn, d, time), st, inf: { pharm: 'BESSE' }, thru: null }));
t('Alerts filter covers no kit, needs assignment and the old "Needs med" choice', () => {
  const L = rows([['900201', 'need'], ['900202', 'unasg'], ['900203', 'avail']]);
  for (const f of ['attention', 'need']){ const C = make({ fSt: f }); assert.deepStrictEqual(J(C.filterSort(L, r => r.st).map(r => r.st)), ['need', 'unasg']); assert.strictEqual(C.S.fSt, 'attention'); }
});
t('Pulled filter only while the Admin switch is on', () => {
  const L = rows([['900201', 'pulled'], ['900202', 'avail']]);
  const off = make({ fSt: 'pulled' }); assert.strictEqual(off.filterSort(L, r => r.st).length, 2); assert.strictEqual(off.S.fSt, 'all');
  const on = make({ fSt: 'pulled', shared: { showPulled: true } }); assert.deepStrictEqual(J(on.filterSort(L, r => r.st).map(r => r.st)), ['pulled']);
});
t('header sort: time by default, patient both ways, alerts first, notes', () => {
  const L = rows([['900201', 'avail', 11, 600], ['900202', 'need', 10, 900], ['900203', 'avail', 10, 540]]);
  const mr = C => J(C.filterSort(L.slice(), r => r.st).map(r => r.a.mrn));
  assert.deepStrictEqual(mr(make()), ['900203', '900202', '900201']);
  assert.deepStrictEqual(mr(make({ schSort: { c: 'patient', dir: 1 } })), ['900202', '900201', '900203']);   // ADAZOE, BAKAMY, CRUBEN
  assert.deepStrictEqual(mr(make({ schSort: { c: 'patient', dir: -1 } })), ['900203', '900201', '900202']);
  assert.deepStrictEqual(mr(make({ schSort: { c: 'alert', dir: 1 } })), ['900202', '900203', '900201']);
  assert.deepStrictEqual(mr(make({ schSort: { c: 'notes', dir: 1 }, notes: { 900201: [{ t: 'Prefers bay 3' }] }, P: { 900203: { notes: 'Allergy: latex' } } })), ['900203', '900201', '900202']);   // A… before P…, no notes last
});
t('Before these visits keeps only rows that ask for something', () => {
  const C = make();
  assert.strictEqual(C.schNeedsAct('<div class="task"><div class="t">Order meds</div></div>'), true);
  assert.strictEqual(C.schNeedsAct('<div class="task bad"><div class="t">x</div></div>'), true);
  assert.strictEqual(C.schNeedsAct('<div class="task done"><div class="t">Kits in transit</div></div>'), false);
  assert.strictEqual(C.schNeedsAct('<div class="task ok"><div class="t">Treatment starts</div></div>'), false);
  assert.strictEqual(C.schNeedsAct(''), false);
});
console.log(`${n} passed`);
