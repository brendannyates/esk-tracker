// Meds sections: which ordering rows Today shows (per pharmacy, order day vs visits needing meds), the Daily Count tab counting as
// today's audit, kit sorting and the assignment read from Comments.
//   node tests/meds-sections.test.js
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
const NEED = ['MS', 'ymd', 'todaySerial', 'sDate', 'dowOf', 'DOW', 'fmtD', 'toSerial', 'esc', 'pharmOf', 'PH_LABEL', 'PHX_BLANK', 'PHX_DEF', '_phc', 'phCfg', 'phIsStock', 'phMatch',
  'cleanScan', 'normScan', 'invPl', 'ORD_OTHER', 'ordPhs', 'ordStockId', 'ordPhById', 'ordPhOf', 'ordPhOfP', 'ordPhOfK', 'ordDay', 'ordNeeds', 'ordBesseLeft', 'ordItems',
  'DH_KEYS', 'dailyHdrVal', 'dailyIsToday', 'dailyKey', 'dailySheetExtra', 'dailyRows', 'KIT_NONE', 'mdSer', 'kitAssign', 'sortRows'];

const ser = (y, m, d) => Math.round(Date.UTC(y, m - 1, d) / 864e5) + 25569, N = d => ser(2026, 12, d);   // December 2026: 12/6 Sun … 12/12 Sat
const PHARM = { list: [{ id: 'besse', name: 'Besse', match: 'besse', rank: 1, orderDow: 4 }, { id: 'advantage', name: 'Advantage', match: 'advantage', rank: 2, orderDow: 2 }, { id: 'genoa', name: 'Genoa', match: 'genoa', rank: 3, orderDow: 1 }] };
// need: [{ mrn, d, ph }] visits with nothing on hand or ordered (ph = Pharmacy cell); besseDone: this week's Besse order recorded
function make({ today = 8, need = [], besseDone = true, besseLeft = 0, win = [8, 18], daily = null, hdr = null, pharm = PHARM } = {}){
  const NOW = Date.UTC(2026, 11, today, 15, 0, 0);
  class FixedDate extends Date { constructor(...a){ if (a.length) super(...a); else super(NOW); } static now(){ return NOW; } }
  const C = { Date: FixedDate, console }; vm.createContext(C);
  const rows = need.map(x => ({ cover: 'need', a: { mrn: x.mrn, date: N(x.d), key: x.mrn + x.d }, inf: { pharm: pharmOfT(x.ph), phName: x.ph } }));
  Object.assign(C, { S: { shared: { pharm }, win: { from: N(win[0]), to: N(win[1]) }, K: [], besse: {}, tables: { daily }, dailyHdr: hdr },
    pharmText: c => c === 'GENOA' ? 'Genoa' : c, PS: ph => ph === 'GENOA' || ph === 'OTHER',
    genoaModel: (from, to) => ({ rows: rows.filter(r => r.a.date >= from && r.a.date <= to) }), scheduledNeedingMeds: () => [],
    invBesseDone: () => ({ done: besseDone, hist: besseDone ? { d: N(today) } : null }), besseOrderDow: () => 4,
    besseModel: () => ({ rows: { 56: { order: 0 }, 84: { order: besseLeft } } }), parseScan: () => null });
  vm.runInContext(NEED.map(chunk).join('\n') + '\nObject.assign(globalThis, { todaySerial, ordItems, ordPhOf, dailySheetExtra, dailyIsToday, kitAssign, sortRows, mdSer });', C);
  return C;
}
function pharmOfT(v){ const s = String(v).toUpperCase(); return s.includes('BESSE') ? 'BESSE' : s.includes('GENOA') ? 'GENOA' : 'OTHER'; }
const items = C => J(C.ordItems(C.todaySerial()).map(x => [x.t, x.done ? 'done' : 'open']));
const J = v => JSON.parse(JSON.stringify(v));
let n = 0; const t = (name, fn) => { fn(); n++; console.log('ok', name); };

t('nothing due: one done row, "No orders required"', () => {
  const C = make({ today: 9 });   // Wednesday: no pharmacy's order day
  const L = C.ordItems(C.todaySerial()); assert.strictEqual(L.length, 1); assert.strictEqual(L[0].t, 'Ordering'); assert.strictEqual(L[0].done, true); assert.strictEqual(L[0].d, 'No orders required');
});
t('order day shows "Order X (weekly)", done when the order window is covered', () => {
  assert.deepStrictEqual(items(make({ today: 8 })), [['Order Advantage (weekly)', 'done']]);   // Tuesday = Advantage
  assert.deepStrictEqual(items(make({ today: 8, need: [{ mrn: '900001', d: 17, ph: 'Advantage Specialty' }] })), [['Order Advantage (weekly)', 'open']]);   // order day looks at the whole window
});
t('off day: "Order Genoa" only for a visit through Saturday (or 3 days out) with nothing ordered', () => {
  assert.deepStrictEqual(items(make({ today: 9, need: [{ mrn: '900002', d: 11, ph: 'Genoa' }] })), [['Order Genoa', 'open']]);
  assert.deepStrictEqual(items(make({ today: 9, need: [{ mrn: '900002', d: 15, ph: 'Genoa' }] })).map(x => x[0]), ['Ordering']);   // next Tuesday: not yet
  assert.deepStrictEqual(items(make({ today: 11, need: [{ mrn: '900002', d: 14, ph: 'Genoa' }] })), [['Order Genoa', 'open']]);   // Friday: 3 days out reaches Monday
});
t('Besse: on its order day, and every day after until the week is recorded', () => {
  assert.deepStrictEqual(items(make({ today: 10, besseDone: false, besseLeft: 4 })), [['Order Besse (weekly)', 'open']]);   // Thursday
  assert.deepStrictEqual(items(make({ today: 10, besseDone: true })), [['Order Besse (weekly)', 'done']]);
  assert.deepStrictEqual(items(make({ today: 11, besseDone: false })), [['Order Besse', 'open']]);   // Friday, still not recorded
  assert.deepStrictEqual(items(make({ today: 11, besseDone: true })).map(x => x[0]), ['Ordering']);
});
t('unconfigured pharmacies fall under "Other pharmacies"; configured ones by their match words', () => {
  const C = make({ today: 9, need: [{ mrn: '900003', d: 10, ph: 'CVS Specialty' }] });
  assert.strictEqual(C.ordPhOf({ pharm: 'OTHER', phName: 'CVS Specialty' }), 'other');
  assert.strictEqual(C.ordPhOf({ pharm: 'OTHER', phName: 'ADVANTAGE RX' }), 'advantage');
  assert.strictEqual(C.ordPhOf({ pharm: 'BESSE', phName: 'Besse' }), 'besse');
  assert.deepStrictEqual(items(C), [['Order Other pharmacies', 'open']]);
});
t('Daily Count tab dated today: scans typed there count, less the ones the add-in sent', () => {
  const daily = { cols: { scanhere: 0, auditornamefirstandlast: 1 }, values: [['SN-A', 'Pat T.'], ['SN-B', 'Pat T.'], ['SN-B', 'Pat T.'], ['', '']], isFormula: () => false };
  const hdr = { values: [['Auditor 1 Name (First and Last)', 'Pat T.'], ['Auditor 2 Name (First and Last)', ''], ['Date', ser(2026, 12, 8)], ['Location', 'Demo']] };
  const C = make({ today: 8, daily, hdr }); assert.strictEqual(C.dailyIsToday(), true);
  assert.deepStrictEqual(J(C.dailySheetExtra({ scans: [] }).map(x => x.raw)), ['SN-A', 'SN-B', 'SN-B']);
  assert.deepStrictEqual(J(C.dailySheetExtra({ scans: [{ raw: 'sn-b', sheet: true }] }).map(x => x.raw)), ['SN-A', 'SN-B']);   // one of the two SN-B rows is the add-in's
  assert.deepStrictEqual(J(C.dailySheetExtra({ scans: [{ raw: 'SN-A', sheet: false }] }).map(x => x.raw)), ['SN-A', 'SN-B', 'SN-B']);   // not sent yet: the tab row is someone else's
});
t('Daily Count tab dated another day: nothing counts for today', () => {
  const daily = { cols: { scanhere: 0, auditornamefirstandlast: 1 }, values: [['SN-A', '']], isFormula: () => false };
  const hdr = { values: [['Auditor 1', ''], ['Auditor 2', ''], ['Date', ser(2026, 12, 7)], ['Location', '']] };
  const C = make({ today: 8, daily, hdr }); assert.strictEqual(C.dailyIsToday(), false); assert.strictEqual(C.dailySheetExtra({ scans: [] }).length, 0);
});
t('assignment read from Comments, as Assign and Re-assign write it', () => {
  const C = make({ today: 8 });
  const a = C.kitAssign({ comments: 'ROWMIA | Re-assigned from LEEJOS 12/3 by Taylor R.' }); assert.strictEqual(a.re, true); assert.strictEqual(a.from, 'LEEJOS'); assert.strictEqual(a.by, 'Taylor R.'); assert.strictEqual(a.at, ser(2026, 12, 3));
  const b = C.kitAssign({ comments: 'ROWMIA | Assigned 12/20 by Sam K.' }); assert.strictEqual(b.re, false); assert.strictEqual(b.at, ser(2025, 12, 20));   // no year, after today: last year
  assert.strictEqual(C.kitAssign({ comments: 'ROWMIA' }), null);
});
t('sortRows: both directions, blanks last either way, stable, natural order', () => {
  const C = make(); const L = [{ v: 'A10' }, { v: '' }, { v: 'A2' }, { v: null }, { v: 'A2', x: 2 }];
  assert.deepStrictEqual(C.sortRows(L, r => r.v, 1).map(r => r.v + (r.x || '')), ['A2', 'A22', 'A10', '', 'null']);
  assert.deepStrictEqual(C.sortRows(L, r => r.v, -1).map(r => r.v + (r.x || '')), ['A10', 'A2', 'A22', '', 'null']);
  assert.deepStrictEqual(J(C.sortRows([{ n: 3 }, { n: 12 }, { n: 1 }], r => r.n, 1).map(r => r.n)), [1, 3, 12]);
});
console.log(`${n} passed`);
