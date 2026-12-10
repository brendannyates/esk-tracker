// Dose below protocol: two administered visits in a row under the intended dose -> suggest the latest dose as the new Protocol mg.
//   node tests/dose-protocol.test.js
// Runs the dose helpers of src/taskpane.html in Node with stub data. FICTIONAL patients only.
const fs = require('fs'), path = require('path'), vm = require('vm'), assert = require('assert');
const src = fs.readFileSync(path.join(__dirname, '..', 'src', 'taskpane.html'), 'utf8').replace(/\r\n/g, '\n');
const a = src.indexOf('// ---------- dose below protocol'), b = src.indexOf('function openDoseFix');
assert(a > 0 && b > a, 'dose block markers');
const code = [
  'const T0 = 46000; const todaySerial = () => T0 + 30;',
  'const fromIso = s => s == null ? null : +String(s).slice(1); const isoOf = d => "d" + d; const fmtD = d => "D" + (d - T0);',
  'var S = { K: [], A: [], P: [], byMrn: new Map(), tasks: {} };',
  'function apptInfo(x){ return { mg: x.dose > 0 ? x.dose : (S.byMrn.get(x.mrn)?.mg || null) }; }',
  'const curPatients = () => S.P;',
  src.slice(a, b),
  'Object.assign(globalThis, { doseFlag, doseFlags, doseText, doseChgOpen, DOSE_TASKS });'].join('\n');
const C = {}; vm.createContext(C); vm.runInContext(code, C);
let n = 0; const t = (name, fn) => { fn(); n++; console.log('ok', name); };
const T0 = 46000;
function world(mg, visits, o = {}){   // visits: [[day, administered mg, appt dose (0 = none)]]
  const p = { mrn: '100', name: 'TESPAT', status: o.status || 'Active', mg, r: 4 };
  C.S.P = [p]; C.S.byMrn = new Map([['100', p]]); C.S.tasks = o.tasks || {};
  C.S.K = visits.map(([d, m]) => ({ mrn: '100', administered: true, admin: m, adminDate: T0 + d }));
  C.S.A = visits.filter(v => v[2] != null).map(([d, , dose]) => ({ mrn: '100', date: T0 + d, dose, status: 'Kept' }));
  C.S._doseMemo = null; return p;
}

t('two in a row under protocol: flagged, suggests the latest dose', () => {
  world(84, [[1, 84], [8, 56], [15, 56]]);
  const f = C.doseFlag('100'); assert(f); assert.strictEqual(f.from, 84); assert.strictEqual(f.to, 56);
  assert.strictEqual(C.doseText(f), '56 of 84 mg D8, 56 of 84 mg D15');
  assert.strictEqual(C.doseFlags().length, 1);
});
t('most recent dose is the suggestion even when the two differ', () => {
  world(84, [[1, 28], [8, 56]]); assert.strictEqual(C.doseFlag('100').to, 56);
  world(84, [[1, 56], [8, 28]]); assert.strictEqual(C.doseFlag('100').to, 28);
});
t('only one under-dose, or a full dose in between: no flag', () => {
  world(84, [[1, 84], [8, 56]]); assert.strictEqual(C.doseFlag('100'), null);
  world(84, [[1, 56], [8, 84], [15, 56]]); assert.strictEqual(C.doseFlag('100'), null);
  world(84, [[1, 56], [8, 56], [15, 84]]); assert.strictEqual(C.doseFlag('100'), null);
});
t('kits given the same day add up (56 + 28 = 84 is a full dose)', () => {
  world(84, [[1, 56], [8, 56], [8, 28]]); assert.strictEqual(C.doseFlag('100'), null);
});
t('intended dose comes from the appointment first', () => {
  world(84, [[1, 56, 56], [8, 56, 56]]); assert.strictEqual(C.doseFlag('100'), null, '56 mg visits booked as 56: not under');
  world(56, [[1, 56, 84], [8, 56, 84]]); assert.strictEqual(C.doseFlag('100'), null, 'tracker already says 56: nothing to change');
});
t('confirmed change or Keep current dose quiets it until a newer under-dose', () => {
  world(84, [[1, 56], [8, 56]], { tasks: { '100|doseKeep': { at: 'd46008', thru: 'd46008' } } }); assert.strictEqual(C.doseFlag('100'), null);
  world(84, [[1, 56], [8, 56], [15, 56]], { tasks: { '100|doseKeep': { at: 'd46008', thru: 'd46008' } } }); assert(C.doseFlag('100'), 'asks again after the next one');
  world(84, [[1, 56], [8, 56]], { tasks: { '100|doseChg': { at: 'd46008', thru: 'd46008', from: 84, to: 56 } } }); assert.strictEqual(C.doseFlag('100'), null);
  assert.strictEqual(C.doseChgOpen('100').to, 56);
});
t('discontinued patients are not flagged', () => {
  world(84, [[1, 56], [8, 56]], { status: 'Discontinued' }); assert.strictEqual(C.doseFlag('100'), null);
});
t('dose tasks are the long-lived kinds', () => { assert.deepStrictEqual([...C.DOSE_TASKS], ['doseChg', 'doseKeep']); });
console.log(n + ' passed');
