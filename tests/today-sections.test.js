// Today sections: Needs you now (exceptions + overdue), In chair (roomed, on time), To finish (discharged, paperwork open), Done.
//   node tests/today-sections.test.js
// Runs tdRow / vitFlag / tdFinish / tdLateOk from src/taskpane.html in Node with stubbed timers and models. FICTIONAL patients only.
const fs = require('fs'), path = require('path'), vm = require('vm'), assert = require('assert');
const src = fs.readFileSync(path.join(__dirname, '..', 'src', 'taskpane.html'), 'utf8').replace(/\r\n/g, '\n');
const a = src.indexOf('// Needs you now = exceptions and overdue steps'), b = src.indexOf("// Today's groups.");
assert(a > 0 && b > a, 'Today block markers');
const stubs = `
const TD_SOON = 5, CFG = { vitalsMin: 40, disAfter: 60 };
const esc = s => String(s ?? ''), tag = (c, t) => '[' + t + ']', fmtT = m => m == null ? '' : Math.floor(m / 60) + ':' + String(m % 60).padStart(2, '0');
const fromHHMM = v => { const m = String(v || '').match(/^(\\d{1,2}):(\\d{2})/); return m ? +m[1] * 60 + +m[2] : null; };
const tdLive = d => 'LIVE ' + d.what, tdM40 = v => ({ what: '40-min vitals', at: v.adm + 40 }), tdFin = v => ({ what: 'Final vitals', at: v.adm + 100 });
const obsAt = v => v?.adm ?? null, v40At = v => v.adm + 40, disAt = o => o + 100, finalDue = v => v?.adm != null && NOW >= v.adm + 100;
var NOW = 600, S = { visit: {}, docs: {} };
const visitGet = k => S.visit[k] || null, vitGet = (k, w) => (S.visit[k]?.vit || {})[w] || null;
const prnPend = v => (v?.prnOrd || []).filter(o => !o.ack && !o.req), prnAsk = v => (v?.prnOrd || []).filter(o => o.req && !o.ok);
const techDue = k => !!k && !k.tech, leftKit = i => i.left || null;
const docItems = () => [['tracker', 'ESK Tracker'], ['logs', 'Med logs'], ['tx', 'Tx report'], ['rems', 'REMS form']];
const todosFor = () => [];
function docState(i){ const d = S.docs[i.a.key] || {}; const o = { tracker: !!i.adminKit, logs: !!i.adminKit, tx: !!d.tx, rems: !!d.rems }; o.done = Object.values(o).every(Boolean); return o; }
`;
const C = {}; vm.createContext(C);
vm.runInContext(stubs + src.slice(a, b) + '\nObject.assign(globalThis, { tdRow, vitFlag, tdFinish, tdLateOk, S, setNow: n => { NOW = n; } });', C);
let n = 0; const t = (name, fn) => { fn(); n++; console.log('ok', name); };
const KIT = { tech: 'Tech T', serial: 'SN1', lot: 'L1' };
function row(v, o = {}, now = 600){
  C.setNow(now); C.S.visit = { k: v }; C.S.docs = o.docs || {};
  const i = { a: { key: 'k', mrn: '1', active: true, time: o.time ?? 540 }, adminKit: o.kit === undefined ? KIT : o.kit, left: o.left };
  return C.tdRow(i, now, new Set(['k']));
}
const room = (x = {}) => ({ start: 540, adm: 560, bay: '2', vit: { init: { bp: '120/80', hr: '70', o2: '98', at: 540 } }, ...x });

t('roomed, on time: In chair (40-min vitals due soon stays here)', () => {
  assert.strictEqual(row(room()).grp, 'chair');
  assert.strictEqual(row(room(), {}, 597).grp, 'chair', '3 min before 40-min vitals');
});
t('high BP on the latest reading: Needs you now until a recheck is in range', () => {
  const v = room({ vit: { init: { bp: '152/96', at: 540 } } }); const r = row(v);
  assert.strictEqual(r.grp, 'need'); assert.strictEqual(r.why, 'bp'); assert(/BP 152\/96/.test(r.line)); assert(r.tags.includes('[High BP]'));
  v.rechk = [{ bp: '134/84', at: '09:10' }]; assert.strictEqual(row(v).grp, 'chair');
  assert.strictEqual(C.vitFlag({ vit: { init: { bp: '184/122', at: 540 } } }).tag, 'EMERGENCY');
  assert.strictEqual(C.vitFlag({ vit: { init: { bp: '120/80', o2: '90', at: 540 } } }).tag, 'Low O2');
});
t('overdue steps go up: 40-min vitals late, final vitals late, no dose 15 min after rooming', () => {
  assert.strictEqual(row(room(), {}, 601).why, 'v40');
  const v = room({ vit: { init: { bp: '120/80', at: 540 }, mid: { bp: '120/80', at: 600 } } });
  assert.strictEqual(row(v, {}, 662).grp, 'chair', 'final vitals just due'); assert.strictEqual(row(v, {}, 666).why, 'fin');
  const nd = { start: 540, bay: '2', vit: { init: { bp: '120/80', at: 540 } } };
  assert.strictEqual(row(nd, { kit: null }, 550).grp, 'chair'); assert.strictEqual(row(nd, { kit: null }, 556).why, 'dose');
});
t('PRN ordered or waiting on the provider, leftover disposal: Needs you now', () => {
  assert.strictEqual(row(room({ prnOrd: [{ med: 'Zofran', dose: '4 mg' }] })).why, 'prn');
  assert.strictEqual(row(room({ prnOrd: [{ med: 'Zofran', dose: '4 mg', req: {}, by: 'Dr A' }] })).why, 'ask');
  assert.strictEqual(row(room(), { left: { id: 'x' } }).why, 'left');
});
t('bay TBD: In chair with a tag, then Needs you now from 25 min after rooming', () => {
  const v = room({ bay: '', bayTbd: true });
  let r = row(v, {}, 560); assert.strictEqual(r.grp, 'chair'); assert(r.tags.includes('[Bay TBD]'));
  r = row(v, {}, 565); assert.strictEqual(r.why, 'bay'); assert(/set it by 9:30/.test(r.line));
  v.bay = '3'; assert.strictEqual(row(v, {}, 565).grp, 'chair', 'a bay clears it');
});
t('discharged: To finish until the Tx report and REMS form are ticked, then Done', () => {
  const v = room({ out: { at: 670 } });
  let r = row(v, {}, 680); assert.strictEqual(r.grp, 'fin'); assert(/Tx report, REMS form/.test(r.line));
  r = row(v, { docs: { k: { tx: {}, rems: {} } } }, 680); assert.strictEqual(r.grp, 'done');
  r = row(v, { docs: { k: { tx: {}, rems: {} } }, left: { id: 'x' } }, 680); assert.strictEqual(r.grp, 'fin', 'leftover still to dispose');
});
t('late: offered 5 min after the appointment with no initial vitals; marked late shows the tag and ETA', () => {
  const i = { a: { key: 'k', mrn: '1', active: true, time: 600 }, adminKit: null };
  C.S.visit = {}; assert.strictEqual(C.tdLateOk(i, null, 604), false); assert.strictEqual(C.tdLateOk(i, null, 605), true);
  C.S.visit = { k: { vit: { init: { bp: '120/80' } } } }; assert.strictEqual(C.tdLateOk(i, C.S.visit.k, 610), false, 'initial vitals in');
  const r = row({ late: { at: 606, eta: 620, by: 'Tech T' } }, { kit: null, time: 600 }, 610);
  assert.strictEqual(r.grp, 'wait'); assert(r.tags.includes('[Late]')); assert(/expected 10:20/.test(r.line));
});
console.log(n + ' passed');
