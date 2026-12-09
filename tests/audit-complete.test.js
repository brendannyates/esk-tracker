// Daily audit: done only when every expected kit was scanned today; a Daily Count tab already dated today asks
// Continue / Clear and restart; the tab's auditor names change only when the box is ticked.
//   node tests/audit-complete.test.js
// Runs functions of src/taskpane.html in Node with the workbook stubbed. FICTIONAL data only.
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
const NEED = ['MS', 'ymd', 'todaySerial', 'sDate', 'isoOf', 'toSerial', 'esc', 'DH_KEYS', 'dailyHdrVal', 'dailyIsToday', 'dailyRows', 'invAuditInfo', 'dayTodayHTML', 'ensureDailyDay', 'dayChoice', 'isF', 'dailyHeaderCells'];
const ser = (y, m, d) => Math.round(Date.UTC(y, m - 1, d) / 864e5) + 25569, T = ser(2026, 12, 9);
const iso = '2026-12-09';
function make({ expected = ['A', 'B', 'C'], seen = [], laDate = T, scans = [], tabRows = [], hdrDate = T, t1 = 'Pat T.', t2 = '', a1 = 'Sam K.', a2 = '', dailyDay = '' } = {}){
  const NOW = Date.UTC(2026, 11, 9, 15, 0, 0);
  class FixedDate extends Date { constructor(...a){ if (a.length) super(...a); else super(NOW); } static now(){ return NOW; } }
  const C = { Date: FixedDate, console, Promise }; vm.createContext(C);
  const daily = { cols: { scanhere: 0, auditornamefirstandlast: 1 }, values: tabRows.map(x => [x, t1]), isFormula: () => false };
  const log = { header: [], cleared: 0, modal: '' };
  const aud = { date: iso, a1, a2, scans: scans.map(x => ({ raw: x, at: 1, sheet: true })), filled: false };
  Object.assign(C, { S: { aud, tables: { daily, audit: null }, dailyHdr: { values: [['Auditor 1 Name (First and Last)', t1], ['Auditor 2 Name (First and Last)', t2], ['Date', hdrDate], ['Location', 'Demo']] }, dailyDay,
      store: { setDoc: async () => true, clearCells: async (k, cells) => { log.cleared += cells.length; } } },
    auditState: () => aud, auditModel: A => ({ A, rows: [...A.scans, ...tabRows.map(x => ({ raw: x, tab: true }))], expected: expected.map(id => ({ serialN: id })), missing: [], flags: 0 }),
    lastAudit: () => ({ date: laDate, set: new Set(seen) }), writeDailyHeader: async b => { log.header.push(b); }, saveAudit: async () => {}, reload: async () => {},
    busy: () => {}, locName: () => 'Demo', closeModal: () => {}, toast: () => {}, render: () => {}, openModal: h => { log.modal = h; }, $: () => null });
  vm.runInContext(NEED.map(chunk).join('\n') + '\nObject.assign(globalThis, { invAuditInfo, dayTodayHTML, ensureDailyDay, dayChoice, dailyHeaderCells });', C);
  return { C, log, aud };
}
let n = 0; const t = async (name, fn) => { await fn(); n++; console.log('ok', name); };
(async () => {
  await t('every expected kit scanned today: done', () => { const { C } = make({ seen: ['A', 'B', 'C'], tabRows: ['A', 'B', 'C'] }); const a = C.invAuditInfo(); assert.strictEqual(a.done, true); assert.strictEqual(a.got, 3); });
  await t('tab dated today but short: incomplete, not done', () => { const { C } = make({ seen: ['A', 'B'], tabRows: ['A', 'B'] }); const a = C.invAuditInfo(); assert.strictEqual(a.started, true); assert.strictEqual(a.done, false); assert.strictEqual(a.got, 2); assert.strictEqual(a.exp, 3); });
  await t('nothing scanned: not started', () => { const { C } = make({ laDate: T - 1, seen: ['A', 'B', 'C'], hdrDate: T - 1 }); const a = C.invAuditInfo(); assert.strictEqual(a.started, false); assert.strictEqual(a.done, false); assert.strictEqual(a.got, 0); });
  await t('tab dated today with scans: asks Continue or Clear and restart', async () => {
    const { C, log } = make({ tabRows: ['A'] }); const p = C.ensureDailyDay(); assert(/Continue this count/.test(log.modal) && /Clear and restart/.test(log.modal)); assert(/id="dayNames"/.test(log.modal), 'names differ, so the box is offered');
    C.$ = () => ({ checked: false }); await C.dayChoice('cont'); assert.strictEqual(await p, true); assert.deepStrictEqual(log.header, [true], 'unticked: only blank header cells are filled'); assert.strictEqual(log.cleared, 0); assert.strictEqual(C.S.dailyDay, iso);
  });
  await t('ticked: the tab gets my auditor names', async () => { const { C, log } = make({ tabRows: ['A'] }); C.ensureDailyDay(); C.$ = () => ({ checked: true }); await C.dayChoice('cont'); assert.deepStrictEqual(log.header, ['mine']); });
  await t('Clear and restart: empties the tab rows and today\'s earlier scans here, keeps the scan being sent', async () => {
    const { C, log, aud } = make({ tabRows: ['A', 'B'], scans: ['A'] }); aud.scans.push({ raw: 'C', at: 2, sheet: false });
    C.ensureDailyDay(); await C.dayChoice('clear'); assert.strictEqual(log.cleared, 4); assert.deepStrictEqual(aud.scans.map(x => x.raw), ['C']); assert.deepStrictEqual(log.header, [true]);
  });
  await t('same names on the tab: no box offered', () => { const { C, log } = make({ tabRows: ['A'], t1: 'Sam K.' }); C.ensureDailyDay(); assert(!/id="dayNames"/.test(log.modal)); });
  await t('ticked names replace only what I entered: Auditor 2 on the tab stays', () => { const { C } = make({ t1: 'Pat T.', t2: 'Sam K.', a1: 'Lee M.', a2: '' }); const cells = JSON.parse(JSON.stringify(C.dailyHeaderCells('mine'))); assert.deepStrictEqual(cells, [['C2', 'Lee M.']]); assert.deepStrictEqual(JSON.parse(JSON.stringify(C.dailyHeaderCells(true))), []); });
  console.log(`${n} passed`);
})().catch(e => { console.error(e); process.exit(1); });
