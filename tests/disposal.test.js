// Leftover disposal: a dose smaller than the kit flags the visit until the leftover sprayers are disposed of and logged.
//   node tests/disposal.test.js
// Runs the disposal helpers of src/taskpane.html in Node. FICTIONAL staff only.
const fs = require('fs'), path = require('path'), vm = require('vm'), assert = require('assert');
const src = fs.readFileSync(path.join(__dirname, '..', 'src', 'taskpane.html'), 'utf8').replace(/\r\n/g, '\n');
const a = src.indexOf('// A dose smaller than the kit'), b = src.indexOf('function openDispose');
assert(a > 0 && b > a, 'disposal block markers');
const fill = src.match(/^ *if \(k\.remaining == null && k\.administered[^\n]*$/m); assert(fill, 'mg Remaining fallback line');
const part = src.match(/^ *k\.partialOpen = [^\n]*$/m); assert(part, 'partialOpen line');
const code = ['const esc = s => String(s ?? "");', 'const todaySerial = () => 46000;', 'var S = { tables: { kits: { cols: {} } }, disp: {} };',
  src.slice(a, b), `function kitFlags(k){ ${fill[0]}\n${part[0]}\n return k; }`,
  'Object.assign(globalThis, { sprayersText, leftKit, leftMsgHTML, dispObj, kitFlags });'].join('\n');
const C = {}; vm.createContext(C); vm.runInContext(code, C);
let n = 0; const t = (name, fn) => { fn(); n++; console.log('ok', name); };
const kit = o => C.kitFlags(Object.assign({ recv: 84, admin: null, administered: false, disposed: false, remaining: null, mgDisp: null }, o));

t('sprayers: 28 mg each', () => {
  assert.strictEqual(C.sprayersText(56), '2 sprayers (56 mg)');
  assert.strictEqual(C.sprayersText(28), '1 sprayer (28 mg)');
  assert.strictEqual(C.sprayersText(30), '30 mg');
});
t('28 mg from an 84 mg kit with mg Remaining blank: 56 mg left, flagged', () => {
  const k = kit({ admin: 28, administered: true });
  assert.strictEqual(k.remaining, 56); assert.strictEqual(k.partialOpen, true);
  assert.strictEqual(C.leftKit({ adminKit: k }), k);
  assert(/56 mg/.test(C.leftMsgHTML(k, true)) && /data-act="dispose"/.test(C.leftMsgHTML(k, true)));
  assert(!/data-act/.test(C.leftMsgHTML(k, false)));
});
t('mg Remaining formula value wins over the fallback', () => {
  const k = kit({ admin: 28, administered: true, remaining: 56 }); assert.strictEqual(k.remaining, 56); assert(k.partialOpen);
});
t('whole kit given: no flag', () => {
  const k = kit({ admin: 84, administered: true }); assert.strictEqual(k.remaining, null); assert.strictEqual(k.partialOpen, false);
  assert.strictEqual(C.leftKit({ adminKit: k }), null);
});
t('leftover disposed: no flag', () => {
  const k = kit({ admin: 56, administered: true, disposed: true, mgDisp: 28 }); assert.strictEqual(k.remaining, 0); assert.strictEqual(k.partialOpen, false);
  assert.strictEqual(C.leftKit({ adminKit: k }), null);
});
t('test kits never flag', () => { const k = kit({ admin: 28, administered: true, test: true }); assert.strictEqual(C.leftKit({ adminKit: k }), null); });
t('disposal row: method, mg, witness in Disposing PCT, practice manager as is', () => {
  C.S.disp = { method: 'Blue Bin', mg: '56', pct: 'Tech A', pm: 'PM A' };
  const o = C.dispObj({ administered: true, adminRaw: 28 });
  assert.strictEqual(o.disposalmethod, 'Blue Bin'); assert.strictEqual(o.mgdisposed, 56); assert.strictEqual(o.disposingpct, 'Tech A'); assert.strictEqual(o.practicemanager, 'PM A');
  assert.strictEqual(o.markedfordisposal, 'Yes'); assert.strictEqual(o.administeredmg, undefined, 'the given dose is kept');
  assert.deepStrictEqual(Object.keys(o).sort(), ['dateofdisposal', 'disposalmethod', 'disposingpct', 'markedfordisposal', 'mgdisposed', 'practicemanager']);
  assert(C.leftMsgHTML({ admin: 28, recv: 84, remaining: 56, id: 'x' }, false).includes('Witness #1 (PCT) and Witness #2 (Practice Manager if on-site)'), 'banner names the witness');
});
t('expired unused kit: Administered (mg) says Marked For Disposal', () => {
  assert.strictEqual(C.dispObj({ administered: false, adminRaw: null }).administeredmg, 'Marked For Disposal');
});
console.log(`\n${n} disposal tests passed`);
