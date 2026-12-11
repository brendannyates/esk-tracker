// Protocol renewal: Medication Instructions text, cadence wording, the Teams message.
//   node tests/consent-renewal.test.js
const fs = require('fs'), path = require('path'), vm = require('vm'), assert = require('assert');
const src = fs.readFileSync(path.join(__dirname, '..', 'src', 'taskpane.html'), 'utf8').replace(/\r\n/g, '\n');
const a = src.indexOf('// ---------- protocol renewal: pure'), b = src.indexOf('// ---------- end protocol renewal pure');
assert(a > 0 && b > a, 'markers');
const C = {}; vm.createContext(C); vm.runInContext(src.slice(a, b) + '\nObject.assign(globalThis, { medInstr, cadText, consentMsg, PROTO_FREQS });', C);
let n = 0; const t = (name, fn) => { fn(); n++; console.log('ok', name); };
t('Medication Instructions for each tracker cadence', () => {
  assert.strictEqual(C.medInstr(84, '2x per week'), 'Patient self-administers 84mg Spravato intranasally twice weekly under provider supervision.');
  assert.strictEqual(C.medInstr('56', '1x per week'), 'Patient self-administers 56mg Spravato intranasally once weekly under provider supervision.');
  assert.strictEqual(C.medInstr(84, 'EOW'), 'Patient self-administers 84mg Spravato intranasally every other week under provider supervision.');
  assert.strictEqual(C.medInstr(84, 'Monthly'), 'Patient self-administers 84mg Spravato intranasally once monthly under provider supervision.');
  for (const f of C.PROTO_FREQS) assert(C.medInstr(84, f), f);
});
t('no text without a dose and a real cadence', () => {
  assert.strictEqual(C.medInstr(84, 'Other'), ''); assert.strictEqual(C.medInstr(84, ''), ''); assert.strictEqual(C.medInstr(0, 'EOW'), '');
  assert.strictEqual(C.cadText('every 3 weeks'), 'every 3 weeks', 'unknown wording passes through');
});
t('Teams message', () => {
  assert.strictEqual(C.consentMsg('3/10/2027'), 'Protocol renewed to 3/10/2027. Consent form ready for provider signature at front desk.');
});
console.log(`${n} passed`);
