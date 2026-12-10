// Quick entry: hour + minutes with AM/PM from the appointment, BP digit rules, Administer's 20-minute check.
//   node tests/quick-entry.test.js
const fs = require('fs'), path = require('path'), vm = require('vm'), assert = require('assert');
const src = fs.readFileSync(path.join(__dirname, '..', 'src', 'taskpane.html'), 'utf8').replace(/\r\n/g, '\n');
const a = src.indexOf('// ---------- quick entry: pure'), b = src.indexOf('// ---------- end quick entry pure');
assert(a > 0 && b > a, 'quick entry markers');
const C = {}; vm.createContext(C);
vm.runInContext(`function fmtT(m){ if (m == null) return ''; let h = Math.floor(m/60), mi = m % 60; const ap = h >= 12 ? 'PM' : 'AM'; h = h % 12 || 12; return h + ':' + String(mi).padStart(2,'0') + ' ' + ap; }\n`
  + src.slice(a, b) + '\nObject.assign(globalThis, { hm12, qtResolve, bpDigits, admFarText, ADM_FAR_MIN });', C);
let n = 0; const t = (name, fn) => { fn(); n++; console.log('ok', name); };
const H = (h, m) => h * 60 + m;
t('AM or PM: whichever is nearer the appointment', () => {
  assert.strictEqual(C.qtResolve('9', '30', H(9, 0)), H(9, 30));
  assert.strictEqual(C.qtResolve('2', '15', H(13, 30)), H(14, 15));
  assert.strictEqual(C.qtResolve('12', '05', H(12, 0)), H(12, 5));
  assert.strictEqual(C.qtResolve('12', '05', H(0, 30)), H(0, 5));
  assert.strictEqual(C.qtResolve('11', '50', H(12, 30)), H(11, 50));
  assert.strictEqual(C.qtResolve('1', '10', H(11, 45)), H(13, 10));
});
t('AM/PM set by hand wins; 24-hour typing works', () => {
  assert.strictEqual(C.qtResolve('9', '30', H(9, 0), true), H(21, 30));
  assert.strictEqual(C.qtResolve('3', '00', H(15, 0), false), H(3, 0));
  assert.strictEqual(C.qtResolve('14', '20', H(9, 0)), H(14, 20));
  assert.strictEqual(C.qtResolve('0', '15', H(9, 0)), 15);
});
t('bad input', () => {
  assert.strictEqual(C.qtResolve('', '30', 0), null); assert.strictEqual(C.qtResolve('9', '75', 0), null);
  assert.strictEqual(C.qtResolve('25', '00', 0), null); assert.strictEqual(C.qtResolve('9 ', '00', 0), null);
});
t('hm12 round trip', () => {
  assert.deepStrictEqual({ ...C.hm12(H(14, 5)) }, { h: '2', mm: '05', pm: true });
  assert.deepStrictEqual({ ...C.hm12(H(0, 30)) }, { h: '12', mm: '30', pm: false });
  assert.deepStrictEqual({ ...C.hm12(null) }, { h: '', mm: '', pm: null });
});
t('BP boxes move on after the right number of digits', () => {
  assert.strictEqual(C.bpDigits('1', true), 3); assert.strictEqual(C.bpDigits('9', true), 2); assert.strictEqual(C.bpDigits('2', true), 3);
  assert.strictEqual(C.bpDigits('8', false), 2); assert.strictEqual(C.bpDigits('1', false), 3);
});
t('Administer: more than 20 min from the appointment asks to confirm', () => {
  assert.strictEqual(C.ADM_FAR_MIN, 20);
  assert.strictEqual(C.admFarText(H(9, 50), H(9, 30)), '');
  assert.strictEqual(C.admFarText(H(9, 51), H(9, 30)), '9:51 AM is 21 min after the 9:30 AM appointment. Check the time administered, and that the appointment time is right.');
  assert(/before the 2:00 PM/.test(C.admFarText(H(13, 0), H(14, 0))));
  assert.strictEqual(C.admFarText(null, H(9, 0)), ''); assert.strictEqual(C.admFarText(H(9, 0), null), '');
});
console.log(`${n} passed`);
