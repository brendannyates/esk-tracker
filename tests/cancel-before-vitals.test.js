// Patient cancelled… is only offered until initial vitals are recorded (no "not proceeding" once vitals are in).
//   node tests/cancel-before-vitals.test.js
// Runs cxOk from src/taskpane.html in Node. FICTIONAL MRNs only.
const fs = require('fs'), path = require('path'), vm = require('vm'), assert = require('assert');
const html = fs.readFileSync(path.join(__dirname, '..', 'src', 'taskpane.html'), 'utf8').replace(/\r\n/g, '\n');
const app = html.slice(html.indexOf("<script>\n'use strict';"), html.lastIndexOf('</script>'));
assert(!/data-np="1"/.test(app), 'no Not proceeding button left');
const m = /^function cxOk\(.*$/m.exec(app); assert(m, 'cxOk not found');
function make(visit, K = []){
  const C = { console }; vm.createContext(C);
  Object.assign(C, { S: { K }, visitGet: () => visit });
  vm.runInContext("const vitGet = (key, w) => { const x = (visitGet(key)?.vit || {})[w]; return x && (x.bp || x.hr || x.o2) ? x : null; };\n" + m[0] + '\nglobalThis.cxOk = cxOk;', C);
  return C;
}
const a = { key: '900401|46360|600', mrn: '900401', date: 46360, active: true };
let n = 0; const t = (name, fn) => { fn(); n++; console.log('ok', name); };
t('not roomed: can cancel', () => assert.strictEqual(make(null).cxOk(a, a.key), true));
t('roomed, no initial vitals yet: can still cancel (last-minute)', () => assert.strictEqual(make({ start: 600 }).cxOk(a, a.key), true));
t('initial vitals recorded: no cancel', () => assert.strictEqual(make({ start: 600, vit: { init: { bp: '120/80' } } }).cxOk(a, a.key), false));
t('administered or inactive: no cancel', () => {
  assert.strictEqual(make(null, [{ mrn: '900401', administered: true, adminDate: 46360 }]).cxOk(a, a.key), false);
  assert.strictEqual(make(null).cxOk({ ...a, active: false }, a.key), false);
});
console.log(`\n${n} passed`);
