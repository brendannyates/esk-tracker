// Luma check-in: feed parsing, grouping, phase (not roomed / in chair / discharged), in-clinic ticks, pill and Teams text.
//   node tests/luma-checkin.test.js
// Runs the "Luma check-in: pure" block of src/taskpane.html in Node. FICTIONAL patients only.
const fs = require('fs'), path = require('path'), vm = require('vm'), assert = require('assert');
const src = fs.readFileSync(path.join(__dirname, '..', 'src', 'taskpane.html'), 'utf8').replace(/\r\n/g, '\n');
const a = src.indexOf('// ---------- Luma check-in: pure'), b = src.indexOf('// ---------- end Luma check-in pure');
assert(a > 0 && b > a, 'Luma block markers');
const C = {}; vm.createContext(C);
vm.runInContext(`const eligKey = v => String(v ?? '').replace(/\\D/g, '').replace(/^0+/, '');\n` + src.slice(a, b)
  + '\nObject.assign(globalThis, { lumaParse, lumaIndex, lumaState, lumaPill, lumaOpenText, lumaGroup, lumaMoney });', C);
const P = s => JSON.parse(JSON.stringify(C.lumaPill(s)));
let n = 0; const t = (name, fn) => { fn(); n++; console.log('ok', name); };
const items = (s) => [['Patient Information', s[0]], ['PHQ-9', s[1]], ['GAD-7', s[2]], ['Luma Pay Link', s[3]], ['Tokenized Card on File', s[4] || s[3]]].map(([n, x]) => ({ n, s: x }));
const row = (s, extra = {}) => ({ appt: 'A1', per: '000123', date: '2026-12-10', time: '9:00 AM', copayCents: 4000, paidCents: 0, lists: [{ name: 'Establish Patient Checklist', items: items(s) }], ...extra });
const FILE = { contract: 'esk-luma-checkin v1', generatedAt: '2026-12-10T17:00:00Z', date: '2026-12-10', rows: [row(['completed', 'pending', 'pending', 'pending']), { ...row(['completed', 'completed', 'completed', 'completed']), per: '999' }] };

t('parse: raw JSON, wrapped in body, and rejects other files', () => {
  assert(C.lumaParse(JSON.stringify(FILE)));
  assert(C.lumaParse({ body: JSON.stringify(FILE) }));
  assert(C.lumaParse({ body: FILE }));
  assert.strictEqual(C.lumaParse('Pulled At,MRN\n1,2'), null);
  assert.strictEqual(C.lumaParse({ rows: [] }), null);   // no contract
});
t('index: only this tracker’s MRNs, leading zeros ignored', () => {
  const m = C.lumaIndex(FILE, ['123']);
  assert.strictEqual(m.size, 1); assert(m.get('123|2026-12-10'));
});
t('groups: copay / measures / consent & forms', () => {
  assert.strictEqual(C.lumaGroup('Luma Pay Link'), 'copay'); assert.strictEqual(C.lumaGroup('Luma Pay Form'), 'copay'); assert.strictEqual(C.lumaGroup('Tokenized Card on File'), 'forms'); assert.strictEqual(C.lumaGroup('Financial Agreement'), 'forms');
  assert.strictEqual(C.lumaGroup('PHQ-9'), 'measures'); assert.strictEqual(C.lumaGroup('Cross-Cutting Symptom Measure'), 'measures');
  assert.strictEqual(C.lumaGroup('Treatment Consent Form'), 'forms'); assert.strictEqual(C.lumaGroup('Patient Information'), 'forms');
});
t('not roomed: the patient’s own progress, no tasks', () => {
  const s = C.lumaState(row(['completed', 'pending', 'pending', 'pending']), null);
  assert.strictEqual(s.phase, 'pre'); assert.deepStrictEqual(P(s), { tone: 'warn', text: 'Check-in 1 of 5' });
  assert.strictEqual(C.lumaOpenText(s), 'Copay; Measures: PHQ-9, GAD-7; Consent & forms: Tokenized Card on File');
  assert.deepStrictEqual(P(C.lumaState(row(['pending', 'pending', 'pending', 'pending']), { start: null })), { tone: 'muted', text: 'Check-in not started' });
  assert.deepStrictEqual(P(C.lumaState(row(['completed', 'completed', 'completed', 'completed']), null)), { tone: 'ok', text: 'Check-in complete' });
  assert.strictEqual(C.lumaState(row(['in-progress', 'pending', 'pending', 'pending']), null).started, true);
});
t('roomed: open items are tasks; copay is one "Collected" tick for the group', () => {
  const r = row(['completed', 'pending', 'pending', 'pending']);
  let s = C.lumaState(r, { start: 600 });
  assert.strictEqual(s.phase, 'clinic'); assert.strictEqual(s.open.length, 4); assert.strictEqual(s.due, 4000); assert.deepStrictEqual(P(s), { tone: 'bad', text: 'Check-in: 4 to do in clinic' });
  s = C.lumaState(r, { start: 600, ck: { copay: { at: 610, by: 'Tech T' } } });
  assert.strictEqual(s.open.length, 3, 'copay cleared by one tick; card on file is a form');
  s = C.lumaState(r, { start: 600, ck: { copay: { at: 610 }, 'PHQ-9': { at: 611 }, 'GAD-7': { at: 612 }, 'Tokenized Card on File': { at: 613 } } });
  assert(s.complete); assert.deepStrictEqual(P(s), { tone: 'ok', text: 'Check-in finished in clinic' });
});
t('discharged: still open until ticked; phase post', () => {
  const s = C.lumaState(row(['completed', 'completed', 'pending', 'completed']), { start: 600, out: { at: 700 } });
  assert.strictEqual(s.phase, 'post'); assert.strictEqual(s.complete, false); assert.strictEqual(C.lumaOpenText(s), 'Measures: GAD-7');
});
t('nothing due in Luma: copay needs no tick', () => {
  const r = row(['completed', 'completed', 'completed', 'pending', 'completed']);
  let s = C.lumaState({ ...r, copayCents: 0 }, { start: 600 });
  assert.strictEqual(s.due, 0); assert(s.complete); assert(s.items.find(x => x.g === 'copay').none);
  s = C.lumaState({ ...r, copayCents: 4000, paidCents: 4000 }, { start: 600 });
  assert.strictEqual(s.due, 0); assert(s.complete);
  s = C.lumaState({ ...r, copayCents: 4000, paidCents: 1500 }, { start: 600 });
  assert.strictEqual(s.due, 2500); assert.strictEqual(s.open.length, 1);
  s = C.lumaState({ ...r, copayCents: null }, null);
  assert.strictEqual(s.due, null); assert.strictEqual(s.open.length, 1, 'unknown copay still needs a tick');
});
t('not roomed: ticks done early count, pill says finished in clinic', () => {
  const s = C.lumaState(row(['completed', 'completed', 'completed', 'pending', 'completed']), { ck: { copay: { at: 500 } } });
  assert.strictEqual(s.phase, 'pre'); assert(s.complete); assert.deepStrictEqual(P(s), { tone: 'ok', text: 'Check-in finished in clinic' });
});
t('no checklist, duplicate items, money', () => {
  assert.strictEqual(C.lumaState({ lists: [] }, null), null);
  const s = C.lumaState({ lists: [{ items: [{ n: 'PHQ-9', s: 'pending' }] }, { items: [{ n: 'PHQ-9', s: 'pending' }] }] }, null);
  assert.strictEqual(s.total, 1);
  assert.strictEqual(C.lumaMoney(4000), '$40'); assert.strictEqual(C.lumaMoney(4050), '$40.50'); assert.strictEqual(C.lumaMoney(null), '');
});
console.log(`${n} passed`);
