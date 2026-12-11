// MADRS due: one visit per mark (monthly, or the last visit before 30 days ahead of the auth expiring), never every visit.
//   node tests/madrs-due.test.js
// Runs needsMadrs / madrsDue from src/taskpane.html in Node. FICTIONAL MRNs only.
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
const NEED = ['MADRS_DAYS', 'madrsDue', 'needsMadrs'];
const ser = (y, m, d) => Math.round(Date.UTC(y, m - 1, d) / 864e5) + 25569, N = (m, d) => ser(2026, m, d);
function make(today, A, P){
  const C = { console }; vm.createContext(C);
  Object.assign(C, { S: { A } });
  vm.runInContext(`const todaySerial = () => ${today};\n` + NEED.map(chunk).join('\n') + `\nObject.assign(globalThis, { madrsDue, needsMadrs });`, C);
  return C;
}
// Tue/Fri visits from 11/3 through 12/29
const visits = mrn => { const L = []; for (let d = N(11, 3); d <= N(12, 29); d++){ const w = (d - 25569 + 4) % 7; if (w === 2 || w === 5) L.push({ mrn, date: d, active: true }); } return L; };
const pt = o => ({ mrn: '900301', status: 'Active', ...o });
let n = 0; const t = (name, fn) => { fn(); n++; console.log('ok', name); };
const dueDays = (P, A, from, to) => { const out = []; for (let d = from; d <= to; d++){ if (!A.some(a => a.date === d)) continue; if (make(d, A, P).needsMadrs(P)) out.push(d); } return out; };

t('monthly: due only from the last visit before Last MADRS + 30, not the 8 visits before it', () => {
  const A = visits('900301'), p = pt({ lastMadrs: N(11, 3), authExp: N(3, 1) + 365 });   // auth far away
  const d = make(N(11, 4), A, p).madrsDue(p);
  assert.strictEqual(d.why, 'monthly'); assert.strictEqual(d.from, N(12, 1));   // Tue 12/1 is the last visit on or before 12/3
  for (let x = N(11, 4); x < N(12, 1); x++) assert.strictEqual(make(x, A, p).needsMadrs(p), false);
  assert.strictEqual(make(N(12, 1), A, p).needsMadrs(p), true);
});
t('collected at that visit: quiet for the next month', () => {
  const A = visits('900301'), p = pt({ lastMadrs: N(12, 1), authExp: N(3, 1) + 365 });
  assert.strictEqual(make(N(12, 4), A, p).needsMadrs(p), false);
  assert.strictEqual(make(N(12, 4), A, p).madrsDue(p).from, N(12, 29));
});
t('auth: due at the last visit before the 30-day mark, even when the monthly one is later', () => {
  const A = visits('900301'), p = pt({ lastMadrs: N(11, 20), authExp: N(12, 20) });   // auth mark 11/20, collected that day
  const q = pt({ lastMadrs: N(11, 6), authExp: N(12, 27) });   // auth mark 11/27 (Fri visit); monthly mark 12/6
  const d = make(N(11, 10), A, q).madrsDue(q); assert.strictEqual(d.why, 'auth'); assert.strictEqual(d.from, N(11, 27));
  assert.strictEqual(make(N(11, 24), A, q).needsMadrs(q), false); assert.strictEqual(make(N(11, 27), A, q).needsMadrs(q), true);
  // p: collected exactly on the auth mark -> met
  assert.strictEqual(make(N(11, 24), A, p).madrsDue(p).why, 'monthly');
});
t('auth mark met by a MADRS a few days before it (grace), so it doesn’t fire twice in a week', () => {
  const A = visits('900301'), p = pt({ lastMadrs: N(11, 24), authExp: N(12, 27) });   // collected Tue 11/24, auth mark Fri 11/27
  assert.strictEqual(make(N(11, 27), A, p).needsMadrs(p), false);
});
t('nothing booked before the mark: due from the mark itself; no MADRS on file: auth rule only', () => {
  const p = pt({ lastMadrs: N(11, 3), authExp: N(6, 1) + 365 });
  assert.strictEqual(make(N(11, 4), [], p).madrsDue(p).from, N(12, 3));
  const q = pt({ authExp: N(6, 1) + 365 }); assert.strictEqual(make(N(11, 4), visits('900301'), q).needsMadrs(q), false);
  const r = pt({}); assert.strictEqual(make(N(11, 4), visits('900301'), r).madrsDue(r), null);
});
t('only Active / Pending patients', () => {
  const p = pt({ status: 'Paused', lastMadrs: N(10, 1), authExp: N(12, 1) }); assert.strictEqual(make(N(11, 20), visits('900301'), p).needsMadrs(p), false);
});
t('across a 2-month run of twice-weekly visits it shows on 2 visits, not 16', () => {
  const A = visits('900301'), p0 = pt({ lastMadrs: N(10, 30), authExp: N(6, 1) + 365 });
  // simulate collection whenever it's due
  let p = { ...p0 }; const hits = [];
  for (let d = N(11, 3); d <= N(12, 29); d++){ if (!A.some(a => a.date === d)) continue; if (make(d, A, p).needsMadrs(p)){ hits.push(d); p = { ...p, lastMadrs: d }; } }
  assert.strictEqual(hits.length, 2, hits.map(h => h).join());
});
console.log(`\n${n} passed`);
