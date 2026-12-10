// Every inline <script> in src/taskpane.html and the built taskpane.html parses (catches a stray character that breaks the whole pane).
//   node tests/parse.test.js
const fs = require('fs'), path = require('path'), assert = require('assert');
let n = 0;
for (const f of ['src/taskpane.html', 'taskpane.html']) {
  const s = fs.readFileSync(path.join(__dirname, '..', f), 'utf8'), re = /<script>([\s\S]*?)<\/script>/g; let m;
  while ((m = re.exec(s))) { assert.doesNotThrow(() => new Function(m[1]), `${f}: inline script doesn't parse`); n++; }
}
for (const f of ['notify.js']) { new Function(fs.readFileSync(path.join(__dirname, '..', f), 'utf8')); n++; }
assert(n >= 3); console.log(`${n} scripts parse`);
