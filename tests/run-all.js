// Runs every worked-example set in this folder and reports each one's result.
// Usage: node tests/run-all.js
const { spawnSync } = require('child_process');
const fs = require('fs'), path = require('path');

const files = fs.readdirSync(__dirname).filter(f => /test\d*\.js$/.test(f) && f !== 'run-all.js').sort();
let bad = 0;
for (const f of files) {
  const r = spawnSync(process.execPath, [path.join(__dirname, f)], { encoding: 'utf8' });
  const out = (r.stdout + r.stderr).trim().split(/\r?\n/);
  const summary = out.filter(l => /pass|fail/i.test(l)).pop() || out.pop() || '';
  const failed = r.status !== 0 || /\b[1-9]\d* fail/i.test(summary) || /FAIL/.test(r.stdout);
  if (failed) bad++;
  console.log(`${failed ? 'FAIL' : 'ok  '}  ${f.padEnd(22)} ${summary}`);
}
console.log(bad ? `\n${bad} set(s) failed` : `\nAll ${files.length} sets passed`);
process.exit(bad ? 1 : 0);
