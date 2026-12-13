// Parity: shared/derive.js against the values Excel itself worked out.
// Reads a workbook export holding every calculated value as Excel computed it with the CURRENT template formulas, keeps
// only the stored input columns (as the database does, with Q1-Q3 turned into SourcePrices), works the calculated
// columns out again in JavaScript, and compares every cell.
// The export (addin/dev/parity-data.js, not in git) is made from the demo by tools/make-parity-workbook.ps1, which
// writes the current template formulas into a copy and lets Excel recalculate it, then tools/export-mock.ps1:
//   node -e "<dump T.TEMPLATE to template.json>"   (see docs/database-design-proposal.md, Status)
//   & tools\make-parity-workbook.ps1 -Source 'demo\Tacheter Demo.xlsm' -Out <scratch>\parity-demo.xlsm -TemplateJson <scratch>\template.json
//   & tools\export-mock.ps1 -Source <scratch>\parity-demo.xlsm -Out 'addin\dev\parity-data.js' -Global TACHETER_PARITY
// (demo-data.js and mock-data.js predate the currency and duty formulas, so they aren't used here.)
// Usage: node tests/derivetest.js [--verbose]
const fs = require('fs'), path = require('path'), vm = require('vm');
const ROOT = path.resolve(__dirname, '..');
const S = require('../shared/schema.js');
const D = require('../shared/derive.js');
const verbose = process.argv.includes('--verbose');

function addin() {
  const ctx = { window: {}, document: { createElement: () => ({}) }, console };
  ctx.window.window = ctx.window; vm.createContext(ctx);
  for (const f of ['util.js', 'model.js', 'stock.js'])
    vm.runInContext(fs.readFileSync(path.join(ROOT, 'addin/src/js', f), 'utf8').replace(/^window\.T = window\.T \|\| \{\};/m, 'window.T = window.T || {}; var T = window.T;'), ctx);
  return ctx.window.T;
}
function readExport(file, global) {
  const ctx = { window: {} }; ctx.window.window = ctx.window; vm.createContext(ctx);
  vm.runInContext(fs.readFileSync(file, 'utf8'), ctx);
  return ctx.window[global];
}
const blank = v => v === null || v === undefined || v === '';

// Same "no input values" rule as the loader and the panel's loadTables
function rowsOf(table, def) {
  const cols = table.columns, inputs = new Set(def ? def.cols.map(c => c.n) : cols);
  return table.rows.map(r => Object.fromEntries(cols.map((c, i) => [c, r[i]])))
    .filter(o => Object.keys(o).some(k => inputs.has(k) && !blank(o[k])));
}

function same(actual, expected) {
  if (expected === '#ERR') return typeof actual === 'number' && Number.isNaN(actual);
  if (typeof expected === 'number') {
    if (typeof actual !== 'number' || Number.isNaN(actual)) return blank(actual) && expected === 0;
    return Math.abs(actual - expected) <= 1e-9 * Math.max(1, Math.abs(expected));
  }
  if (blank(expected)) return blank(actual) || actual === 0;
  if (typeof expected === 'boolean') return actual === expected;
  return String(actual) === String(expected);
}

function check(file, global, T) {
  const wb = readExport(file, global);
  if (!wb) return { skipped: true };
  // Inputs as the database holds them
  const inputs = {}, expected = {};
  for (const def of S.tables) {
    const src = wb.tables[def.name]; if (!src) continue;
    const full = rowsOf(src, def);
    expected[def.name] = full;
    inputs[def.name] = full.map(o => Object.fromEntries(def.cols.map(c => [c.n, o[c.n] === undefined ? null : o[c.n]])));
  }
  if (wb.tables.ElementSources) {
    const raw = rowsOf(wb.tables.ElementSources, null);
    const have = wb.tables.SourcePrices ? rowsOf(wb.tables.SourcePrices, S.byName.SourcePrices) : [];
    inputs.SourcePrices = (inputs.SourcePrices || []).concat(T.breaksToMigrate(raw, have));
  }
  const params = Object.fromEntries(Object.entries(wb.names || {}).filter(([k]) => /^[A-Za-z_]\w*$/.test(k)));
  const out = D.all(inputs, params, { today: Math.floor((Date.now() - Date.UTC(1899, 11, 30)) / 86400000) });

  const results = [];
  const compare = (name, cols, got, exp) => {
    for (const c of cols) {
      let n = 0, bad = [], maxDiff = 0;
      for (let i = 0; i < exp.length; i++) {
        if (!(c in exp[i])) continue;
        n++;
        const a = got[i] ? got[i][c] : undefined, e = exp[i][c];
        if (typeof a === 'number' && typeof e === 'number') maxDiff = Math.max(maxDiff, Math.abs(a - e));
        if (!same(a, e)) bad.push(`row ${i + 1} (${exp[i][Object.keys(exp[i])[0]]}): JS ${JSON.stringify(a)} vs Excel ${JSON.stringify(e)}`);
      }
      if (n) results.push({ table: name, col: c, n, bad, maxDiff });
    }
  };
  for (const def of S.tables) {
    if (!expected[def.name] || !def.derived) continue;
    const cols = def.derived.filter(c => wb.tables[def.name].columns.includes(c));
    compare(def.name, cols, out[def.name], expected[def.name]);
  }
  if (wb.tables.AppliedFx) compare('AppliedFx', ['Curr', 'RatetoGBP'], out.AppliedFx, rowsOf(wb.tables.AppliedFx, null).length ? rowsOf(wb.tables.AppliedFx, null) : []);
  return { results };
}

const T = addin();
let failed = 0, cells = 0, cols = 0;
for (const [file, global] of [['addin/dev/parity-data.js', 'TACHETER_PARITY']]) {
  const f = path.join(ROOT, file);
  if (!fs.existsSync(f)) { console.log(`(${file} not present: skipped)`); continue; }
  const r = check(f, global, T);
  if (r.skipped) continue;
  for (const x of r.results) {
    cells += x.n; cols++;
    if (x.bad.length) { failed++; console.log(`FAIL ${path.basename(file)} ${x.table}[${x.col}]: ${x.bad.length} of ${x.n} differ, e.g. ${x.bad.slice(0, 3).join('; ')}`); }
    else if (verbose) console.log(`ok   ${path.basename(file)} ${x.table}[${x.col}] ${x.n} cells, max difference ${x.maxDiff.toExponential(1)}`);
  }
}
console.log(failed ? `${failed} column(s) differ` : `all passed (${cols} calculated columns, ${cells} cells match Excel)`);
process.exit(failed ? 1 : 0);
