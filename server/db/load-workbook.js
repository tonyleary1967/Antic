// Loads one business's data from a workbook export into the database.
// The export is the add-in's own format (tools/export-mock.ps1): window.<GLOBAL> = { tables: { Name: { columns, rows } }, names }.
// Usage: node server/db/load-workbook.js --file addin/dev/demo-data.js --global TACHETER_DEMO --tenant demo --name "Demo cards" [--replace]
// Rows are written through the app login with row-level security on, so the load also proves the separation rules.
const fs = require('fs'), path = require('path'), vm = require('vm');
const { Client } = require('pg');
const { connection } = require('./env');
const S = require('../../shared/schema.js');

const ROOT = path.resolve(__dirname, '..', '..');
const arg = (k, d) => { const i = process.argv.indexOf('--' + k); return i > 0 ? process.argv[i + 1] : d; };
const opts = { file: arg('file'), global: arg('global', 'TACHETER_DEMO'), tenant: arg('tenant'), name: arg('name'), replace: process.argv.includes('--replace') };
if (!opts.file || !opts.tenant) { console.error('Usage: --file <export.js> --global <NAME> --tenant <id> [--name "Business"] [--replace]'); process.exit(2); }

// The add-in's own helpers (dates, price-break migration), so the loader follows the same rules as the panel.
function addinHelpers() {
  const ctx = { window: {}, document: { createElement: () => ({}) }, console };
  ctx.window.window = ctx.window; vm.createContext(ctx);
  for (const f of ['util.js', 'model.js', 'stock.js'])
    vm.runInContext(fs.readFileSync(path.join(ROOT, 'addin/src/js', f), 'utf8').replace(/^window\.T = window\.T \|\| \{\};/m, 'window.T = window.T || {}; var T = window.T;'), ctx);
  return ctx.window.T;
}

function readExport(file, global) {
  const ctx = { window: {} }; ctx.window.window = ctx.window; vm.createContext(ctx);
  vm.runInContext(fs.readFileSync(path.resolve(file), 'utf8'), ctx);
  const d = ctx.window[global];
  if (!d || !d.tables) throw new Error(`${file} has no window.${global}.tables`);
  return d;
}

// ---------- value conversion (Excel value -> database value) ----------
const problems = [];
const blank = v => v === null || v === undefined || (typeof v === 'string' && v.trim() === '');
const serialToDate = s => new Date(Date.UTC(1899, 11, 30) + Math.round(s * 86400000));
function convert(v, type, where) {
  if (blank(v)) return null;
  switch (type) {
    case 'text': return String(v);
    case 'num': {
      const n = typeof v === 'number' ? v : Number(String(v).replace(/,/g, ''));
      if (Number.isFinite(n)) return n;
      problems.push(`${where}: "${v}" isn't a number; left blank`); return null;
    }
    case 'date': case 'datetime': {
      const n = typeof v === 'number' ? v : Number(v);
      if (!Number.isFinite(n)) { problems.push(`${where}: "${v}" isn't a date; left blank`); return null; }
      const d = serialToDate(n);
      return type === 'date' ? d.toISOString().slice(0, 10) : d.toISOString();
    }
    case 'bool': {
      if (v === true || v === false) return v;
      const s = String(v).trim().toUpperCase();
      if (s === 'TRUE') return true; if (s === 'FALSE') return false;
      problems.push(`${where}: "${v}" isn't TRUE or FALSE; left blank`); return null;
    }
    case 'json': {
      if (typeof v !== 'string') return JSON.stringify(v);
      try { JSON.parse(v); return v; } catch (e) { return JSON.stringify(v); }
    }
    case 'value': return JSON.stringify(v);   // a number stays a number, text stays text
    default: throw new Error('Unknown type ' + type);
  }
}

// Rows of one workbook table as objects keyed by Excel header, with empty template rows left out.
function objects(table, def) {
  const cols = table.columns || table.headers;
  const inputs = new Set(def.cols.map(c => c.n));
  return table.rows.map(r => Object.fromEntries(cols.map((c, i) => [c, r[i]])))
    .filter(o => Object.keys(o).some(k => inputs.has(k) && !blank(o[k])));
}

async function insertRows(db, def, rows) {
  const cols = def.cols, q = id => '"' + id + '"';
  const sqlCols = ['tenant_id'].concat(cols.map(c => c.db));
  for (let i = 0; i < rows.length; i += 400) {
    const chunk = rows.slice(i, i + 400), params = [], tuples = [];
    for (const r of chunk) {
      const vals = [opts.tenant].concat(cols.map(c => r[c.n]));
      tuples.push('(' + vals.map((v, j) => { params.push(v); const t = j ? cols[j - 1].type : 'text'; return '$' + params.length + (t === 'json' || t === 'value' ? '::jsonb' : ''); }).join(', ') + ')');
    }
    await db.query(`INSERT INTO app.${def.db} (${sqlCols.map(q).join(', ')}) VALUES ${tuples.join(', ')}`, params);
  }
}

(async () => {
  const T = addinHelpers();
  const wb = readExport(opts.file, opts.global);
  const admin = new Client(connection('admin')); await admin.connect();
  try {
    const exists = (await admin.query('SELECT 1 FROM app.tenants WHERE tenant_id = $1', [opts.tenant])).rowCount > 0;
    if (exists && !opts.replace) throw new Error(`Business "${opts.tenant}" already exists. Add --replace to delete its data and load again.`);
    if (exists) await admin.query('DELETE FROM app.tenants WHERE tenant_id = $1', [opts.tenant]);   // cascades to every table
    await admin.query('INSERT INTO app.tenants (tenant_id, name) VALUES ($1, $2)', [opts.tenant, opts.name || opts.tenant]);
  } finally { await admin.end(); }

  const db = new Client(connection('app')); await db.connect();
  const counts = []; let migrated = [];
  try {
    await db.query('BEGIN');
    await db.query(`SELECT set_config('app.tenant_id', $1, true), set_config('app.user_id', $2, true)`, [opts.tenant, 'loader']);

    // Price breaks: sources with no SourcePrices rows get them from their old Q1-Q3 columns, as the panel does.
    const srcTable = wb.tables.ElementSources, priceTable = wb.tables.SourcePrices;
    const rawSources = srcTable ? srcTable.rows.map(r => Object.fromEntries((srcTable.columns).map((c, i) => [c, r[i]]))) : [];
    const prices = priceTable ? objects(priceTable, S.byName.SourcePrices) : [];
    migrated = T.breaksToMigrate(rawSources.filter(s => s.SourceID), prices);

    for (const def of S.tables) {
      const src = wb.tables[def.name];
      let rows = src ? objects(src, def) : [];
      if (def.name === 'SourcePrices') rows = rows.concat(migrated);
      if (def.name === 'Products') {
        const os = rows.filter(r => Number(r.OpeningStock) > 0);
        if (os.length) problems.push(`Products: ${os.length} product(s) have an OpeningStock value, which isn't carried online (use the OpeningStock table per element): ${os.map(r => r.ProductID).join(', ')}`);
      }
      const keyless = rows.filter(r => blank(r[def.key]));
      if (keyless.length) problems.push(`${def.name}: ${keyless.length} row(s) without ${def.key} left out`);
      rows = rows.filter(r => !blank(r[def.key]));
      const seen = new Set();
      rows = rows.filter(r => { const k = String(r[def.key]); if (seen.has(k)) { problems.push(`${def.name}: duplicate ${def.key} ${k} left out`); return false; } seen.add(k); return true; });
      const out = rows.map(r => Object.fromEntries(def.cols.map(c => [c.n, convert(r[c.n], c.type, `${def.name} ${r[def.key]} ${c.n}`)])));
      if (out.length) await insertRows(db, def, out);
      counts.push([def.name, out.length]);
    }

    // Parameters: every plain workbook name with a value (the list names such as _CustomerIDs aren't exported as values).
    const names = Object.entries(wb.names || {}).filter(([k, v]) => /^[A-Za-z_][A-Za-z0-9_]*$/.test(k) && !blank(v));
    for (const [k, v] of names)
      await db.query('INSERT INTO app.parameters (tenant_id, name, value) VALUES ($1, $2, $3::jsonb)', [opts.tenant, k, JSON.stringify(v)]);
    counts.push(['(parameters)', names.length]);

    await db.query('COMMIT');   // deferred links are checked here
  } catch (e) {
    await db.query('ROLLBACK').catch(() => {});
    const detail = e.detail ? `\n  ${e.detail}` : '', where = e.constraint ? ` [${e.constraint}]` : '';
    throw new Error(e.message + where + detail);
  } finally { await db.end(); }

  for (const [t, n] of counts) if (n) console.log(`${String(n).padStart(6)}  ${t}`);
  console.log(`Loaded business "${opts.tenant}" from ${path.basename(opts.file)}${migrated.length ? ` (${migrated.length} price breaks made from Q1-Q3)` : ''}.`);
  if (problems.length) { console.log(`\n${problems.length} note(s):`); for (const p of problems.slice(0, 60)) console.log('  - ' + p); }
})().catch(e => { console.error('Load failed: ' + e.message); process.exit(1); });
