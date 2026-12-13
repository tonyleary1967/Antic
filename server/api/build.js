// Build model on the server: runs the add-in's own model code (readModelInputs, buildLedger, cases) against the
// database through DbStore - a T.store that reads and writes one business's tables - and writes the Ledger build.
// A build runs as a job: start() returns at once, status() says where it has got to.
const fs = require('fs'), path = require('path'), vm = require('vm');
const { withTenant } = require('./db');
const tables = require('./tables');

const ADDIN = path.resolve(__dirname, '../../addin/src/js');
// The add-in's model code, loaded once into its own context. Only files without screens' DOM work at load time.
const FILES = ['util.js', 'model.js', 'records.js', 'stock.js', 'ledger.js', 'analysis.js', 'screens/cases.js', 'screens/reports.js'];
let T = null;
function addin() {
  if (T) return T;
  const noop = () => {};
  const el = () => ({ style: {}, classList: { add: noop, remove: noop, toggle: noop }, setAttribute: noop, append: noop, appendChild: noop, addEventListener: noop });
  const ctx = { console, setTimeout, clearTimeout, Intl, Date, Math, JSON, Map, Set, WeakMap, Promise, TextEncoder,
    document: { createElement: el, createElementNS: el, createTextNode: el, addEventListener: noop, querySelector: () => null, body: el() },
    localStorage: { getItem: () => null, setItem: noop }, location: { search: '' } };
  ctx.window = ctx; ctx.window.addEventListener = noop; vm.createContext(ctx);
  for (const f of FILES)
    vm.runInContext(fs.readFileSync(path.join(ADDIN, f), 'utf8').replace(/^window\.T = window\.T \|\| \{\};/m, 'window.T = window.T || {}; var T = window.T;'), ctx, { filename: f });
  return (T = ctx.window.T);
}

/** A T.store for one business, backed by the database. Excel-only calls (sheets, names, formats) do nothing. */
class DbStore {
  constructor(tenant, user) { this.tenant = tenant; this.user = user; this.isLive = true; }
  run(fn) { return withTenant(this.tenant, this.user, fn); }
  async loadTables(names) { return this.run(c => tables.loadTables(c, names)); }
  async readValues(refs) { return this.run(c => tables.readValues(c, refs)); }
  async writeValues(map) { return this.run(c => tables.writeValues(c, map)); }
  async addRows(name, records) { return this.run(c => tables.addRows(c, name, records)); }
  async updateRows(name, keyCol, changes) { return this.run(c => tables.updateRows(c, name, keyCol, changes)); }
  async deleteRows(name, keyCol, keys) { return this.run(c => tables.deleteRows(c, name, keyCol, keys)); }
  // the database already has every table and column
  async ensureTable() { return false; }
  async ensureColumns() { return []; }
  async dropEmptyColumns() { return []; }
  async tableColumn() { return null; }
  // sheets, names and formats belong to Excel
  async ensureNames() {} async setNames() {} async writeCells() {} async formatColumns() {} async writeSheet() {} async activateSheet() {}
}

const jobs = new Map();
let nextJob = 1;

/** Starts a build for a business; returns the job at once. */
function start(tenant, user) {
  for (const j of jobs.values()) if (j.tenant === tenant && j.state === 'running') return j;   // one build per business at a time
  const job = { id: String(nextJob++), tenant, user, state: 'running', step: 'Starting…', started: Date.now(), rows: null, seconds: null, error: null, cases: null };
  jobs.set(job.id, job);
  run(job).catch(e => { job.state = 'failed'; job.error = `${job.step.replace(/…$/, '')}: ${e.message || e}`; });
  return job;
}
const status = id => jobs.get(String(id)) || null;

async function run(job) {
  const T = addin();
  const store = new DbStore(job.tenant, job.user);
  const step = async text => { job.step = text; };
  const inputs = await T.readModelInputs(store, step);
  await step('Modelling Base…');
  const result = T.buildLedger(inputs);
  const sets = T.caseValueSets(inputs.tables.Cases, inputs.tables.CaseValues, inputs.values);
  for (const cs of sets) {
    await step(`Modelling ${cs.name}…`);
    const r = T.buildLedger({ tables: inputs.tables, values: cs.values }, { caseName: cs.name, baseValues: inputs.values });
    result.rows.push(...r.rows);
  }
  await step(`Writing ${result.rows.length.toLocaleString('en-GB')} Ledger rows…`);
  const seconds = (Date.now() - job.started) / 1000;
  const fingerprint = T.ledgerFingerprint(inputs);
  job.buildId = await withTenant(job.tenant, job.user, c => tables.writeLedger(c, result.rows, { fingerprint, seconds }));
  job.rows = result.rows.length;
  job.cases = [T.BASE_CASE, ...sets.map(s => s.name)];
  job.seconds = (Date.now() - job.started) / 1000;
  job.step = 'Done';
  job.state = 'done';
}

module.exports = { start, status, DbStore, addin };
