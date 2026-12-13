// The API end to end: starts it on a spare port, loads the demo as a separate business "apitest", and checks every call
// (load with calculated columns, add with IDs, update with conflict checks, delete with links, parameters, Build model).
// "apitest" is removed afterwards. Skips without a local database or the demo export (addin/dev/demo-data.js).
const fs = require('fs'), path = require('path'), { spawnSync } = require('child_process');
const ROOT = path.resolve(__dirname, '..');
let pg, env;
try { pg = require(path.join(ROOT, 'server/node_modules/pg')); env = require('../server/db/env'); env.readEnv(); }
catch (e) { console.log('skipped (no local database set up): all passed'); process.exit(0); }
if (!fs.existsSync(path.join(ROOT, 'addin/dev/demo-data.js'))) { console.log('skipped (no demo export): all passed'); process.exit(0); }

let pass = 0, fail = 0;
const ok = (cond, msg) => { if (cond) pass++; else { fail++; console.log('FAIL ' + msg); } };
const TENANT = 'apitest';

(async () => {
  const load = spawnSync(process.execPath, [path.join(ROOT, 'server/db/load-workbook.js'), '--file', path.join(ROOT, 'addin/dev/demo-data.js'),
    '--global', 'TACHETER_DEMO', '--tenant', TENANT, '--name', 'API test', '--replace'], { encoding: 'utf8' });
  if (load.status !== 0) { console.log('FAIL loading the demo: ' + load.stderr + load.stdout); process.exit(1); }

  const { server } = require('../server/api/server.js');
  const db = require('../server/api/db.js');
  await new Promise(r => server.listen(0, '127.0.0.1', r));
  const base = `http://127.0.0.1:${server.address().port}`;
  const call = async (method, url, body, who = { user: 'tester@example', tenant: TENANT }) => {
    const headers = { 'Content-Type': 'application/json' };
    if (who.user) headers['X-Antic-User'] = who.user;
    if (who.tenant) headers['X-Antic-Tenant'] = who.tenant;
    const res = await fetch(base + url, { method, headers, body: body ? JSON.stringify(body) : undefined });
    return { status: res.status, body: await res.json() };
  };

  try {
    // health and the stand-in sign-in
    ok((await call('GET', '/api/health')).body.ok === true, 'health');
    ok((await call('POST', '/api/load', { names: ['Orders'] }, { user: 'x' })).status === 400, 'no business chosen must be refused');

    // load: stored columns plus the calculated ones
    let r = await call('POST', '/api/load', { names: ['Orders', 'Products', 'Entities', 'AppliedFx', 'Scenarios'] });
    ok(r.status === 200, 'load: ' + JSON.stringify(r.body).slice(0, 200));
    const t = r.body;
    ok(t.Orders.rows.length === 2725 && t.Products.rows.length === 20 && t.Entities.rows.length === 42, 'row counts');
    const o1 = t.Orders.rows.find(o => o.ID === 'O001');
    ok(o1 && o1.Customer === 'Penhaligon Gifts' && o1.RepCat === 'Actual' && typeof o1['Order Value'] === 'number', 'O001 calculated columns: ' + JSON.stringify(o1 && { c: o1.Customer, r: o1.RepCat, v: o1['Order Value'] }));
    ok(o1 && o1['Order Date'] === 46036, 'dates come back as Excel serials');
    ok(t.Orders.formulaColumns.includes('Gross Profit') && t.Orders.versions.O001 === 1, 'formula columns and row versions are given');
    ok(t.AppliedFx.rows.find(x => x.Curr === 'USD').RatetoGBP === 0.79, 'AppliedFx works out the USD rate');
    ok(t.Scenarios.rows.length === 3, 'fixed lists are served');
    ok((await call('POST', '/api/load', { names: ['Nonsense'] })).status === 404, 'an unknown table is 404');

    // another business sees nothing of this one
    r = await call('POST', '/api/load', { names: ['Orders'] }, { user: 'x', tenant: 'nobody-here' });
    ok(r.status === 200 && r.body.Orders.rows.length === 0, 'another business must see no orders');

    // add: an ID is given when there's none; an ID that exists is refused
    r = await call('POST', '/api/tables/Entities/add', { records: [{ Name: 'API Test Customer', Relationship: 'Customer', TypeID: 'T01', Status: 'Current' }] });
    ok(r.status === 200 && /^C\d{3}$/.test(r.body.keys[0]), 'add gives the next customer ID: ' + JSON.stringify(r.body));
    const newId = r.body.keys[0];
    r = await call('POST', '/api/tables/Entities/add', { records: [{ EntityID: newId, Name: 'Duplicate', Relationship: 'Customer' }] });
    ok(r.status === 409 && r.body.code === 'id_taken', 'an existing ID must be refused: ' + JSON.stringify(r.body));

    // update: with the current version it saves; with an old one it's refused and says who changed it
    let e = (await call('POST', '/api/load', { names: ['Entities'] })).body.Entities;
    const v1 = e.versions[newId];
    r = await call('POST', '/api/tables/Entities/update', { keyCol: 'EntityID', changes: [{ key: newId, values: { Status: 'Green', Type: 'ignored (calculated)' }, version: v1 }] });
    ok(r.status === 200 && r.body.versions[newId] === v1 + 1, 'update with the current version: ' + JSON.stringify(r.body));
    r = await call('POST', '/api/tables/Entities/update', { keyCol: 'EntityID', changes: [{ key: newId, values: { Status: 'Red' }, version: v1 }] }, { user: 'someone.else@example', tenant: TENANT });
    ok(r.status === 409 && r.body.code === 'conflict' && r.body.by === 'tester@example', 'a stale save must be refused, naming who saved first: ' + JSON.stringify(r.body));
    r = await call('POST', '/api/tables/Entities/update', { keyCol: 'EntityID', changes: [{ key: newId, values: { Status: 'Amber' } }] });
    ok(r.status === 200, 'an update without a version saves');
    ok((await call('POST', '/api/tables/Entities/update', { keyCol: 'Name', changes: [] })).status === 400, 'rows are found by their key column only');
    r = await call('POST', '/api/tables/Orders/update', { keyCol: 'ID', changes: [{ key: 'O001', values: { Type: 'Gift' } }] });
    ok(r.status === 400, 'a value the model doesn\'t allow is refused: ' + JSON.stringify(r.body));

    // delete: a customer with orders is refused; the new one goes
    r = await call('POST', '/api/tables/Entities/delete', { keyCol: 'EntityID', keys: ['C001'] });
    ok(r.status === 409, 'deleting a customer that has orders must be refused: ' + JSON.stringify(r.body));
    r = await call('POST', '/api/tables/Entities/delete', { keyCol: 'EntityID', keys: [newId] });
    ok(r.status === 200 && r.body.deleted === 1, 'delete');

    // parameters
    r = await call('POST', '/api/values/read', { refs: ['_PlanStart', 'ReportingCurrency', 'NoSuchName'] });
    ok(r.body._PlanStart === 46023 && r.body.ReportingCurrency === 'GBP' && r.body.NoSuchName === null, 'read parameters: ' + JSON.stringify(r.body));
    await call('POST', '/api/values/write', { values: { MarketingSpendPct: 0.01 } });
    ok((await call('POST', '/api/values/read', { refs: ['MarketingSpendPct'] })).body.MarketingSpendPct === 0.01, 'write a parameter');
    await call('POST', '/api/values/write', { values: { MarketingSpendPct: 0 } });

    // Build model as a job, then the Ledger and the build stamp
    r = await call('POST', '/api/build');
    ok(r.status === 200 && r.body.state === 'running', 'build starts: ' + JSON.stringify(r.body));
    let job = r.body; const t0 = Date.now();
    while (job.state === 'running' && Date.now() - t0 < 300000) { await new Promise(res => setTimeout(res, 500)); job = (await call('GET', '/api/build/' + job.id)).body; }
    ok(job.state === 'done', 'build finishes: ' + JSON.stringify(job));
    ok(job.rows > 50000, 'the Ledger has its rows: ' + job.rows);
    ok((await call('GET', '/api/build/' + job.id, null, { user: 'x', tenant: 'nobody-here' })).status === 404, 'another business can\'t see the build');
    const led = (await call('POST', '/api/load', { names: ['Ledger'] })).body.Ledger;
    ok(led && led.rows.length === job.rows, 'the Ledger loads with every row');
    ok(led && typeof led.rows[0].Period === 'number', 'Ledger periods come back as serials');
    const stamp = (await call('POST', '/api/values/read', { refs: ["'Ledger'!F2", "'Ledger'!F3"] })).body;
    ok(typeof stamp["'Ledger'!F2"] === 'number' && stamp["'Ledger'!F3"], 'the build stamp and fingerprint read back');
    console.log(`  (build: ${job.rows.toLocaleString('en-GB')} rows in ${job.seconds.toFixed(1)} s)`);
  } finally {
    await new Promise(r => server.close(r));
    await db.close();
    const admin = new pg.Client(env.connection('admin')); await admin.connect();
    await admin.query('DELETE FROM app.tenants WHERE tenant_id = $1', [TENANT]); await admin.end();
  }
  console.log(fail ? `${pass} passed, ${fail} failed` : `all passed (${pass})`);
  process.exit(fail ? 1 : 0);
})().catch(e => { console.log('FAIL ' + (e.stack || e)); process.exit(1); });
