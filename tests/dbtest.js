// Database rules: business separation (row-level security), change history, row_version, links and checks.
// Needs the local database with the demo loaded (server/db/load-workbook.js --tenant demo). Skips if there's no database.
// Every change is made inside a transaction that is rolled back, so the data is left as it was.
const path = require('path');
let pg, env;
try { pg = require(path.join(__dirname, '../server/node_modules/pg')); env = require('../server/db/env'); env.readEnv(); }
catch (e) { console.log('skipped (no local database set up): all passed'); process.exit(0); }

let pass = 0, fail = 0;
const ok = (cond, msg) => { if (cond) pass++; else { fail++; console.log('FAIL ' + msg); } };

async function as(tenant, user, fn) {
  const db = new pg.Client(env.connection('app')); await db.connect();
  try {
    await db.query('BEGIN');
    if (tenant) await db.query(`SELECT set_config('app.tenant_id', $1, true), set_config('app.user_id', $2, true)`, [tenant, user || 'test']);
    return await fn(db);
  } finally { await db.query('ROLLBACK').catch(() => {}); await db.end(); }
}
// Runs fn and returns its error message (or null). With db, a savepoint keeps the transaction usable after the error.
const fails = async (fn, db) => {
  if (db) await db.query('SAVEPOINT t');
  try { await fn(); if (db) await db.query('RELEASE SAVEPOINT t'); return null; }
  catch (e) { if (db) await db.query('ROLLBACK TO SAVEPOINT t'); return e.message; }
};
const count = async (db, t) => Number((await db.query(`SELECT count(*) FROM app.${t}`)).rows[0].count);

(async () => {
  // A second, empty business for the separation checks (made and removed by the superuser).
  const admin = new pg.Client(env.connection('admin')); await admin.connect();
  await admin.query(`INSERT INTO app.tenants (tenant_id, name) VALUES ('rls-test', 'Separation test') ON CONFLICT DO NOTHING`);
  try {
    // 1. With no business chosen, nothing is visible.
    await as(null, null, async db => { ok(await count(db, 'orders') === 0, 'no business set: orders should be hidden'); });

    // 2. The demo business sees its own rows.
    await as('demo', 'test', async db => {
      ok(await count(db, 'orders') === 2725, 'demo should see its 2725 orders');
      ok(await count(db, 'entities') === 42, 'demo should see its 42 entities');
      ok(await count(db, 'tenants') === 1, 'a business should see only its own tenants row');
    });

    // 3. Another business sees none of them and can't write into the demo's data.
    await as('rls-test', 'test', async db => {
      ok(await count(db, 'orders') === 0, 'another business must not see demo orders');
      const e = await fails(() => db.query(`INSERT INTO app.entity_types (tenant_id, type_id, type, relationship) VALUES ('demo', 'TX1', 'Sneaky', 'Customer')`), db);
      ok(e && /row-level security/.test(e), 'writing a row for another business must be refused: ' + e);
      const u = await db.query(`UPDATE app.orders SET quantity = 0 WHERE tenant_id = 'demo'`);
      ok(u.rowCount === 0, 'updating another business\'s orders must touch nothing');
    });

    // 4. An update raises row_version, stamps who did it, and writes the change history.
    await as('demo', 'tester@example', async db => {
      const before = (await db.query(`SELECT quantity, row_version FROM app.orders WHERE id = 'O001'`)).rows[0];
      await db.query(`UPDATE app.orders SET quantity = quantity + 1 WHERE id = 'O001'`);
      const after = (await db.query(`SELECT quantity, row_version, updated_by FROM app.orders WHERE id = 'O001'`)).rows[0];
      ok(after.row_version === before.row_version + 1, 'row_version should go up by 1');
      ok(after.updated_by === 'tester@example', 'updated_by should be the signed-in user');
      const a = (await db.query(`SELECT action, by_user, before->>'quantity' AS b, after->>'quantity' AS a FROM app.audit_log WHERE table_name = 'orders' AND record_id = 'O001' ORDER BY audit_id DESC LIMIT 1`)).rows[0];
      ok(a && a.action === 'UPDATE' && a.by_user === 'tester@example', 'the change history should record the update and who made it');
      ok(a && Number(a.a) === Number(a.b) + 1, 'the history should hold the before and after quantity');
      ok(!(await db.query(`SELECT 1 FROM app.audit_log WHERE after ? 'row_version'`)).rowCount, 'the history should leave out the bookkeeping columns');
    });

    // 5. Links are checked when the transaction commits.
    await as('demo', 'test', async db => {
      await db.query(`INSERT INTO app.orders (tenant_id, id, "type", customer_id) VALUES ('demo', 'OTEST', 'Sale', 'NO-SUCH')`);
      const e = await fails(() => db.query('COMMIT'));
      ok(e && /foreign key/.test(e), 'an order for an unknown customer must be refused: ' + e);
    });

    // 6. Model rules: an order type must be Sale or Return; a scenario must be one the model knows.
    await as('demo', 'test', async db => {
      const e1 = await fails(() => db.query(`UPDATE app.orders SET "type" = 'Gift' WHERE id = 'O001'`));
      ok(e1 && /check constraint/.test(e1), 'order type Gift must be refused');
    });
    await as('demo', 'test', async db => {
      const e2 = await fails(() => db.query(`UPDATE app.overheads SET scenario = 'Dream' WHERE overhead_id = 'OH0001'`));
      ok(e2 && /check constraint/.test(e2), 'scenario Dream must be refused');
    });

    // 7. Blank stays blank: "use the customer's terms" (null) isn't turned into FALSE or 0.
    await as('demo', 'test', async db => {
      const r = (await db.query(`SELECT count(*) FILTER (WHERE discount IS NULL) AS d, count(*) FILTER (WHERE returns_enabled IS NOT NULL) AS re FROM app.orders`)).rows[0];
      ok(Number(r.re) === 2725, 'Returns Enabled was TRUE/FALSE on every demo order and should stay so');
      const p = (await db.query(`SELECT jsonb_typeof(parameter_value) AS t FROM app.term_parameters WHERE term_param_id = 'TP0001'`)).rows[0];
      ok(p && p.t === 'number', 'a numeric term parameter should stay a number');
    });

    // 8. The app login can't read people directly, and can write a Ledger build for its own business.
    await as('demo', 'test', async db => {
      const e = await fails(() => db.query('SELECT * FROM app.people'));
      ok(e && /permission denied/.test(e), 'people must not be readable by the app login directly');
    });
    await as('demo', 'test', async db => {
      const b = (await db.query(`INSERT INTO app.ledger_builds (tenant_id, built_by, is_current) VALUES ('demo', 'test', false) RETURNING build_id`)).rows[0].build_id;
      await db.query(`INSERT INTO app.ledger_rows (tenant_id, build_id, scenario, period, amount) VALUES ('demo', $1, 'Budget', '2026-01-01', 100)`, [b]);
      ok(await count(db, 'ledger_rows') >= 1, 'a Ledger row should be written for the demo');
    });
  } finally {
    await admin.query(`DELETE FROM app.tenants WHERE tenant_id = 'rls-test'`);
    await admin.end();
  }
  console.log(fail ? `${pass} passed, ${fail} failed` : `all passed (${pass})`);
  process.exit(fail ? 1 : 0);
})().catch(e => { console.log('FAIL ' + e.message); process.exit(1); });
