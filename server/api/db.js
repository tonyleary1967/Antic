// The database pool, and transactions run for one business and person (row-level security applies to everything).
const pg = require('pg');
const { connection } = require('../db/env');

// numeric comes back as a number (it's stored exactly; the panel works in JavaScript numbers, as Excel does in doubles);
// date stays 'YYYY-MM-DD' so no time zone can shift it; bigint counts as numbers.
pg.types.setTypeParser(1700, v => v === null ? null : parseFloat(v));
pg.types.setTypeParser(1082, v => v);
pg.types.setTypeParser(20, v => v === null ? null : parseInt(v, 10));

let pool = null;
const getPool = () => pool || (pool = new pg.Pool(Object.assign(connection('app'), { max: 10 })));

/** Runs fn(client) in a transaction for a business and a person; commits, or rolls back on error. */
async function withTenant(tenant, user, fn) {
  if (!tenant) throw Object.assign(new Error('No business chosen'), { status: 400 });
  const c = await getPool().connect();
  try {
    await c.query('BEGIN');
    await c.query(`SELECT set_config('app.tenant_id', $1, true), set_config('app.user_id', $2, true)`, [tenant, user || null]);
    const out = await fn(c);
    await c.query('COMMIT');
    return out;
  } catch (e) {
    await c.query('ROLLBACK').catch(() => {});
    throw e;
  } finally { c.release(); }
}

async function close() { if (pool) { await pool.end(); pool = null; } }

module.exports = { withTenant, getPool, close };
