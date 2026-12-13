// Applies the numbered migrations in server/db/migrations that haven't been applied yet, in order, as the superuser.
// Usage: node server/db/migrate.js            (apply pending)
//        node server/db/migrate.js --status   (list applied and pending)
const fs = require('fs'), path = require('path');
const { Client } = require('pg');
const { connection } = require('./env');

(async () => {
  const db = new Client(connection('admin'));
  await db.connect();
  try {
    await db.query(`CREATE SCHEMA IF NOT EXISTS app;
      CREATE TABLE IF NOT EXISTS app.schema_migrations (name text PRIMARY KEY, applied_at timestamptz NOT NULL DEFAULT now())`);
    const done = new Set((await db.query('SELECT name FROM app.schema_migrations')).rows.map(r => r.name));
    const dir = path.join(__dirname, 'migrations');
    const files = fs.readdirSync(dir).filter(f => /^\d{3}_.*\.sql$/.test(f)).sort();
    if (process.argv.includes('--status')) {
      for (const f of files) console.log(`${done.has(f) ? 'applied' : 'pending'}  ${f}`);
      return;
    }
    let n = 0;
    for (const f of files.filter(f => !done.has(f))) {
      const sql = fs.readFileSync(path.join(dir, f), 'utf8');
      try {
        await db.query(sql);   // each file has its own BEGIN ... COMMIT
        await db.query('INSERT INTO app.schema_migrations (name) VALUES ($1)', [f]);
        console.log(`applied  ${f}`); n++;
      } catch (e) {
        await db.query('ROLLBACK').catch(() => {});
        throw new Error(`${f}: ${e.message}${e.position ? ` (at character ${e.position})` : ''}`);
      }
    }
    console.log(n ? `${n} migration(s) applied.` : 'Nothing to apply.');
  } finally { await db.end(); }
})().catch(e => { console.error('Migration failed: ' + e.message); process.exit(1); });
