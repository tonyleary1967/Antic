// Reads the local database settings from %USERPROFILE%\.antic\postgres-dev.env (KEY=value lines).
// That file holds the passwords; it lives outside the repository and OneDrive and is never committed.
const fs = require('fs'), os = require('os'), path = require('path');

function readEnv(file = process.env.ANTIC_DB_ENV || path.join(os.homedir(), '.antic', 'postgres-dev.env')) {
  if (!fs.existsSync(file)) throw new Error(`Database settings not found: ${file}`);
  const out = {};
  for (const line of fs.readFileSync(file, 'utf8').split(/\r?\n/)) {
    const m = line.match(/^\s*([A-Z_][A-Z0-9_]*)\s*=\s*(.*)\s*$/);
    if (m) out[m[1]] = m[2];
  }
  return out;
}

// Connection settings for the pg driver: as the app (row-level security applies) or as the superuser (migrations).
function connection(as = 'app') {
  const e = readEnv();
  const base = { host: e.PGHOST || 'localhost', port: Number(e.PGPORT || 5432), database: e.PGDATABASE || 'antic_dev' };
  return as === 'admin'
    ? Object.assign(base, { user: e.PG_SUPERUSER || 'postgres', password: e.PG_SUPERUSER_PASSWORD })
    : Object.assign(base, { user: e.PGUSER || 'antic_app', password: e.PGPASSWORD });
}

module.exports = { readEnv, connection };
