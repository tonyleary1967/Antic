// Reading and writing one business's tables, in the shape the panel's T.store uses (Excel column names, serial dates).
// Every function takes a client from withTenant(), so row-level security limits it to that business.
const S = require('../../shared/schema.js');
const D = require('../../shared/derive.js');
const V = require('../db/values');
const q = id => '"' + String(id).replace(/"/g, '""') + '"';
const fail = (status, message, extra) => Object.assign(new Error(message), { status }, extra || {});

const keyOf = def => def.cols.find(c => c.n === def.key);
const todaySerial = () => Math.floor((Date.now() - Date.UTC(1899, 11, 30)) / 86400000);
// Rows come back in ID order (shorter IDs first, so O99 comes before O100). Lookups that take "the first match"
// therefore follow creation order, as they follow row order in the workbook.
const orderBy = def => `length(${q(keyOf(def).db)}), ${q(keyOf(def).db)}`;

/** Every stored table and the parameters, as panel rows, plus each row's version: { tables, versions, params } */
async function readAll(c) {
  const tables = {}, versions = {};
  for (const def of S.tables) {
    const res = await c.query(`SELECT ${def.cols.map(x => q(x.db)).join(', ')}, row_version FROM app.${def.db} ORDER BY ${orderBy(def)}`);
    const kdb = keyOf(def).db;
    versions[def.name] = {};
    tables[def.name] = res.rows.map(r => {
      versions[def.name][r[kdb]] = r.row_version;
      return Object.fromEntries(def.cols.map(x => [x.n, V.fromDb(r[x.db], x.type)]));
    });
  }
  const params = Object.fromEntries((await c.query('SELECT name, value FROM app.parameters')).rows.map(r => [r.name, r.value]));
  return { tables, versions, params };
}

const LEDGER = S.ledger;
async function readLedger(c) {
  const b = (await c.query('SELECT build_id FROM app.ledger_builds WHERE is_current')).rows[0];
  if (!b) throw fail(404, 'The model has not been built yet: run Build model on the Reports screen');
  const res = await c.query(`SELECT ${LEDGER.map(x => q(x.db)).join(', ')} FROM app.ledger_rows WHERE build_id = $1`, [b.build_id]);
  return res.rows.map(r => Object.fromEntries(LEDGER.map(x => [x.n, V.fromDb(r[x.db], x.type)])));
}

/** T.store.loadTables(names): { Name: { columns, formulaColumns, rows, versions } }, with the calculated columns worked out */
async function loadTables(c, names) {
  const want = [...new Set(names || [])];
  const out = {};
  const needModel = want.some(n => S.byName[n] || n === 'AppliedFx');
  let all = null, derived = null;
  if (needModel) { all = await readAll(c); derived = D.all(all.tables, all.params, { today: todaySerial() }); }
  for (const n of want) {
    const def = S.byName[n];
    if (def) {
      const columns = def.cols.map(x => x.n).concat((def.derived || []).filter(d => !def.cols.some(x => x.n === d)));
      out[n] = { columns, formulaColumns: def.derived || [], rows: derived[n], versions: all.versions[n] };
    } else if (n === 'AppliedFx') {
      out[n] = { columns: ['Curr', 'RatetoGBP'], formulaColumns: ['Curr', 'RatetoGBP'], rows: derived.AppliedFx };
    } else if (S.lists[n]) {
      const l = S.lists[n];
      out[n] = { columns: l.columns, formulaColumns: [], rows: l.rows.map(r => Object.fromEntries(l.columns.map((col, i) => [col, r[i]]))) };
    } else if (n === 'Ledger') {
      out[n] = { columns: LEDGER.map(x => x.n), formulaColumns: [], rows: await readLedger(c) };
    } else throw fail(404, `Table ${n} isn't available online yet`, { code: 'no_table' });
  }
  return out;
}

/** The ID pattern a table uses (prefix and width), from its existing IDs: the most common one wins */
function idPattern(keys, fallbackPrefix) {
  const seen = new Map();
  for (const k of keys) { const m = String(k).match(/^(.*?)(\d+)$/); if (m) { const p = `${m[1]}|${m[2].length}`; seen.set(p, (seen.get(p) || 0) + 1); } }
  const best = [...seen.entries()].sort((a, b) => b[1] - a[1])[0];
  if (!best) return { prefix: fallbackPrefix, width: 3 };
  const [prefix, width] = best[0].split('|'); return { prefix, width: Number(width) };
}

/** T.store.addRows: records keyed by Excel column; stored columns only (calculated ones are ignored).
 *  A record without an ID is given the next one. An ID that already exists is refused, as someone else has added it. */
async function addRows(c, name, records) {
  const def = S.byName[name];
  if (!def) throw fail(404, `Table ${name} isn't available online yet`, { code: 'no_table' });
  if (!records || !records.length) return { keys: [] };
  const k = keyOf(def);
  // one writer per table at a time within a business, so two adds can't both take the same next ID
  await c.query(`SELECT pg_advisory_xact_lock(hashtext(app.current_tenant() || '|' || $1))`, [def.db]);
  const existing = (await c.query(`SELECT ${q(k.db)} AS k FROM app.${def.db}`)).rows.map(r => r.k);
  const taken = new Set(existing.map(x => String(x).toLowerCase()));
  const pat = idPattern(existing, def.key.replace(/ID$/, '').slice(0, 2).toUpperCase() || 'X');
  let next = Math.max(0, ...existing.map(x => { const m = String(x).match(/(\d+)$/); return m && String(x).startsWith(pat.prefix) ? Number(m[1]) : 0; })) + 1;
  const keys = [];
  for (const r of records) {
    let id = r[def.key];
    if (V.blank(id)) { do { id = pat.prefix + String(next++).padStart(pat.width, '0'); } while (taken.has(id.toLowerCase())); }
    else if (taken.has(String(id).toLowerCase())) throw fail(409, `${name}: ${id} already exists. Someone may have just added it: reload and try again.`, { code: 'id_taken', key: id });
    taken.add(String(id).toLowerCase()); keys.push(id);
    r.__id = id;
  }
  const cols = def.cols;
  for (let i = 0; i < records.length; i += 400) {
    const chunk = records.slice(i, i + 400), params = [], tuples = [];
    for (const r of chunk) {
      const vals = cols.map(x => x.n === def.key ? String(r.__id) : V.toDb(r[x.n], x.type, `${name} ${r.__id} ${x.n}`));
      tuples.push('(app.current_tenant(), ' + vals.map((v, j) => { params.push(v); return '$' + params.length + (['json', 'value'].includes(cols[j].type) ? '::jsonb' : ''); }).join(', ') + ')');
    }
    await c.query(`INSERT INTO app.${def.db} (tenant_id, ${cols.map(x => q(x.db)).join(', ')}) VALUES ${tuples.join(', ')}`, params);
  }
  for (const r of records) delete r.__id;
  return { keys };
}

/** T.store.updateRows(name, keyCol, [{ key, values, version? }]). With a version, a row someone else has saved since
 *  is refused (409) instead of being overwritten. Calculated columns in values are ignored. */
async function updateRows(c, name, keyCol, changes) {
  const def = S.byName[name];
  if (!def) throw fail(404, `Table ${name} isn't available online yet`, { code: 'no_table' });
  if (keyCol && keyCol !== def.key) throw fail(400, `${name} rows are found by ${def.key}, not ${keyCol}`);
  const k = keyOf(def), versions = {};
  for (const ch of changes || []) {
    const sets = [], params = [];
    for (const x of def.cols) {
      if (x.n === def.key || !(x.n in (ch.values || {}))) continue;
      params.push(V.toDb(ch.values[x.n], x.type, `${name} ${ch.key} ${x.n}`));
      sets.push(`${q(x.db)} = $${params.length}${['json', 'value'].includes(x.type) ? '::jsonb' : ''}`);
    }
    if (!sets.length) continue;
    params.push(String(ch.key));
    let where = `${q(k.db)} = $${params.length}`;
    if (ch.version != null) { params.push(ch.version); where += ` AND row_version = $${params.length}`; }
    const res = await c.query(`UPDATE app.${def.db} SET ${sets.join(', ')} WHERE ${where} RETURNING row_version`, params);
    if (!res.rowCount) {
      const now = (await c.query(`SELECT updated_by, updated_at FROM app.${def.db} WHERE ${q(k.db)} = $1`, [String(ch.key)])).rows[0];
      if (!now) throw fail(404, `${name}: ${ch.key} not found. It may have been deleted: reload.`, { code: 'not_found', key: ch.key });
      throw fail(409, `${name}: ${ch.key} was changed by ${now.updated_by || 'someone else'} at ${new Date(now.updated_at).toLocaleString('en-GB')} after you opened it. Reload to see their change, then make yours again.`,
        { code: 'conflict', key: ch.key, by: now.updated_by, at: now.updated_at });
    }
    versions[ch.key] = res.rows[0].row_version;
  }
  return { versions };
}

/** T.store.deleteRows(name, keyCol, keys) */
async function deleteRows(c, name, keyCol, keys) {
  const def = S.byName[name];
  if (!def) throw fail(404, `Table ${name} isn't available online yet`, { code: 'no_table' });
  if (keyCol && keyCol !== def.key) throw fail(400, `${name} rows are found by ${def.key}, not ${keyCol}`);
  const res = await c.query(`DELETE FROM app.${def.db} WHERE ${q(keyOf(def).db)} = ANY($1::text[])`, [(keys || []).map(String)]);
  return { deleted: res.rowCount };
}

// ---------- parameters (T.store.readValues / writeValues) ----------
const BUILT = "'Ledger'!F2", PRINT = "'Ledger'!F3";
async function readValues(c, refs) {
  const out = {};
  const names = (refs || []).filter(r => !String(r).includes('!'));
  const rows = names.length ? (await c.query('SELECT name, value FROM app.parameters WHERE name = ANY($1::text[])', [names])).rows : [];
  const have = new Map(rows.map(r => [r.name, r.value]));
  let build;
  for (const r of refs || []) {
    if (r === BUILT || r === PRINT) {
      build = build || (await c.query('SELECT built_at, fingerprint FROM app.ledger_builds WHERE is_current')).rows[0] || null;
      out[r] = !build ? null : r === PRINT ? build.fingerprint : V.toSerial(build.built_at);
    } else out[r] = have.has(r) ? have.get(r) : null;
  }
  return out;
}
async function writeValues(c, map) {
  for (const [name, v] of Object.entries(map || {})) {
    if (name.includes('!')) continue;   // sheet cells (the Ledger's build stamp) are kept by the build itself
    await c.query(`INSERT INTO app.parameters (tenant_id, name, value) VALUES (app.current_tenant(), $1, $2::jsonb)
                   ON CONFLICT (tenant_id, name) DO UPDATE SET value = EXCLUDED.value`, [name, JSON.stringify(v === undefined ? null : v)]);
  }
  return {};
}

// ---------- the Ledger (written by a build) ----------
/** Writes a build's rows and makes it the current build; keeps the one before it, deletes older ones. */
async function writeLedger(c, rows, info) {
  const b = (await c.query(`INSERT INTO app.ledger_builds (tenant_id, built_by, fingerprint, seconds, row_count)
    VALUES (app.current_tenant(), app.current_user_id(), $1, $2, $3) RETURNING build_id`, [info.fingerprint || null, info.seconds || null, rows.length])).rows[0].build_id;
  const cols = LEDGER.map(x => q(x.db)).join(', ');
  for (let i = 0; i < rows.length; i += 20000) {
    const chunk = rows.slice(i, i + 20000).map(r => Object.fromEntries(LEDGER.map(x => [x.db, x.type === 'date' ? (V.blank(r[x.n]) ? null : V.toDb(r[x.n], 'date')) : (r[x.n] === undefined ? null : r[x.n])])));
    await c.query(`INSERT INTO app.ledger_rows (tenant_id, build_id, ${cols})
      SELECT app.current_tenant(), $1, ${cols} FROM json_populate_recordset(NULL::app.ledger_rows, $2::json)`, [b, JSON.stringify(chunk)]);
  }
  await c.query('UPDATE app.ledger_builds SET is_current = false WHERE is_current');
  await c.query('UPDATE app.ledger_builds SET is_current = true WHERE build_id = $1', [b]);
  await c.query('DELETE FROM app.ledger_builds WHERE build_id NOT IN (SELECT build_id FROM app.ledger_builds ORDER BY build_id DESC LIMIT 2)');
  return b;
}

module.exports = { readAll, loadTables, addRows, updateRows, deleteRows, readValues, writeValues, writeLedger, idPattern };
