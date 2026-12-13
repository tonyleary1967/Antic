// Antic online: the API (development). Plain Node http, no framework.
// Listens on this PC only (127.0.0.1). Sign-in is a stand-in for now: the X-Antic-User and X-Antic-Tenant headers say
// who and which business; Microsoft (Entra) sign-in replaces it at stage 2 (docs/online-setup-checklist.md).
// It also serves the add-in's pages (/src/...) and shared code (/shared/...), so the screens and the API share an address.
// Usage: node server/api/server.js     (ANTIC_API_PORT, default 8322)
const http = require('http'), fs = require('fs'), path = require('path');
const { withTenant, close } = require('./db');
const tables = require('./tables');
const build = require('./build');

const PORT = Number(process.env.ANTIC_API_PORT || 8322);
const HOST = '127.0.0.1';
const ROOT = path.resolve(__dirname, '../..');
const STATIC = { '/src/': path.join(ROOT, 'addin/src'), '/dev/': path.join(ROOT, 'addin/dev'), '/assets/': path.join(ROOT, 'addin/assets'), '/shared/': path.join(ROOT, 'shared') };
const TYPES = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8', '.css': 'text/css; charset=utf-8', '.json': 'application/json', '.png': 'image/png', '.svg': 'image/svg+xml', '.ico': 'image/x-icon' };

const fail = (status, message, extra) => Object.assign(new Error(message), { status }, extra || {});

function send(res, status, body) {
  const data = JSON.stringify(body);
  res.writeHead(status, { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store' });
  res.end(data);
}

function readBody(req, limit = 60 * 1024 * 1024) {
  return new Promise((resolve, reject) => {
    let size = 0; const parts = [];
    req.on('data', d => { size += d.length; if (size > limit) { reject(fail(413, 'Request too large')); req.destroy(); } else parts.push(d); });
    req.on('end', () => { const s = Buffer.concat(parts).toString('utf8'); try { resolve(s ? JSON.parse(s) : {}); } catch (e) { reject(fail(400, 'The request isn\'t valid JSON')); } });
    req.on('error', reject);
  });
}

/** Who is asking, for which business. Development stand-in; replaced by Entra tokens. */
function who(req) {
  const user = String(req.headers['x-antic-user'] || 'dev@localhost').slice(0, 200);
  const tenant = String(req.headers['x-antic-tenant'] || '').trim().toLowerCase();
  if (!tenant) throw fail(400, 'No business chosen (X-Antic-Tenant)');
  return { user, tenant };
}

/** Database errors -> clear messages with an HTTP status */
function explain(e) {
  if (e.status) return e;
  const map = { '23505': [409, 'That ID is already taken. Someone may have just added it: reload and try again.'],
    '23503': [409, 'This record is linked to another that is missing, or still used by others.'],
    '23514': [400, 'A value isn\'t one the model allows.'], '22P02': [400, 'A value has the wrong form.'], '22007': [400, 'A date isn\'t valid.'] };
  const m = map[e.code];
  if (m) return fail(m[0], `${m[1]}${e.detail ? ` (${e.detail})` : ''}`, { code: e.code, constraint: e.constraint });
  console.error(e);
  return fail(500, e.message || String(e));
}

const routes = [
  ['GET', /^\/api\/health$/, async () => ({ ok: true, time: new Date().toISOString() })],
  ['POST', /^\/api\/load$/, async (req, b) => { const { tenant, user } = who(req); return withTenant(tenant, user, c => tables.loadTables(c, b.names)); }],
  ['POST', /^\/api\/tables\/([A-Za-z]+)\/add$/, async (req, b, m) => { const { tenant, user } = who(req); return withTenant(tenant, user, c => tables.addRows(c, m[1], b.records)); }],
  ['POST', /^\/api\/tables\/([A-Za-z]+)\/update$/, async (req, b, m) => { const { tenant, user } = who(req); return withTenant(tenant, user, c => tables.updateRows(c, m[1], b.keyCol, b.changes)); }],
  ['POST', /^\/api\/tables\/([A-Za-z]+)\/delete$/, async (req, b, m) => { const { tenant, user } = who(req); return withTenant(tenant, user, c => tables.deleteRows(c, m[1], b.keyCol, b.keys)); }],
  ['POST', /^\/api\/values\/read$/, async (req, b) => { const { tenant, user } = who(req); return withTenant(tenant, user, c => tables.readValues(c, b.refs)); }],
  ['POST', /^\/api\/values\/write$/, async (req, b) => { const { tenant, user } = who(req); return withTenant(tenant, user, c => tables.writeValues(c, b.values)); }],
  ['POST', /^\/api\/build$/, async req => { const { tenant, user } = who(req); return build.start(tenant, user); }],
  ['GET', /^\/api\/build\/(\d+)$/, async (req, b, m) => {
    const { tenant } = who(req); const j = build.status(m[1]);
    if (!j || j.tenant !== tenant) throw fail(404, 'No such build');
    const { user, ...shown } = j; return shown;
  }]
];

function serveStatic(req, res, url) {
  if (url.pathname === '/') { res.writeHead(302, { Location: '/src/taskpane.html?online' }); return res.end(); }
  const base = Object.keys(STATIC).find(p => url.pathname.startsWith(p));
  if (!base) return false;
  const file = path.normalize(path.join(STATIC[base], decodeURIComponent(url.pathname.slice(base.length))));
  if (!file.startsWith(STATIC[base])) { res.writeHead(403); res.end(); return true; }
  fs.readFile(file, (err, data) => {
    if (err) { res.writeHead(404); return res.end('Not found'); }
    res.writeHead(200, { 'Content-Type': TYPES[path.extname(file).toLowerCase()] || 'application/octet-stream', 'Cache-Control': 'no-store' });
    res.end(data);
  });
  return true;
}

const server = http.createServer(async (req, res) => {
  const url = new URL(req.url, `http://${req.headers.host || 'localhost'}`);
  try {
    if (!url.pathname.startsWith('/api/')) { if (req.method === 'GET' && serveStatic(req, res, url)) return; throw fail(404, 'Not found'); }
    const r = routes.find(([m, re]) => m === req.method && re.test(url.pathname));
    if (!r) throw fail(404, 'No such API call');
    const body = req.method === 'POST' ? await readBody(req) : {};
    send(res, 200, await r[2](req, body, url.pathname.match(r[1])));
  } catch (err) {
    const e = explain(err);
    send(res, e.status || 500, { error: e.message, code: e.code || null, key: e.key || null, by: e.by || null, at: e.at || null });
  }
});

if (require.main === module) {
  server.listen(PORT, HOST, () => console.log(`Antic API on http://${HOST}:${PORT}  (screens: http://localhost:${PORT}/)`));
  const stop = () => server.close(() => close().then(() => process.exit(0)));
  process.on('SIGINT', stop); process.on('SIGTERM', stop);
}

module.exports = { server, PORT, HOST };
