// Antic licence codes (docs/trial-licence-proposal.md).
//
//   node tools\licence\make-licence.js --init
//       Creates the signing key once: the private key goes to %USERPROFILE%\.antic\licence-private.pem
//       (never in the repository), and the public key is written into addin\src\js\licence-key.js.
//   node tools\licence\make-licence.js --name "Tache" --kind Trial --days 60 [--start dd/mm/yyyy] [--note "sent to …"]
//   node tools\licence\make-licence.js --name "Tache" --kind Full --end 31/12/2027
//       Prints a code to send, and adds a row to docs\licences.md. Kinds: Trial, Full, Developer (test site only).
//   node tools\licence\make-licence.js --withdraw L0002
//       Adds the ID to addin\src\licences.json (published with the site): the code stops at once.
//   node tools\licence\make-licence.js --check <code>
//       Shows what a code says and whether its signature is good.
'use strict';
const fs = require('fs'), path = require('path'), os = require('os'), crypto = require('crypto');

const ROOT = path.resolve(__dirname, '..', '..');
const KEY_FILE = path.join(os.homedir(), '.antic', 'licence-private.pem');
const PUBLIC_JS = path.join(ROOT, 'addin', 'src', 'js', 'licence-key.js');
const REGISTER = path.join(ROOT, 'docs', 'licences.md');
const WITHDRAWN = path.join(ROOT, 'addin', 'src', 'licences.json');
const KINDS = ['Trial', 'Full', 'Developer'];

const b64url = buf => Buffer.from(buf).toString('base64').replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
const fromB64url = s => Buffer.from(s.replace(/-/g, '+').replace(/_/g, '/'), 'base64');
const iso = d => d.toISOString().slice(0, 10);
const uk = s => s.split('-').reverse().join('/');
function parseUk(s) {
  const m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(String(s || '').trim());
  if (!m) throw new Error(`Not a dd/mm/yyyy date: ${s}`);
  const d = new Date(Date.UTC(+m[3], +m[2] - 1, +m[1]));
  if (d.getUTCDate() !== +m[1]) throw new Error(`Not a real date: ${s}`);
  return d;
}
function args() {
  const out = {}, a = process.argv.slice(2);
  for (let i = 0; i < a.length; i++) {
    if (!a[i].startsWith('--')) continue;
    const k = a[i].slice(2), v = a[i + 1] && !a[i + 1].startsWith('--') ? a[++i] : true;
    out[k] = v;
  }
  return out;
}

/** The code: ANTIC1.<payload>.<signature>, both base64url; ECDSA P-256 / SHA-256, signature as r||s (what Web Crypto checks) */
function makeCode(payload, privateKey) {
  const body = b64url(JSON.stringify(payload));
  const sig = crypto.sign('sha256', Buffer.from('ANTIC1.' + body), { key: privateKey, dsaEncoding: 'ieee-p1363' });
  return 'ANTIC1.' + body + '.' + b64url(sig);
}
function readCode(code, publicKey) {
  const m = /^ANTIC1\.([A-Za-z0-9_-]+)\.([A-Za-z0-9_-]+)$/.exec(String(code).replace(/\s+/g, ''));
  if (!m) throw new Error('Not an Antic licence code');
  const payload = JSON.parse(fromB64url(m[1]).toString('utf8'));
  const ok = crypto.verify('sha256', Buffer.from('ANTIC1.' + m[1]), { key: publicKey, dsaEncoding: 'ieee-p1363' }, fromB64url(m[2]));
  return { payload, ok };
}
function loadPrivate() {
  if (!fs.existsSync(KEY_FILE)) throw new Error(`No signing key at ${KEY_FILE}. Run with --init first.`);
  return crypto.createPrivateKey(fs.readFileSync(KEY_FILE, 'utf8'));
}

function register() {
  if (!fs.existsSync(REGISTER)) {
    fs.writeFileSync(REGISTER, '# Antic licences issued\n\nMade by `tools/licence/make-licence.js`. No keys here: only what each code says.\n' +
      'A withdrawn code is listed in `addin/src/licences.json`, which is published with the site.\n\n' +
      '| ID | Holder | Kind | Start | End | Made | Note |\n|---|---|---|---|---|---|---|\n');
  }
  return fs.readFileSync(REGISTER, 'utf8');
}
function nextId(text) {
  const n = [...text.matchAll(/\|\s*L(\d{4})\s*\|/g)].map(m => +m[1]);
  return 'L' + String((n.length ? Math.max(...n) : 0) + 1).padStart(4, '0');
}

function main() {
  const a = args();
  if (a.init) {
    if (fs.existsSync(KEY_FILE)) throw new Error(`A signing key already exists at ${KEY_FILE}. Making a new one would stop every code already sent.`);
    const { privateKey, publicKey } = crypto.generateKeyPairSync('ec', { namedCurve: 'P-256' });
    fs.mkdirSync(path.dirname(KEY_FILE), { recursive: true });
    fs.writeFileSync(KEY_FILE, privateKey.export({ type: 'pkcs8', format: 'pem' }), { mode: 0o600 });
    const jwk = publicKey.export({ format: 'jwk' });
    fs.writeFileSync(PUBLIC_JS, '/* Antic add-in: the public key that checks licence codes (made by tools/licence/make-licence.js --init).\n' +
      ' * Only the matching private key, kept off the site and out of the repository, can make codes. */\n' +
      'window.T = window.T || {};\n' +
      `T.LICENCE_PUBLIC_KEY = ${JSON.stringify({ kty: jwk.kty, crv: jwk.crv, x: jwk.x, y: jwk.y })};\n`);
    console.log(`Signing key saved to ${KEY_FILE}. Back it up somewhere safe: without it no new codes can be made.`);
    console.log(`Public key written to ${path.relative(ROOT, PUBLIC_JS)}.`);
    return;
  }
  if (a.check) {
    const pub = crypto.createPublicKey(loadPrivate());
    const r = readCode(a.check, pub);
    console.log(JSON.stringify(r.payload, null, 2));
    console.log(r.ok ? 'Signature good' : 'Signature NOT good');
    return;
  }
  if (a.withdraw) {
    const id = String(a.withdraw).trim().toUpperCase();
    if (!/^L\d{4}$/.test(id)) throw new Error('Give a licence ID such as L0002');
    const list = fs.existsSync(WITHDRAWN) ? JSON.parse(fs.readFileSync(WITHDRAWN, 'utf8')) : { withdrawn: [] };
    if (!list.withdrawn.includes(id)) list.withdrawn.push(id);
    fs.writeFileSync(WITHDRAWN, JSON.stringify(list, null, 2) + '\n');
    // the register row's Note cell gets "Withdrawn dd/mm/yyyy"
    const lines = register().split('\n').map(l => l.startsWith(`| ${id} |`) && !/Withdrawn/.test(l) ? l.replace(/\s*\|\s*$/, ` Withdrawn ${uk(iso(new Date()))}. |`) : l);
    fs.writeFileSync(REGISTER, lines.join('\n'));
    console.log(`${id} withdrawn. Publish the site so the panel sees it.`);
    return;
  }
  const name = String(a.name || '').trim();
  if (!name || name === 'true') throw new Error('Give --name "Business name"');
  const kind = String(a.kind || 'Trial');
  if (!KINDS.includes(kind)) throw new Error(`--kind must be one of ${KINDS.join(', ')}`);
  const start = a.start ? parseUk(a.start) : new Date(Date.UTC(new Date().getFullYear(), new Date().getMonth(), new Date().getDate()));
  let end;
  if (a.end) end = parseUk(a.end);
  else {
    const days = Number(a.days);
    if (!Number.isInteger(days) || days < 1 || days > 3660) throw new Error('Give --days (for example 30, 60 or 90) or --end dd/mm/yyyy');
    end = new Date(start.getTime() + (days - 1) * 86400000);   // the start day counts as day 1
  }
  if (end < start) throw new Error('The end is before the start');
  const text = register();
  const id = nextId(text);
  const payload = { v: 1, id, name, kind, start: iso(start), end: iso(end) };
  const code = makeCode(payload, loadPrivate());
  const note = a.note && a.note !== true ? String(a.note).replace(/\|/g, '/') : '';
  fs.writeFileSync(REGISTER, text.replace(/\n*$/, '\n') + `| ${id} | ${name.replace(/\|/g, '/')} | ${kind} | ${uk(payload.start)} | ${uk(payload.end)} | ${uk(iso(new Date()))} | ${note} |\n`);
  console.log(`${id}: ${kind} for ${name}, ${uk(payload.start)} to ${uk(payload.end)}\n`);
  console.log(code);
}

if (require.main === module) {
  try { main(); } catch (e) { console.error(e.message || e); process.exitCode = 1; }
}
module.exports = { makeCode, readCode };
