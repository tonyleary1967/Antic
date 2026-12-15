// Worked examples for licence codes and the trial period (docs/trial-licence-proposal.md)
const fs = require('fs'), vm = require('vm'), crypto = require('crypto'), os = require('os'), path = require('path');
const ROOT = path.resolve(__dirname, '..').replace(/\\/g, '/') + '/';
const { makeCode } = require(ROOT + 'tools/licence/make-licence.js');
const ctx = { document: { createElement: () => ({}), body: { dataset: {} } }, window: {}, console, Date, Math, JSON, Map, Set, Object, Array, Number, String, isNaN, RegExp, Intl,
  atob, TextEncoder, TextDecoder, Uint8Array, crypto: globalThis.crypto, location: { search: '' }, Promise };
ctx.window.window = ctx.window; vm.createContext(ctx);
for (const f of ['util.js', 'licence-key.js', 'licence.js']) vm.runInContext(fs.readFileSync(ROOT + 'addin/src/js/' + f, 'utf8').replace(/^window\.T = window\.T \|\| \{\};/m, 'window.T = window.T || {}; var T = window.T;'), ctx);
const T = ctx.window.T;
let fails = 0;
const eq = (name, got, want) => { const ok = got === want; if (!ok) fails++; console.log((ok ? 'ok   ' : 'FAIL ') + name + ': ' + got + (ok ? '' : ' (want ' + want + ')')); };

// a throwaway key for the tests (the real private key is never needed here)
const { privateKey, publicKey } = crypto.generateKeyPairSync('ec', { namedCurve: 'P-256' });
const jwk = publicKey.export({ format: 'jwk' });
const lic = (o = {}) => Object.assign({ v: 1, id: 'L0001', name: 'Tache', kind: 'Trial', start: '2026-12-15', end: '2027-02-12' }, o);
const code = o => makeCode(lic(o), privateKey);
const st = (payloads, today, opts) => T.licenceState(payloads, today, Object.assign({ startingTrialEnd: '2027-01-31' }, opts));

(async () => {
  // 1. reading and checking codes
  const c = code();
  const p = await T.verifyLicence(c, jwk);
  eq('genuine code: holder', p.name, 'Tache');
  eq('genuine code: end', p.end, '2027-02-12');
  eq('pasted with line breaks', (await T.verifyLicence(c.slice(0, 40) + '\n  ' + c.slice(40), jwk)).id, 'L0001');
  // change the end date in the payload: the signature no longer fits
  const parts = c.split('.');
  const forged = 'ANTIC1.' + Buffer.from(JSON.stringify(lic({ end: '2099-12-31' }))).toString('base64url') + '.' + parts[2];
  let err = ''; try { await T.verifyLicence(forged, jwk); } catch (e) { err = e.message; }
  eq('changed code refused', /isn’t genuine/.test(err), true);
  const other = crypto.generateKeyPairSync('ec', { namedCurve: 'P-256' });
  err = ''; try { await T.verifyLicence(makeCode(lic(), other.privateKey), jwk); } catch (e) { err = e.message; }
  eq('code signed with another key refused', /isn’t genuine/.test(err), true);
  err = ''; try { await T.verifyLicence('hello', jwk); } catch (e) { err = e.message; }
  eq('not a code', /isn’t an Antic licence code/.test(err), true);
  err = ''; try { await T.verifyLicence('ANTIC1.abc.def', jwk); } catch (e) { err = e.message; }
  eq('damaged code', /damaged/.test(err), true);

  // 2. where it stands
  let s = st([p], '2026-12-20');
  eq('active', s.status + '/' + s.readOnly, 'ok/false');
  eq('active: no message', s.message, '');
  s = st([p], '2027-01-30');
  eq('14 days or fewer: ending', s.status, 'ending');
  eq('ending: days left', s.daysLeft, 13);
  s = st([p], '2027-02-12');
  eq('last day still works', s.status + '/' + s.readOnly, 'ending/false');
  eq('last day message', /today/.test(s.message), true);
  s = st([p], '2027-02-13');
  eq('day after: grace', s.status + '/' + s.readOnly, 'grace/false');
  eq('grace message names the date it locks', /after 19\/02\/2027/.test(s.message), true);
  s = st([p], '2027-02-19');
  eq('last grace day', s.status, 'grace');
  s = st([p], '2027-02-20');
  eq('after grace: read-only', s.status + '/' + s.readOnly, 'ended/true');
  // 3. no code: the starting trial
  s = st([], '2026-12-20');
  eq('no code: starting trial', s.starting + '/' + s.status, 'true/ok');
  eq('no code: says so', /No licence code entered yet/.test(s.message), true);
  eq('starting trial ends 31/01/2027 + 7', st([], '2027-02-07').status + ' ' + st([], '2027-02-08').status, 'grace ended');
  // 4. several codes: the latest end wins; a renewal unlocks at once
  const renewed = lic({ id: 'L0002', kind: 'Full', end: '2027-12-31' });
  s = st([p, renewed], '2027-03-01');
  eq('renewal: latest end wins', s.id + '/' + s.readOnly, 'L0002/false');
  // 5. withdrawn
  s = st([p], '2026-12-20', { withdrawn: ['L0001'] });
  eq('withdrawn: read-only at once', s.status + '/' + s.readOnly, 'withdrawn/true');
  s = st([p, renewed], '2026-12-20', { withdrawn: ['L0001'] });
  eq('withdrawn but another code good', s.id + '/' + s.status, 'L0002/ok');
  // 6. developer codes only off the live site
  const dev = lic({ id: 'L0009', kind: 'Developer', end: '2030-01-01' });
  eq('developer code on test site', st([dev], '2028-01-01', { channel: 'test' }).status, 'ok');
  eq('developer code on live site ignored', st([dev], '2028-01-01', { channel: 'live' }).status, 'ended');

  // 7. the tool's codes check with the panel's real public key (when this PC holds the signing key)
  const keyFile = path.join(os.homedir(), '.antic', 'licence-private.pem');
  if (fs.existsSync(keyFile)) {
    const real = makeCode(lic(), crypto.createPrivateKey(fs.readFileSync(keyFile, 'utf8')));
    eq('real key: panel accepts the tool’s code', (await T.verifyLicence(real)).name, 'Tache');
    err = ''; try { await T.verifyLicence(c); } catch (e) { err = e.message; }
    eq('real key: a test-key code refused', /isn’t genuine/.test(err), true);
  } else console.log('skip real-key checks (no signing key on this PC)');

  // 8. day counting
  eq('days between', T.licenceDays('2026-12-31', '2027-01-01'), 1);
  eq('days across a clock change', T.licenceDays('2027-03-27', '2027-03-29'), 2);

  console.log(fails ? `${fails} FAILED` : 'All passed');
  process.exitCode = fails ? 1 : 0;
})();
