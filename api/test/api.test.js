import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { createLocalJWKSet, exportJWK, generateKeyPair, SignJWT } from 'jose';
import { createAuthenticator } from '../src/lib/auth.js';
import { createHandler } from '../src/lib/handler.js';
import { parseTargets } from '../src/lib/targets.js';

const tenantId = 'aaaaaaaa-0000-0000-0000-000000000001';
const clientId = 'bbbbbbbb-0000-0000-0000-000000000002';
const group = 'cccccccc-0000-0000-0000-000000000003';
const { publicKey, privateKey } = await generateKeyPair('RS256');
const foreign = await generateKeyPair('RS256');
const keys = createLocalJWKSet({ keys: [{ ...(await exportJWK(publicKey)), kid: 'k', alg: 'RS256' }] });
const example = JSON.parse(fs.readFileSync(new URL('../targets.example.json', import.meta.url), 'utf8'));
example.nurGruppe = { ...example.journal, allowedGroups: [group] };

const token = (claims = {}, { key = privateKey, aud = `api://${clientId}`, iss = `https://sts.windows.net/${tenantId}/`, exp = '5m' } = {}) =>
  new SignJWT({ tid: tenantId, oid: 'o1', scp: 'user_impersonation', upn: 'anna@contoso.ch', ...claims }).setProtectedHeader({ alg: 'RS256', kid: 'k' }).setIssuer(iss).setAudience(aud).setIssuedAt().setExpirationTime(exp).sign(key);

const written = [];
const handler = createHandler({
  authenticate: createAuthenticator({ tenantId, clientId, keys }),
  targets: parseTargets(JSON.stringify(example)),
  createItem: async (target, fields) => (written.push(fields), '42')
});
const quiet = { log() {}, warn() {}, error() {} };
const call = async (jwt, body) => {
  const r = await handler(new Request('https://x/api/items', { method: 'POST', headers: jwt ? { authorization: `Bearer ${jwt}` } : {}, body: typeof body === 'string' ? body : JSON.stringify(body) }), quiet);
  return [r.status, r.jsonBody.id || r.jsonBody.error];
};
const ok = { target: 'journal', fields: { Title: 'Test', AuftragId: '7', FaelligAm: '2026-12-31', Prioritaet: 'Hoch' } };

test('erstellt den Eintrag und setzt die Person serverseitig', async () => {
  assert.deepEqual(await call(await token(), ok), [201, '42']);
  assert.deepEqual(written.at(-1), { Title: 'Test', Prioritaet: 'Hoch', FaelligAm: '2026-12-31', AuftragId: 7, GemeldetVon: 'anna@contoso.ch' });
  assert.equal((await call(await token({}, { aud: clientId, iss: `https://login.microsoftonline.com/${tenantId}/v2.0` }), ok))[0], 201);
});

test('lehnt ungültige Anmeldungen ab', async () => {
  const before = written.length;
  assert.equal((await call(undefined, ok))[0], 401);
  assert.equal((await call('x.y.z', ok))[0], 401);
  assert.equal((await call(await token({}, { key: foreign.privateKey }), ok))[0], 401);
  assert.equal((await call(await token({}, { aud: 'https://graph.microsoft.com' }), ok))[0], 401);
  assert.equal((await call(await token({}, { iss: 'https://sts.windows.net/fremd/' }), ok))[0], 401);
  assert.equal((await call(await token({}, { exp: '-10m' }), ok))[0], 401);
  assert.equal((await call(await token({ scp: undefined, roles: ['x'] }), ok))[0], 403);
  assert.equal(written.length, before);
});

test('schreibt nur in freigegebene Ziele und Spalten', async () => {
  const before = written.length;
  const jwt = await token();
  for (const target of ['unbekannt', '__proto__', 'constructor', 'nurGruppe', undefined]) {
    assert.equal((await call(jwt, { ...ok, target }))[0], 403);
  }
  const fields = (f) => call(jwt, { target: 'journal', fields: { Title: 'T', ...f } });
  for (const f of [{ GemeldetVon: 'chef@contoso.ch' }, { Author: 1 }, { Title: '' }, { Title: 'x'.repeat(256) }, { Title: { a: 1 } }, { Prioritaet: 'Egal' }, { AuftragId: 0 }, { AuftragId: 'x' }, { FaelligAm: 'morgen' }]) {
    assert.equal((await fields(f))[0], 400, JSON.stringify(f).slice(0, 60));
  }
  assert.equal((await call(jwt, '{'))[0], 400);
  assert.equal((await call(jwt, 'null'))[0], 403);
  assert.equal((await call(jwt, 'x'.repeat(70000)))[0], 413);
  assert.equal(written.length, before);
  assert.equal((await call(await token({ groups: [group.toUpperCase()] }), { ...ok, target: 'nurGruppe' }))[0], 201);
});

test('sperrt bei fehlerhafter Konfiguration', () => {
  assert.throws(() => parseTargets(JSON.stringify({ a: { ...example.journal, allowedGroups: undefined } })), /allowedGroups/);
  assert.throws(() => parseTargets(JSON.stringify({ a: { ...example.journal, siteId: '../x' } })), /siteId/);
  assert.throws(() => parseTargets(JSON.stringify({ a: { ...example.journal, submittedByField: 'Title' } })), /submittedByField/);
  assert.throws(() => createAuthenticator({}), /TENANT_ID/);
});
