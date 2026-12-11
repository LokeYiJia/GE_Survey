import assert from 'node:assert/strict';
import { test } from 'node:test';
import { onRequest } from '../functions/api/roadshow-locations.js';
test('loads current admin options without caching and restricts the survey query', async t => {
  const original = globalThis.fetch; t.after(() => { globalThis.fetch = original; });
  globalThis.fetch = async url => { const target = new URL(url); assert.equal(target.searchParams.get('action'), 'roadshowLocations'); assert.ok(target.searchParams.get('survey')); return Response.json({ ok: true, locations: ['New admin venue'] }); };
  const response = await onRequest({ request: new Request('https://example.test/api/roadshow-locations?survey=Login'), env: { LEADLANE_APPS_SCRIPT_URL: 'https://script.google.com/macros/s/config/exec' } });
  assert.equal(response.status, 200); assert.equal(response.headers.get('cache-control'), 'no-store'); assert.deepEqual(await response.json(), { ok: true, locations: ['New admin venue'] });
});
test('fails clearly for missing configuration and wrong backend instead of using old defaults', async t => {
  const request = new Request('https://example.test/api/roadshow-locations');
  assert.equal((await onRequest({ request, env: {} })).status, 503);
  const original = globalThis.fetch; t.after(() => { globalThis.fetch = original; });
  globalThis.fetch = async () => Response.json({ ok: true, api: 'unrelated backend' });
  assert.equal((await onRequest({ request, env: { LEADLANE_APPS_SCRIPT_URL: 'https://script.google.com/macros/s/config/exec' } })).status, 503);
});
