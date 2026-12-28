import test from 'node:test';
import assert from 'node:assert/strict';
import {
  isAllowedRunAppCheckUrl,
  isAuthGateLocation,
  probePublicRunAppUrl
} from './shareUrlStatus';

test('isAllowedRunAppCheckUrl validates HTTPS *.run.app URLs only', () => {
  assert.equal(isAllowedRunAppCheckUrl('https://ais-pre-abc-123.us-west1.run.app/'), true);
  assert.equal(isAllowedRunAppCheckUrl('https://my-app-123.a.run.app'), true);
  assert.equal(isAllowedRunAppCheckUrl('http://ais-pre-abc.us-west1.run.app/'), false);
  assert.equal(isAllowedRunAppCheckUrl('https://evil.example.com/'), false);
});

test('isAuthGateLocation detects __cookie_check and Google auth redirects', () => {
  assert.equal(
    isAuthGateLocation('/__cookie_check.html?return_url=https%3A%2F%2Fais-pre-x.us-west1.run.app%2F'),
    true
  );
  assert.equal(isAuthGateLocation('https://accounts.google.com/ServiceLogin?continue=foo'), true);
  assert.equal(isAuthGateLocation('https://aistudio.google.com/'), true);
  assert.equal(isAuthGateLocation('/app/index.html'), false);
});

test('probePublicRunAppUrl treats 302 -> /__cookie_check.html as auth_required, NOT ok', async () => {
  const mockFetch = (async () =>
    new Response(null, {
      status: 302,
      headers: {
        location: '/__cookie_check.html?return_url=https%3A%2F%2Fais-pre-test.us-west1.run.app%2F'
      }
    })) as unknown as typeof fetch;

  const res = await probePublicRunAppUrl('https://ais-pre-test.us-west1.run.app/', mockFetch);
  assert.equal(res.reachable, false);
  assert.equal(res.status, 302);
  assert.equal(res.reason, 'auth_required');
});

test('probePublicRunAppUrl treats 404 as not_published and 401/403 as auth_required', async () => {
  const fetch404 = (async () => new Response('Not Found', { status: 404 })) as unknown as typeof fetch;
  const res404 = await probePublicRunAppUrl('https://ais-pre-test.us-west1.run.app/', fetch404);
  assert.equal(res404.reachable, false);
  assert.equal(res404.status, 404);
  assert.equal(res404.reason, 'not_published');

  const fetch403 = (async () => new Response('Forbidden', { status: 403 })) as unknown as typeof fetch;
  const res403 = await probePublicRunAppUrl('https://ais-pre-test.us-west1.run.app/', fetch403);
  assert.equal(res403.reachable, false);
  assert.equal(res403.status, 403);
  assert.equal(res403.reason, 'auth_required');
});

test('probePublicRunAppUrl marks 200 public app HTML as reachable ok, while blocking 200 Google login HTML', async () => {
  const fetchApp = (async () =>
    new Response('<!doctype html><html><head><title>Grupo QBCo</title></head><body></body></html>', {
      status: 200,
      headers: { 'content-type': 'text/html; charset=utf-8' }
    })) as unknown as typeof fetch;

  const okRes = await probePublicRunAppUrl('https://consulta-turnos-xyz.us-west1.run.app/', fetchApp);
  assert.equal(okRes.reachable, true);
  assert.equal(okRes.status, 200);
  assert.equal(okRes.reason, 'ok');

  const fetchGate = (async () =>
    new Response('<html><title>Sign in - Google Accounts</title></html>', {
      status: 200,
      headers: { 'content-type': 'text/html' }
    })) as unknown as typeof fetch;

  const gateRes = await probePublicRunAppUrl('https://ais-pre-test.us-west1.run.app/', fetchGate);
  assert.equal(gateRes.reachable, false);
  assert.equal(gateRes.reason, 'auth_required');
});
