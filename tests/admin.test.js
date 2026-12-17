'use strict';

const test = require('node:test');
const assert = require('node:assert');
const fs = require('fs');
const os = require('os');
const path = require('path');

process.env.ADMIN_KIT_DISABLE_RESTART = '1';
const kit = require('../admin-kit');
const { createAdminController } = require('../admin');

function fakeConfig(dataDir) {
  return {
    DATA_DIR: dataDir,
    SERVER_NAME: 'outlook-test',
    HTTP_HOST: '127.0.0.1',
    HTTP_PORT: 8767,
    PUBLIC_BASE_URL: 'https://mcp.example.com/outlook',
    MS_TENANT_ID: 'consumers',
    MCP_BOOTSTRAP_TOKEN: 'b'.repeat(40),
    MCP_OAUTH_SECRET: 'c'.repeat(40),
    TRANSCRIPTION_DELIVERY_TOKEN: '',
    AUTH_CONFIG: { clientId: 'env-client', clientSecret: 'env-secret', scopes: ['User.Read'] }
  };
}

async function call(controller, method, routePath, { params = {}, body = {}, query = {} } = {}) {
  const route = controller.routes.find(r => r.method === method && r.path === routePath);
  assert.ok(route, `${method} ${routePath}`);
  let status = 200;
  let payload;
  const req = { params, body, query, get: name => (name.toLowerCase() === 'x-mcp-admin-token' ? 't'.repeat(40) : '') };
  const res = {
    status(code) { status = code; return this; },
    json(value) { payload = value; return this; }
  };
  await route.handler(req, res);
  return { status, payload };
}

test('admin store: delete falls back to env, logs and restart work', async () => {
  process.env.MCP_ADMIN_OUTLOOK_TOKEN = 't'.repeat(40);
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'outlook-admin-'));
  const controller = createAdminController(fakeConfig(dir), { prefix: '/x' });
  await controller.initialize();

  const manifestSections = (await call(controller, 'get', '/x/manifest')).payload.config.map(s => s.id);
  assert.deepStrictEqual(manifestSections, ['microsoft', 'security']);

  await call(controller, 'patch', '/x/config/:section', { params: { section: 'microsoft' }, body: { ms_client_secret: 'stored-secret' } });
  let cfg = (await call(controller, 'get', '/x/config')).payload.sections.microsoft;
  assert.strictEqual(cfg.ms_client_secret.source, 'store');
  assert.ok(!JSON.stringify(cfg).includes('stored-secret'));

  await call(controller, 'delete', '/x/config/:section/:field', { params: { section: 'microsoft', field: 'ms_client_secret' } });
  cfg = (await call(controller, 'get', '/x/config')).payload.sections.microsoft;
  assert.strictEqual(cfg.ms_client_secret.source, 'env');
  assert.strictEqual(controller.store.has('ms_client_secret'), false);

  const one = await call(controller, 'get', '/x/config/:section', { params: { section: 'security' } });
  assert.deepStrictEqual(Object.keys(one.payload.sections), ['security']);

  const restart = await call(controller, 'post', '/x/actions/:action', { params: { action: 'restart' } });
  assert.strictEqual(restart.payload.restart_scheduled, true);

  const logs = await call(controller, 'get', '/x/logs', { query: { limit: '10' } });
  assert.ok(Array.isArray(logs.payload.lines));
  fs.rmSync(dir, { recursive: true, force: true });
});

test('redact removes credentials', () => {
  const text = kit.redact('Authorization: Bearer abcdefghijk client_secret=zzzz9999 ?code=abc');
  assert.ok(!text.includes('abcdefghijk') && !text.includes('zzzz9999') && !text.includes('code=abc'));
});
