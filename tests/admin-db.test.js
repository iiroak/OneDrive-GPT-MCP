// Integration tests for the MariaDB config store. Skipped unless a disposable
// TLS MariaDB is given through ADMIN_KIT_TEST_DB_* (HOST, PORT, NAME, USER,
// PASSWORD, CA as PEM text).
const test = require('node:test');
const assert = require('node:assert');
const fs = require('fs');
const os = require('os');
const path = require('path');

const kit = require('../admin-kit');
const { createAdminController } = require('../admin');

const T = process.env;
const enabled = Boolean(T.ADMIN_KIT_TEST_DB_HOST);
const KEK = kit.newKek();

function dbEnv(overrides = {}) {
  return {
    ADMIN_KIT_DB_HOST: T.ADMIN_KIT_TEST_DB_HOST,
    ADMIN_KIT_DB_PORT: T.ADMIN_KIT_TEST_DB_PORT || '3306',
    ADMIN_KIT_DB_NAME: T.ADMIN_KIT_TEST_DB_NAME,
    ADMIN_KIT_DB_USER: T.ADMIN_KIT_TEST_DB_USER,
    ADMIN_KIT_DB_PASSWORD: T.ADMIN_KIT_TEST_DB_PASSWORD,
    ADMIN_KIT_DB_CA: T.ADMIN_KIT_TEST_DB_CA,
    ADMIN_KIT_KEK: KEK,
    ...overrides
  };
}

function config(dir) {
  return {
    DATA_DIR: dir,
    AUTH_CONFIG: { clientId: 'env-client', clientSecret: 'env-secret', scopes: ['a'] },
    MS_TENANT_ID: 'common',
    MCP_BOOTSTRAP_TOKEN: 'env-token',
    MCP_OAUTH_SECRET: 'env-oauth',
    TRANSCRIPTION_DELIVERY_TOKEN: ''
  };
}

function controller(dir, env = dbEnv()) {
  return createAdminController(config(dir), { store: undefined, db: new kit.ConfigDb('outlook', env) });
}

async function wipe() {
  const db = new kit.ConfigDb('outlook', dbEnv());
  await db.init();
  await db.run(async conn => {
    await conn.query('DELETE FROM kit_entries');
    await conn.query('DELETE FROM kit_keys');
    await conn.query('DELETE FROM kit_meta');
  });
}

function tempDir() {
  return fs.mkdtempSync(path.join(os.tmpdir(), 'outlook-db-'));
}

test('mariadb: import, encrypted rows, set and delete', { skip: !enabled }, async () => {
  await wipe();
  const dir = tempDir();
  // A local value written before MariaDB existed is imported once.
  const legacy = createAdminController(config(dir));
  await legacy.initialize();
  await legacy.store.set('ms_client_secret', 'legacy-secret');

  const admin = controller(dir);
  await admin.initialize();
  const db = new kit.ConfigDb('outlook', dbEnv());
  let rows = await db.all();
  assert.deepStrictEqual(rows.map(r => [r.kind, r.name, r.value]), [['secret', 'ms_client_secret', 'legacy-secret']]);
  const raw = await db.run(async conn => (await conn.query('SELECT value FROM kit_entries'))[0]);
  assert.ok(!Buffer.from(raw[0].value).toString('latin1').includes('legacy-secret'));

  await admin.store.set('ms_tenant_id', 'tenant-x');
  rows = await db.all();
  assert.ok(rows.some(r => r.kind === 'setting' && r.name === 'ms_tenant_id' && r.value === 'tenant-x'));
  assert.strictEqual(admin.store.pendingRestart(), true);

  await admin.store.delete('ms_tenant_id');
  rows = await db.all();
  assert.ok(!rows.some(r => r.name === 'ms_tenant_id'));
});

test('mariadb: a lost mirror is rebuilt from the database and restarts once', { skip: !enabled }, async () => {
  await wipe();
  const first = controller(tempDir());
  await first.initialize();
  await first.store.set('oauth_secret', 'from-db');

  const restarts = [];
  const original = kit.scheduleRestart;
  kit.scheduleRestart = reason => restarts.push(reason);
  try {
    const dir = tempDir();
    const second = controller(dir);
    await second.initialize();
    assert.strictEqual(second.store.value('oauth_secret'), 'from-db');
    assert.deepStrictEqual(restarts, ['admin-store-sync']);
    assert.strictEqual(second.store.pendingRestart(), false);

    // The mirror now matches: the next start does not restart again.
    const third = controller(dir);
    await third.initialize();
    assert.deepStrictEqual(restarts, ['admin-store-sync']);
  } finally {
    kit.scheduleRestart = original;
  }
});

test('mariadb: a wrong KEK stops the start', { skip: !enabled }, async () => {
  await wipe();
  const ok = controller(tempDir());
  await ok.initialize();
  const bad = controller(tempDir(), dbEnv({ ADMIN_KIT_KEK: kit.newKek() }));
  await assert.rejects(bad.initialize(), /ninguna KEK/);
});

test('mariadb: unreachable database falls back to the mirror and writes fail', { skip: !enabled }, async () => {
  const dir = tempDir();
  const legacy = createAdminController(config(dir));
  await legacy.initialize();
  await legacy.store.set('ms_tenant_id', 'mirror-tenant');

  const down = controller(dir, dbEnv({ ADMIN_KIT_DB_HOST: '127.0.0.1', ADMIN_KIT_DB_PORT: '1' }));
  await down.initialize();
  assert.strictEqual(down.store.value('ms_tenant_id'), 'mirror-tenant');
  await assert.rejects(down.store.set('ms_tenant_id', 'x'), kit.StoreUnavailable);
});

test('mariadb: TLS is mandatory and the CA is checked', { skip: !enabled }, () => {
  assert.throws(() => new kit.ConfigDb('outlook', dbEnv({ ADMIN_KIT_DB_CA: '' })), /TLS/);
});
