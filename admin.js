const crypto = require('crypto');
const fs = require('fs').promises;
const path = require('path');
const kit = require('./admin-kit');

const ADMIN_PREFIX = '/internal-admin/v1';
const SECRET_FIELDS = new Set([
  'ms_client_secret',
  'mcp_token',
  'oauth_secret',
  'transcription_delivery_token'
]);
const CONFIG_FIELDS = {
  microsoft: new Set(['ms_client_id', 'ms_client_secret', 'ms_tenant_id', 'ms_scopes']),
  security: new Set(['mcp_token', 'oauth_secret', 'transcription_delivery_token'])
};

function manifest(config) {
  return {
    protocol: 'iroak.mcp-admin/v1',
    service: {
      id: 'outlook',
      name: 'Outlook and OneDrive',
      version: config.SERVER_VERSION,
      description: 'MCP remoto para Outlook y OneDrive con cuenta Microsoft personal.',
      public_url: config.PUBLIC_BASE_URL + '/mcp'
    },
    config: [
      {
        id: 'microsoft',
        title: 'Cuenta Microsoft',
        description: 'Configuración de la aplicación Entra y permisos Graph delegados.',
        schema: {
          type: 'object',
          properties: {
            ms_client_id: { type: 'string', title: 'Client ID', minLength: 1 },
            ms_client_secret: { type: 'string', title: 'Client secret', writeOnly: true, minLength: 1 },
            ms_tenant_id: { type: 'string', title: 'Tenant', minLength: 1 },
            ms_scopes: { type: 'string', title: 'Scopes', minLength: 1 }
          }
        }
      },
      {
        id: 'security',
        title: 'Seguridad MCP',
        description: 'Credenciales que invalidan clientes ChatGPT existentes al rotarse.',
        schema: {
          type: 'object',
          properties: {
            mcp_token: { type: 'string', title: 'Token bootstrap MCP', writeOnly: true, minLength: 32, 'x-rotate': { reveal: true, impact: 'Los clientes que ya autorizaron siguen funcionando mientras no cambie la firma OAuth; los clientes nuevos, y cualquiera que use el token directo, necesitarán el valor nuevo.' } },
            oauth_secret: { type: 'string', title: 'Clave de firma OAuth', writeOnly: true, minLength: 32, 'x-rotate': { reveal: false, impact: 'Invalida todas las sesiones OAuth emitidas (tokens de acceso y de refresco): cada cliente MCP tendrá que volver a autorizar.' } },
            transcription_delivery_token: { type: 'string', title: 'Token de entrega de transcripciones', writeOnly: true, minLength: 1, 'x-rotate': { reveal: true, impact: 'Quien entrega transcripciones debe usar el mismo valor: tras rotar, actualízalo allí o sus entregas se rechazarán con 401.' } }
          }
        }
      },
    ],
    actions: [
      { id: 'validate', title: 'Validar configuración', description: 'Comprueba que la configuración requerida está presente.' },
      { id: 'restart', title: 'Reiniciar MCP', description: 'Aplica los cambios de configuración.', confirm: true, impact: { requires_restart: true } },
      { id: 'rotate-oauth', title: 'Rotar firma OAuth', description: 'Genera una nueva clave e invalida clientes existentes.', confirm: true, impact: { destructive: true, requires_restart: true, invalidates_oauth_clients: true } }
    ]
  };
}

function encrypted(value, key) {
  const iv = crypto.randomBytes(12);
  const cipher = crypto.createCipheriv('aes-256-gcm', key, iv);
  const ciphertext = Buffer.concat([cipher.update(value, 'utf8'), cipher.final()]);
  return JSON.stringify({
    v: 1,
    iv: iv.toString('base64url'),
    tag: cipher.getAuthTag().toString('base64url'),
    data: ciphertext.toString('base64url')
  });
}

function decrypted(value, key) {
  const payload = JSON.parse(value);
  const decipher = crypto.createDecipheriv('aes-256-gcm', key, Buffer.from(payload.iv, 'base64url'));
  decipher.setAuthTag(Buffer.from(payload.tag, 'base64url'));
  return Buffer.concat([
    decipher.update(Buffer.from(payload.data, 'base64url')),
    decipher.final()
  ]).toString('utf8');
}

function kindOf(field) {
  return SECRET_FIELDS.has(field) ? 'secret' : 'setting';
}

class AdminStore {
  // With ADMIN_KIT_DB_* set, MariaDB is the source of truth and
  // admin-config.json is the local encrypted mirror that config.js reads at
  // start. If MariaDB is down at start the mirror is used and writes fail.
  constructor(config, { db = null } = {}) {
    this.config = config;
    this.db = db;
    this.file = path.join(config.DATA_DIR, 'admin-config.json');
    this.keyFile = path.join(config.DATA_DIR, 'admin-config.key');
    this.values = {};
    this.updated = {};
    this.deleted = {};
    this.lastChange = null;
    this.key = null;
  }

  async load() {
    await fs.mkdir(this.config.DATA_DIR, { recursive: true, mode: 0o700 });
    try {
      this.key = await fs.readFile(this.keyFile);
    } catch (error) {
      if (error.code !== 'ENOENT') throw error;
      this.key = crypto.randomBytes(32);
      await fs.writeFile(this.keyFile, this.key, { mode: 0o600 });
    }
    try {
      const stored = JSON.parse(await fs.readFile(this.file, 'utf8'));
      this.values = stored.values || {};
      this.updated = stored.updated || {};
      this.deleted = stored.deleted || {};
      this.lastChange = stored.last_change || null;
      // Legacy deletions stored an empty override; drop them so the
      // environment value applies again.
      for (const field of Object.keys(this.deleted)) {
        delete this.values[field];
        delete this.updated[field];
      }
      this.deleted = {};
    } catch (error) {
      if (error.code !== 'ENOENT') throw error;
    }
    if (this.db) await this.syncFromDb();
  }

  async syncFromDb() {
    let rows;
    let lastChange;
    try {
      await this.db.init();
      const local = Object.keys(this.values).map(name => ({ kind: kindOf(name), name, value: this.value(name) }));
      if (await this.db.importOnce(local)) console.info(`configuración local importada a MariaDB: ${local.length} valores`);
      rows = await this.db.all();
      lastChange = await this.db.meta('last_change');
    } catch (error) {
      if (error instanceof kit.StoreUnavailable) {
        console.warn(`MariaDB no disponible al arrancar; se usa el espejo local: ${error.message}`);
        return;
      }
      throw error;
    }
    const wanted = Object.fromEntries(rows.map(row => [row.name, row.value]));
    const current = Object.fromEntries(Object.keys(this.values).map(name => [name, this.value(name)]));
    const same = JSON.stringify(Object.entries(wanted).sort()) === JSON.stringify(Object.entries(current).sort());
    this.values = {};
    this.updated = {};
    for (const row of rows) {
      this.values[row.name] = SECRET_FIELDS.has(row.name) ? encrypted(row.value, this.key) : row.value;
      this.updated[row.name] = row.updated_at;
    }
    if (same) {
      // Nothing to apply: keep the mirror's own last change.
      await this.save(this.lastChange);
      return;
    }
    await this.save(lastChange || this.lastChange || null);
    {
      // config.js already read the stale mirror: restart once to apply.
      console.warn('el espejo local no coincidía con MariaDB; se reinicia para aplicar la configuración');
      kit.scheduleRestart('admin-store-sync');
    }
  }

  async save(lastChange = new Date().toISOString()) {
    const temporary = `${this.file}.tmp`;
    this.lastChange = lastChange;
    await fs.writeFile(temporary, JSON.stringify({ values: this.values, updated: this.updated, deleted: this.deleted, last_change: this.lastChange }, null, 2), { mode: 0o600 });
    await fs.rename(temporary, this.file);
  }

  value(field) {
    const value = this.values[field];
    if (value === undefined) return '';
    return SECRET_FIELDS.has(field) ? decrypted(value, this.key) : value;
  }

  has(field) {
    return Object.prototype.hasOwnProperty.call(this.values, field);
  }

  status(field) {
    return { configured: !this.deleted[field] && Boolean(this.values[field]), updated_at: this.updated[field] || null };
  }

  async set(field, value) {
    if (this.db) await this.db.put(kindOf(field), field, value);
    this.values[field] = SECRET_FIELDS.has(field) ? encrypted(value, this.key) : value;
    this.updated[field] = new Date().toISOString();
    delete this.deleted[field];
    await this.save();
  }

  async delete(field) {
    // Remove the override: the service falls back to its environment value.
    if (this.db) await this.db.remove(kindOf(field), field);
    delete this.values[field];
    delete this.updated[field];
    delete this.deleted[field];
    await this.save();
  }

  pendingRestart() {
    if (!this.lastChange) return false;
    return Date.parse(this.lastChange) > Date.parse(kit.BOOT_TIME);
  }
}

function createAdminController(config, options = {}) {
  const store = options.store || new AdminStore(config, {
    db: options.db !== undefined ? options.db : (kit.dbConfigured() ? new kit.ConfigDb('outlook') : null)
  });
  const prefix = options.prefix || ADMIN_PREFIX;
  const expectedToken = () => process.env.MCP_ADMIN_OUTLOOK_TOKEN || '';
  const authorized = req => {
    const supplied = req.get('x-mcp-admin-token') || '';
    const expected = expectedToken();
    return Boolean(expected && supplied && supplied.length === expected.length && crypto.timingSafeEqual(Buffer.from(supplied), Buffer.from(expected)));
  };
  const guard = (req, res) => {
    if (!authorized(req)) {
      res.status(401).json({ error: 'no autorizado' });
      return false;
    }
    return true;
  };

  function secretStatus(name, fallback) {
    const stored = store.status(name);
    if (stored.configured) return { ...stored, source: 'store' };
    return { configured: Boolean(fallback), updated_at: null, source: fallback ? 'env' : null };
  }

  async function configResponse() {
    const value = (name, fallback = '') => SECRET_FIELDS.has(name)
      ? secretStatus(name, store.has(name) ? '' : fallback)
      : (store.has(name) ? store.value(name) : fallback);
    return {
      sections: {
        microsoft: {
          ms_client_id: value('ms_client_id', config.AUTH_CONFIG.clientId),
          ms_client_secret: value('ms_client_secret', config.AUTH_CONFIG.clientSecret),
          ms_tenant_id: value('ms_tenant_id', config.MS_TENANT_ID),
          ms_scopes: value('ms_scopes', config.AUTH_CONFIG.scopes.join(' '))
        },
        security: {
          mcp_token: value('mcp_token', config.MCP_BOOTSTRAP_TOKEN),
          oauth_secret: value('oauth_secret', config.MCP_OAUTH_SECRET),
          transcription_delivery_token: value('transcription_delivery_token', config.TRANSCRIPTION_DELIVERY_TOKEN)
        }
      }
    };
  }

  function current(field, fallback) {
    return store.has(field) ? store.value(field) : fallback;
  }

  function status() {
    const clientId = current('ms_client_id', config.AUTH_CONFIG.clientId);
    const clientSecret = current('ms_client_secret', config.AUTH_CONFIG.clientSecret);
    const mcpToken = current('mcp_token', config.MCP_BOOTSTRAP_TOKEN);
    const oauthSecret = current('oauth_secret', config.MCP_OAUTH_SECRET);
    const ready = Boolean(clientId && clientSecret && mcpToken && oauthSecret);
    return {
      state: ready ? 'healthy' : 'unconfigured',
      liveness: 'ok',
      readiness: ready ? 'ready' : 'not_ready',
      pending_restart: store.pendingRestart(),
      sources: { microsoft_configured: Boolean(clientId && clientSecret), security_configured: Boolean(mcpToken && oauthSecret) },
      message: ready ? 'Configuración local cargada.' : 'Faltan credenciales de Microsoft o seguridad MCP.'
    };
  }

  async function update(section, payload) {
    if (!CONFIG_FIELDS[section] || !payload || typeof payload !== 'object' || Array.isArray(payload)) throw new Error('sección o payload inválido');
    for (const [field, value] of Object.entries(payload)) {
      if (!CONFIG_FIELDS[section].has(field) || typeof value !== 'string' || !value.trim()) throw new Error('campo inválido');
      if ((field === 'mcp_token' || field === 'oauth_secret') && value.length < 32) throw new Error('los secretos MCP deben tener al menos 32 caracteres');
      await store.set(field, value);
    }
    return { state: 'stored', requires_restart: true, pending_restart: true };
  }

  async function remove(section, field) {
    if (!CONFIG_FIELDS[section] || !CONFIG_FIELDS[section].has(field)) throw new Error('campo no encontrado');
    await store.delete(field);
    return { state: 'deleted', requires_restart: true, pending_restart: true };
  }

  async function action(name) {
    if (name === 'validate') return status();
    if (name === 'restart') return kit.scheduleRestart('panel');
    if (name === 'rotate-oauth') {
      await store.set('oauth_secret', crypto.randomBytes(48).toString('base64url'));
      return { state: 'rotated', requires_restart: true, invalidates_oauth_clients: true };
    }
    throw new Error('acción no encontrada');
  }

  return {
    store,
    async initialize() {
      await store.load();
    },
    routes: [
      { method: 'get', path: `${prefix}/manifest`, handler: async (req, res) => guard(req, res) && res.json(manifest(config)) },
      { method: 'get', path: `${prefix}/status`, handler: async (req, res) => guard(req, res) && res.json(status()) },
      { method: 'get', path: `${prefix}/config`, handler: async (req, res) => guard(req, res) && res.json(await configResponse()) },
      {
        method: 'get',
        path: `${prefix}/config/:section`,
        handler: async (req, res) => {
          if (!guard(req, res)) return;
          const { sections } = await configResponse();
          if (!sections[req.params.section]) return res.status(404).json({ error: 'sección no encontrada' });
          return res.json({ sections: { [req.params.section]: sections[req.params.section] } });
        }
      },
      { method: 'patch', path: `${prefix}/config/:section`, handler: async (req, res) => guard(req, res) && res.json(await update(req.params.section, req.body)) },
      { method: 'delete', path: `${prefix}/config/:section/:field`, handler: async (req, res) => guard(req, res) && res.json(await remove(req.params.section, req.params.field)) },
      { method: 'post', path: `${prefix}/actions/:action`, handler: async (req, res) => guard(req, res) && res.json(await action(req.params.action)) },
      { method: 'get', path: `${prefix}/logs`, handler: async (req, res) => guard(req, res) && res.json(kit.readLogs(req.query.limit)) }
    ]
  };
}

module.exports = { AdminStore, createAdminController, manifest };
