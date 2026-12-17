'use strict';
// Shared runtime for the internal admin API (JavaScript port of
// AdminWeb-GPT-MCP kit/python/admin_kit.py): log capture with redaction,
// restart by process exit (the container restart policy starts it again) and
// boot time for pending_restart.

const fs = require('fs');
const path = require('path');
const util = require('util');

const BOOT_TIME = new Date().toISOString();
const CAPACITY = 2000;
const MAX_FILE_BYTES = 512 * 1024;

const REDACTIONS = [
  [/(bearer\s+)[A-Za-z0-9._~+/=-]{8,}/gi, '$1[redactado]'],
  [/((?:token|secret|password|passwd|cookie|authorization|api[_-]?key|client_secret)["']?\s*[:=]\s*["']?)[^\s"'&,;}]{4,}/gi, '$1[redactado]'],
  [/([?&](?:token|code|access_token|refresh_token|key|state)=)[^&\s"']+/gi, '$1[redactado]']
];

function redact(text) {
  let value = String(text);
  for (const [pattern, replacement] of REDACTIONS) value = value.replace(pattern, replacement);
  return value;
}

const state = { buffer: [], file: null, installed: false, restarting: false };

function rotate(file) {
  try {
    if (fs.statSync(file).size < MAX_FILE_BYTES) return;
  } catch {
    return;
  }
  for (let i = 3; i >= 1; i -= 1) {
    const from = i === 1 ? file : `${file}.${i - 1}`;
    try { fs.renameSync(from, `${file}.${i}`); } catch { /* missing */ }
  }
}

function record(level, args) {
  const entry = {
    ts: new Date().toISOString().replace(/\.\d{3}Z$/, '+00:00'),
    level,
    logger: 'node',
    msg: redact(util.format(...args)).slice(0, 4000)
  };
  state.buffer.push(entry);
  if (state.buffer.length > CAPACITY) state.buffer.shift();
  if (state.file) {
    try {
      rotate(state.file);
      fs.appendFileSync(state.file, `${JSON.stringify(entry)}\n`, { mode: 0o600 });
    } catch { /* never break the service for logging */ }
  }
}

function installLogging(dataDir, service) {
  if (state.installed) return;
  state.installed = true;
  if (dataDir) {
    try {
      const dir = path.join(dataDir, 'logs');
      fs.mkdirSync(dir, { recursive: true, mode: 0o700 });
      state.file = path.join(dir, `${service}.log`);
    } catch {
      state.file = null;
    }
  }
  const levels = { log: 'INFO', info: 'INFO', warn: 'WARNING', error: 'ERROR' };
  for (const [method, level] of Object.entries(levels)) {
    const original = console[method].bind(console);
    console[method] = (...args) => {
      record(level, args);
      original(...args);
    };
  }
}

function readLogs(limit = 100) {
  const max = Math.max(1, Math.min(Number.parseInt(limit, 10) || 100, 1000));
  let entries = [];
  let source = 'memory';
  if (state.file) {
    const lines = [];
    for (const file of [`${state.file}.3`, `${state.file}.2`, `${state.file}.1`, state.file]) {
      try {
        lines.push(...fs.readFileSync(file, 'utf8').split('\n').filter(Boolean));
      } catch { /* missing */ }
    }
    entries = lines.slice(-max).map(line => {
      try { return JSON.parse(line); } catch { return null; }
    }).filter(Boolean);
    source = 'file';
  } else {
    entries = state.buffer.slice(-max);
  }
  return {
    lines: entries.map(e => `${e.ts} ${e.level.padEnd(7)} ${e.logger}: ${e.msg}`),
    entries,
    source,
    boot_time: BOOT_TIME
  };
}

function scheduleRestart(reason = 'admin', delayMs = 1000) {
  if (state.restarting) return { state: 'restarting', restart_scheduled: true, requires_restart: false };
  state.restarting = true;
  console.warn(`reinicio solicitado (${reason})`);
  if (!process.env.ADMIN_KIT_DISABLE_RESTART) {
    // Node is PID 1 in the container and ignores SIGTERM without a handler:
    // exit explicitly once the response has been flushed.
    setTimeout(() => process.exit(0), delayMs).unref();
  }
  return {
    state: 'restarting',
    restart_scheduled: true,
    requires_restart: false,
    message: 'El servicio se reiniciará en unos segundos para aplicar la configuración.'
  };
}


// ---------------------------------------------------------------------------
// MariaDB config store: same tables and encryption as the Python kit
// (admin_kit.MariaDBSecretStore). AES-256-GCM per value, AAD
// `service|kind|name`; the data key (DEK) lives in `kit_keys` wrapped by the
// KEK from ADMIN_KIT_KEK (AAD `service|dek`). `NAME_FILE` reads a value from
// a file. TLS with a pinned CA is mandatory.

class StoreError extends Error {}
class StoreUnavailable extends StoreError {}

const UNAVAILABLE_CODES = new Set([
  'ECONNREFUSED', 'ETIMEDOUT', 'EHOSTUNREACH', 'ENETUNREACH', 'ECONNRESET',
  'ENOTFOUND', 'EAI_AGAIN', 'PROTOCOL_CONNECTION_LOST'
]);

function envValue(env, name) {
  const file = (env[`${name}_FILE`] || '').trim();
  if (file) {
    try {
      return fs.readFileSync(file, 'utf8').trim();
    } catch {
      throw new StoreError(`no se pudo leer ${name}_FILE`);
    }
  }
  return env[name] || '';
}

function nowIso() {
  return new Date().toISOString().replace(/\.\d{3}Z$/, '+00:00');
}

function seal(key, plaintext, aad) {
  const nonce = require('crypto').randomBytes(12);
  const cipher = require('crypto').createCipheriv('aes-256-gcm', key, nonce);
  cipher.setAAD(Buffer.from(aad));
  const body = Buffer.concat([cipher.update(plaintext), cipher.final()]);
  return Buffer.concat([nonce, body, cipher.getAuthTag()]);
}

function open(key, blob, aad) {
  const decipher = require('crypto').createDecipheriv('aes-256-gcm', key, blob.subarray(0, 12));
  decipher.setAAD(Buffer.from(aad));
  decipher.setAuthTag(blob.subarray(blob.length - 16));
  return Buffer.concat([decipher.update(blob.subarray(12, blob.length - 16)), decipher.final()]);
}

function dbConfigured(env = process.env) {
  return Boolean((env.ADMIN_KIT_DB_HOST || '').trim());
}

class ConfigDb {
  constructor(service, env = process.env) {
    this.service = service;
    const keks = envValue(env, 'ADMIN_KIT_KEK').split(',').map(k => k.trim()).filter(Boolean);
    if (!keks.length) throw new StoreError('ADMIN_KIT_KEK no está configurada');
    this.keks = keks.map(k => {
      const raw = Buffer.from(k, 'base64url');
      if (raw.length !== 32) throw new StoreError('ADMIN_KIT_KEK debe ser una clave de 32 bytes en base64');
      return raw;
    });
    let ca = envValue(env, 'ADMIN_KIT_DB_CA').trim();
    if (!ca) throw new StoreError('ADMIN_KIT_DB_CA es obligatoria: la base exige TLS');
    if (!ca.includes('BEGIN CERTIFICATE')) ca = fs.readFileSync(ca, 'utf8');
    this.connArgs = {
      host: env.ADMIN_KIT_DB_HOST,
      port: Number(env.ADMIN_KIT_DB_PORT || 3306),
      user: env.ADMIN_KIT_DB_USER,
      password: envValue(env, 'ADMIN_KIT_DB_PASSWORD'),
      database: env.ADMIN_KIT_DB_NAME,
      connectTimeout: 5000,
      charset: 'utf8mb4',
      // The CA pins the server; the lab reaches it by IP, not by hostname.
      ssl: { ca, rejectUnauthorized: true, verifyIdentity: false }
    };
    this.dek = null;
  }

  static classify(error, prefix) {
    if (error instanceof StoreError) return error;
    const code = error && error.code;
    const message = `${prefix}: ${error && error.message}`;
    return UNAVAILABLE_CODES.has(code) ? new StoreUnavailable(message) : new StoreError(message);
  }

  async run(fn) {
    const mysql = require('mysql2/promise');
    let conn;
    try {
      conn = await mysql.createConnection(this.connArgs);
    } catch (error) {
      throw ConfigDb.classify(error, 'base de configuración no disponible');
    }
    try {
      await conn.beginTransaction();
      const result = await fn(conn);
      await conn.commit();
      return result;
    } catch (error) {
      try { await conn.rollback(); } catch { /* ignore */ }
      throw ConfigDb.classify(error, 'error en la base de configuración');
    } finally {
      try { await conn.end(); } catch { /* ignore */ }
    }
  }

  async init() {
    await this.run(async conn => {
      await conn.query('CREATE TABLE IF NOT EXISTS kit_keys (id INT AUTO_INCREMENT PRIMARY KEY, wrapped VARBINARY(256) NOT NULL, created_at VARCHAR(32) NOT NULL) ENGINE=InnoDB');
      await conn.query('CREATE TABLE IF NOT EXISTS kit_entries (kind VARCHAR(16) NOT NULL, name VARCHAR(190) NOT NULL, value VARBINARY(16384) NOT NULL, key_id INT NOT NULL, updated_at VARCHAR(32) NOT NULL, PRIMARY KEY(kind, name)) ENGINE=InnoDB');
      await conn.query('CREATE TABLE IF NOT EXISTS kit_meta (name VARCHAR(64) PRIMARY KEY, value VARCHAR(255) NOT NULL) ENGINE=InnoDB');
    });
    // A wrong KEK must stop the service at start, not degrade silently.
    await this.run(conn => this.currentDek(conn));
  }

  unwrap(wrapped) {
    for (const kek of this.keks) {
      try {
        return open(kek, wrapped, `${this.service}|dek`);
      } catch { /* try the next KEK */ }
    }
    throw new StoreError('ninguna KEK descifra la clave de datos');
  }

  async currentDek(conn) {
    if (this.dek) return this.dek;
    const [rows] = await conn.query('SELECT id, wrapped FROM kit_keys ORDER BY id DESC LIMIT 1');
    if (!rows.length) {
      const dek = require('crypto').randomBytes(32);
      const [result] = await conn.query('INSERT INTO kit_keys(wrapped, created_at) VALUES(?, ?)', [seal(this.keks[0], dek, `${this.service}|dek`), nowIso()]);
      this.dek = { id: result.insertId, key: dek };
    } else {
      this.dek = { id: Number(rows[0].id), key: this.unwrap(Buffer.from(rows[0].wrapped)) };
    }
    return this.dek;
  }

  async dekById(conn, id) {
    const current = await this.currentDek(conn);
    if (current.id === id) return current.key;
    const [rows] = await conn.query('SELECT wrapped FROM kit_keys WHERE id=?', [id]);
    if (!rows.length) throw new StoreError('clave de datos ausente');
    return this.unwrap(Buffer.from(rows[0].wrapped));
  }

  async touch(conn) {
    await conn.query("INSERT INTO kit_meta(name,value) VALUES('last_change',?) ON DUPLICATE KEY UPDATE value=VALUES(value)", [nowIso()]);
  }

  async putIn(conn, kind, name, value) {
    const { id, key } = await this.currentDek(conn);
    const blob = seal(key, Buffer.from(value, 'utf8'), `${this.service}|${kind}|${name}`);
    await conn.query(
      'INSERT INTO kit_entries(kind,name,value,key_id,updated_at) VALUES(?,?,?,?,?) ON DUPLICATE KEY UPDATE value=VALUES(value), key_id=VALUES(key_id), updated_at=VALUES(updated_at)',
      [kind, name, blob, id, nowIso()]
    );
    await this.touch(conn);
  }

  put(kind, name, value) {
    return this.run(conn => this.putIn(conn, kind, name, value));
  }

  remove(kind, name) {
    return this.run(async conn => {
      await conn.query('DELETE FROM kit_entries WHERE kind=? AND name=?', [kind, name]);
      await this.touch(conn);
    });
  }

  all() {
    return this.run(async conn => {
      const [rows] = await conn.query('SELECT kind, name, value, key_id, updated_at FROM kit_entries');
      const out = [];
      for (const row of rows) {
        const key = await this.dekById(conn, Number(row.key_id));
        let value;
        try {
          value = open(key, Buffer.from(row.value), `${this.service}|${row.kind}|${row.name}`).toString('utf8');
        } catch {
          throw new StoreError(`valor alterado o de otro servicio: ${row.kind}/${row.name}`);
        }
        out.push({ kind: String(row.kind), name: String(row.name), value, updated_at: String(row.updated_at) });
      }
      return out;
    });
  }

  meta(name) {
    return this.run(async conn => {
      const [rows] = await conn.query('SELECT value FROM kit_meta WHERE name=?', [name]);
      return rows.length ? String(rows[0].value) : null;
    });
  }

  /** Copy local entries into the database once (first use). */
  async importOnce(entries) {
    if (await this.meta('imported_local')) return false;
    await this.run(async conn => {
      for (const { kind, name, value } of entries) {
        if (value !== '' && value !== undefined && value !== null) await this.putIn(conn, kind, name, String(value));
      }
      const secrets = entries.filter(e => e.kind === 'secret').length;
      await conn.query(
        "INSERT INTO kit_meta(name,value) VALUES('imported_local',?) ON DUPLICATE KEY UPDATE value=value",
        [`${nowIso()} secrets=${secrets} settings=${entries.length - secrets}`]
      );
    });
    return true;
  }

  /** Re-encrypt every data key with the first KEK (after a rotation). */
  rewrapKeys() {
    return this.run(async conn => {
      const [rows] = await conn.query('SELECT id, wrapped FROM kit_keys');
      for (const row of rows) {
        const dek = this.unwrap(Buffer.from(row.wrapped));
        await conn.query('UPDATE kit_keys SET wrapped=? WHERE id=?', [seal(this.keks[0], dek, `${this.service}|dek`), row.id]);
      }
      return rows.length;
    });
  }
}

function newKek() {
  return require('crypto').randomBytes(32).toString('base64url');
}

module.exports = {
  BOOT_TIME, redact, installLogging, readLogs, scheduleRestart,
  ConfigDb, StoreError, StoreUnavailable, dbConfigured, envValue, newKek
};
