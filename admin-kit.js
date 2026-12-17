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

module.exports = { BOOT_TIME, redact, installLogging, readLogs, scheduleRestart };
