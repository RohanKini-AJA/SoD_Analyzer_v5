'use strict';

const { Pool } = require('pg');

const LEGACY_SEED_ACCOUNTS = [
  { username: 'admin1',  displayName: 'Admin 1',  role: 'admin',  hash: 'legacy:6b5ae4ae13643888:5b9d6f9318dd5930a8ee44bc825b60828487cfddcd10bbf91132dc14cd859ffe' },
  { username: 'admin2',  displayName: 'Admin 2',  role: 'admin',  hash: 'legacy:a2d5525ddf30b965:19848a16ae95c91a5edac7b6fa63c1398d70ce4d685c97dfc01a4d1f601edeb9' },
  { username: 'viewer1', displayName: 'Viewer 1', role: 'viewer', hash: 'legacy:d27c0490480b78b8:707e7f8e702b61022d19955c99dc48a06ed5c916c438cde37bfee1c816bc45c0' },
  { username: 'viewer2', displayName: 'Viewer 2', role: 'viewer', hash: 'legacy:47ff4a563f3484d5:5bb4b448ab4111e33b87a6b2a775e275f1f223b6a0655531c34eb2a8433c9562' },
  { username: 'viewer3', displayName: 'Viewer 3', role: 'viewer', hash: 'legacy:b5a2d963eaf7ca7f:c45017ddc18f26cdd7bcd48ad0f0e212fcd3e4ce26aec34e8d8247849d87443b' },
  { username: 'viewer4', displayName: 'Viewer 4', role: 'viewer', hash: 'legacy:944208d7c31ece65:9085a9ed008733d93ae32ba0fd5befd7976ddec2b3f7ecb461b6a69b48e48b66' },
];

function resolveSsl(connStr) {
  const mode = String(process.env.PG_SSL || 'auto').toLowerCase();
  if (mode === 'false' || mode === '0' || mode === 'off') return false;
  if (mode === 'true' || mode === '1' || mode === 'on') return { rejectUnauthorized: false };
  if (!connStr) return false;
  if (/sslmode=disable/i.test(connStr)) return false;
  if (/localhost|127\.0\.0\.1|::1/i.test(connStr) && !/sslmode=(require|verify)/i.test(connStr)) return false;
  return { rejectUnauthorized: false };
}

let pool = null;
function getPool() {
  if (!pool) {
    const connStr = process.env.DATABASE_URL;
    if (!connStr) {
      throw new Error('DATABASE_URL environment variable is not set. Copy .env.example to .env and configure your PostgreSQL connection string.');
    }
    pool = new Pool({
      connectionString: connStr,
      ssl: resolveSsl(connStr),
      max: Number(process.env.PG_POOL_MAX || 10),
      idleTimeoutMillis: 30000,
      connectionTimeoutMillis: 10000,
    });
    pool.on('error', (err) => {
      console.error('[DB] Unexpected idle client error:', err.message);
    });
  }
  return pool;
}

const SCHEMA_SQL = `
CREATE TABLE IF NOT EXISTS app_accounts (
  id            SERIAL PRIMARY KEY,
  username      TEXT NOT NULL UNIQUE,
  display_name  TEXT NOT NULL DEFAULT '',
  role          TEXT NOT NULL CHECK (role IN ('admin', 'viewer')),
  password_hash TEXT NOT NULL,
  is_active     BOOLEAN NOT NULL DEFAULT TRUE,
  created_by    TEXT NOT NULL DEFAULT 'system',
  created_at    TIMESTAMPTZ NOT NULL DEFAULT NOW(),
  last_login_at TIMESTAMPTZ
);

CREATE TABLE IF NOT EXISTS auth_sessions (
  token_hash     TEXT PRIMARY KEY,
  account_id     INTEGER NOT NULL REFERENCES app_accounts(id) ON DELETE CASCADE,
  created_at     TIMESTAMPTZ NOT NULL DEFAULT NOW(),
  last_active_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
  expires_at     TIMESTAMPTZ NOT NULL,
  revoked_reason TEXT
);
ALTER TABLE auth_sessions ADD COLUMN IF NOT EXISTS last_active_at TIMESTAMPTZ NOT NULL DEFAULT NOW();
ALTER TABLE auth_sessions ADD COLUMN IF NOT EXISTS revoked_reason TEXT;
CREATE INDEX IF NOT EXISTS idx_auth_sessions_account ON auth_sessions(account_id);
CREATE INDEX IF NOT EXISTS idx_auth_sessions_expires ON auth_sessions(expires_at);

CREATE TABLE IF NOT EXISTS app_settings (
  id          INTEGER PRIMARY KEY CHECK (id = 1),
  version     BIGINT NOT NULL DEFAULT 1,
  mode        TEXT NOT NULL DEFAULT 'inter',
  settings    JSONB NOT NULL DEFAULT '{}'::jsonb,
  updated_by  TEXT NOT NULL DEFAULT 'system',
  updated_at  TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

CREATE TABLE IF NOT EXISTS role_overlay_defs (
  id         SERIAL PRIMARY KEY,
  app        TEXT NOT NULL,
  role_name  TEXT NOT NULL,
  mode       TEXT NOT NULL CHECK (mode IN ('append', 'replace')),
  fns_json   JSONB NOT NULL DEFAULT '[]'::jsonb,
  file_name  TEXT NOT NULL DEFAULT '',
  batch_id   TEXT NOT NULL DEFAULT '',
  created_by TEXT NOT NULL DEFAULT 'system',
  created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);
CREATE INDEX IF NOT EXISTS idx_role_overlay_batch ON role_overlay_defs(batch_id);

CREATE TABLE IF NOT EXISTS added_users (
  id          SERIAL PRIMARY KEY,
  user_id     TEXT NOT NULL,
  name        TEXT NOT NULL DEFAULT '',
  email       TEXT NOT NULL DEFAULT '',
  designation TEXT NOT NULL DEFAULT '',
  department  TEXT NOT NULL DEFAULT '',
  app         TEXT NOT NULL,
  role_name   TEXT NOT NULL DEFAULT '',
  file_name   TEXT NOT NULL DEFAULT '',
  batch_id    TEXT NOT NULL DEFAULT '',
  created_by  TEXT NOT NULL DEFAULT 'system',
  created_at  TIMESTAMPTZ NOT NULL DEFAULT NOW()
);
CREATE INDEX IF NOT EXISTS idx_added_users_batch ON added_users(batch_id);

CREATE TABLE IF NOT EXISTS custom_functions (
  id         SERIAL PRIMARY KEY,
  fn_id      TEXT NOT NULL UNIQUE,
  app        TEXT NOT NULL,
  name       TEXT NOT NULL,
  module     TEXT NOT NULL DEFAULT '',
  given_to   TEXT NOT NULL DEFAULT '',
  created_by TEXT NOT NULL DEFAULT 'system',
  created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

CREATE TABLE IF NOT EXISTS custom_risks (
  id           SERIAL PRIMARY KEY,
  kind         TEXT NOT NULL CHECK (kind IN ('intra', 'inter')),
  risk_id      TEXT NOT NULL,
  description  TEXT NOT NULL DEFAULT '',
  risk_level   TEXT NOT NULL DEFAULT 'Medium',
  app          TEXT NOT NULL DEFAULT '',
  sides_json   JSONB NOT NULL DEFAULT '[]'::jsonb,
  fn_ids_json  JSONB NOT NULL DEFAULT '[]'::jsonb,
  sap_function TEXT NOT NULL DEFAULT '',
  tcodes_json  JSONB NOT NULL DEFAULT '[]'::jsonb,
  source_kind  TEXT NOT NULL DEFAULT 'custom',
  file_name    TEXT NOT NULL DEFAULT '',
  batch_id     TEXT NOT NULL DEFAULT '',
  created_by   TEXT NOT NULL DEFAULT 'system',
  created_at   TIMESTAMPTZ NOT NULL DEFAULT NOW()
);
CREATE INDEX IF NOT EXISTS idx_custom_risks_batch ON custom_risks(batch_id);

CREATE TABLE IF NOT EXISTS admin_activity_log (
  id              SERIAL PRIMARY KEY,
  batch_id        TEXT NOT NULL DEFAULT '',
  kind            TEXT NOT NULL,
  file_name       TEXT NOT NULL DEFAULT '',
  summary         TEXT NOT NULL DEFAULT '',
  detail_json     JSONB NOT NULL DEFAULT '[]'::jsonb,
  superseded_json JSONB,
  created_by      TEXT NOT NULL DEFAULT 'system',
  created_at      TIMESTAMPTZ NOT NULL DEFAULT NOW(),
  reverted_at     TIMESTAMPTZ,
  reverted_by     TEXT
);
CREATE INDEX IF NOT EXISTS idx_admin_log_created ON admin_activity_log(created_at DESC);

CREATE TABLE IF NOT EXISTS assignment_ledger (
  id                 SERIAL PRIMARY KEY,
  saved_at           TIMESTAMPTZ NOT NULL DEFAULT NOW(),
  saved_by           TEXT NOT NULL,
  person_key         TEXT NOT NULL,
  person_name        TEXT NOT NULL,
  person_ids_json    JSONB NOT NULL DEFAULT '[]'::jsonb,
  person_emails_json JSONB NOT NULL DEFAULT '[]'::jsonb,
  designation        TEXT NOT NULL DEFAULT '',
  department         TEXT NOT NULL DEFAULT '',
  items_json         JSONB NOT NULL DEFAULT '[]'::jsonb,
  new_conflicts_json JSONB NOT NULL DEFAULT '[]'::jsonb,
  decision           TEXT NOT NULL CHECK (decision IN ('no-conflict', 'approved', 'mitigated', 'rejected')),
  approver           TEXT NOT NULL,
  note               TEXT NOT NULL DEFAULT '',
  revoked_at         TIMESTAMPTZ,
  revoked_by         TEXT,
  revoke_note        TEXT
);
CREATE INDEX IF NOT EXISTS idx_ledger_person ON assignment_ledger(person_key);
CREATE INDEX IF NOT EXISTS idx_ledger_saved ON assignment_ledger(saved_at DESC);
`;

let initPromise = null;
async function ensureInit() {
  if (initPromise) return initPromise;
  initPromise = (async () => {
    const p = getPool();
    await p.query(SCHEMA_SQL);
    await p.query(`INSERT INTO app_settings (id, version, mode, settings) VALUES (1, 1, 'inter', '{}'::jsonb) ON CONFLICT (id) DO NOTHING`);
    const { rows } = await p.query('SELECT COUNT(*)::int AS cnt FROM app_accounts');
    if (rows[0].cnt === 0) {
      for (const acc of LEGACY_SEED_ACCOUNTS) {
        await p.query(
          `INSERT INTO app_accounts (username, display_name, role, password_hash, is_active, created_by)
           VALUES ($1, $2, $3, $4, TRUE, 'system')
           ON CONFLICT (username) DO NOTHING`,
          [acc.username, acc.displayName, acc.role, acc.hash]
        );
      }
      console.log('[DB] Seeded 6 initial accounts (admin1-2, viewer1-4).');
    }
  })().catch((err) => {
    initPromise = null;
    throw err;
  });
  return initPromise;
}

async function query(text, params) {
  await ensureInit();
  return getPool().query(text, params);
}

async function withTransaction(fn) {
  await ensureInit();
  const client = await getPool().connect();
  try {
    await client.query('BEGIN');
    const res = await fn(client);
    await client.query('COMMIT');
    return res;
  } catch (err) {
    try { await client.query('ROLLBACK'); } catch (_) {}
    throw err;
  } finally {
    client.release();
  }
}

async function bumpVersion(client, by) {
  const runner = client || getPool();
  const { rows } = await runner.query(
    `UPDATE app_settings SET version = version + 1, updated_by = $1, updated_at = NOW() WHERE id = 1 RETURNING version`,
    [by || 'system']
  );
  return rows[0] ? Number(rows[0].version) : Date.now();
}

module.exports = { getPool, ensureInit, query, withTransaction, bumpVersion };
