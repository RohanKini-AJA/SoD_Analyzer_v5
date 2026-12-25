#!/usr/bin/env node
'use strict';

require('dotenv').config();
const db = require('../server/db');
const auth = require('../server/auth');

async function main() {
  const [, , rawUser, password, rawRole = 'admin', ...nameParts] = process.argv;
  if (!rawUser || !password) {
    console.log('Usage: node scripts/create-account.js <username> <password> [admin|viewer] [Display Name]');
    process.exit(1);
  }
  const username = String(rawUser).trim().toLowerCase();
  const role = String(rawRole).trim().toLowerCase();
  if (!['admin', 'viewer'].includes(role)) {
    console.error('Role must be "admin" or "viewer".');
    process.exit(1);
  }
  if (password.length < 8) {
    console.error('Password must be at least 8 characters.');
    process.exit(1);
  }
  const displayName = nameParts.join(' ').trim() || username;
  const hash = auth.hashPassword(password);

  await db.ensureInit();
  const { rows } = await db.query(
    `INSERT INTO app_accounts (username, display_name, role, password_hash, is_active, created_by)
     VALUES ($1, $2, $3, $4, TRUE, 'cli')
     ON CONFLICT (username)
     DO UPDATE SET password_hash = EXCLUDED.password_hash, role = EXCLUDED.role, display_name = EXCLUDED.display_name, is_active = TRUE
     RETURNING id, username, display_name, role`,
    [username, displayName, role, hash]
  );
  console.log('Account saved:', rows[0]);
  await db.getPool().end();
}

main().catch((err) => {
  console.error('Failed:', err.message);
  process.exit(1);
});
