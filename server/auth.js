'use strict';

const crypto = require('crypto');
const db = require('./db');

const COOKIE_NAME = 'sod_sid';
const SESSION_HOURS = Math.max(1, Number(process.env.SESSION_HOURS || 12));

// Pure Node.js scrypt password hashing (zero C++ native dependencies)
function hashPassword(password) {
  const salt = crypto.randomBytes(16).toString('hex');
  const derived = crypto.scryptSync(String(password), salt, 64, { N: 16384, r: 8, p: 1 }).toString('hex');
  return `scrypt:${salt}:${derived}`;
}

function timingSafeHexEqual(a, b) {
  if (!a || !b || a.length !== b.length) return false;
  try {
    return crypto.timingSafeEqual(Buffer.from(a, 'hex'), Buffer.from(b, 'hex'));
  } catch (_) {
    return false;
  }
}

function verifyPassword(password, storedHash) {
  const parts = String(storedHash || '').split(':');
  if (parts.length !== 3) return { ok: false, needsUpgrade: false };
  const [scheme, salt, expected] = parts;
  if (scheme === 'scrypt') {
    const derived = crypto.scryptSync(String(password), salt, 64, { N: 16384, r: 8, p: 1 }).toString('hex');
    return { ok: timingSafeHexEqual(derived, expected), needsUpgrade: false };
  }
  if (scheme === 'legacy') {
    const digest = crypto.createHash('sha256').update(`${salt}:${String(password)}`).digest('hex');
    const ok = timingSafeHexEqual(digest, expected);
    return { ok, needsUpgrade: ok };
  }
  return { ok: false, needsUpgrade: false };
}

function hashToken(rawToken) {
  return crypto.createHash('sha256').update(String(rawToken)).digest('hex');
}

function cookieOptions(req, maxAgeMs) {
  const isHttps = !!(req && (req.secure || req.headers['x-forwarded-proto'] === 'https'));
  const forceSecure = process.env.COOKIE_SECURE === 'true' || (process.env.NODE_ENV === 'production' && isHttps);
  const opts = {
    httpOnly: true,
    sameSite: 'lax',
    secure: forceSecure,
    path: '/',
  };
  if (typeof maxAgeMs === 'number') opts.maxAge = maxAgeMs;
  return opts;
}

// Simple per-IP login rate limiter (25 attempts per 10 minutes)
const loginAttempts = new Map();
function checkRateLimit(req) {
  const ip = String(req.headers['x-forwarded-for'] || req.socket.remoteAddress || 'local').split(',')[0].trim();
  const now = Date.now();
  const windowMs = 10 * 60 * 1000;
  const arr = (loginAttempts.get(ip) || []).filter((t) => now - t < windowMs);
  if (arr.length >= 25) return false;
  arr.push(now);
  loginAttempts.set(ip, arr);
  if (loginAttempts.size > 500) {
    for (const [k, v] of loginAttempts.entries()) {
      if (!v.some((t) => now - t < windowMs)) loginAttempts.delete(k);
    }
  }
  return true;
}

async function createSession(req, res, accountId) {
  const rawToken = crypto.randomBytes(32).toString('hex');
  const tokenHash = hashToken(rawToken);
  const ttlMs = SESSION_HOURS * 3600 * 1000;
  const expiresAt = new Date(Date.now() + ttlMs);
  await db.query(
    `INSERT INTO auth_sessions (token_hash, account_id, expires_at) VALUES ($1, $2, $3)`,
    [tokenHash, accountId, expiresAt.toISOString()]
  );
  // Opportunistic cleanup of expired sessions
  db.query(`DELETE FROM auth_sessions WHERE expires_at < NOW()`).catch(() => {});
  res.cookie(COOKIE_NAME, rawToken, cookieOptions(req, ttlMs));
}

async function destroySession(req, res) {
  const rawToken = req.cookies && req.cookies[COOKIE_NAME];
  if (rawToken) {
    await db.query(`DELETE FROM auth_sessions WHERE token_hash = $1`, [hashToken(rawToken)]).catch(() => {});
  }
  res.clearCookie(COOKIE_NAME, cookieOptions(req));
}

async function revokeAccountSessions(accountId, client) {
  const runner = client || db;
  await runner.query(`DELETE FROM auth_sessions WHERE account_id = $1`, [accountId]);
}

async function loadSession(req, res, next) {
  req.user = null;
  const rawToken = req.cookies && req.cookies[COOKIE_NAME];
  if (!rawToken) return next();
  try {
    const { rows } = await db.query(
      `SELECT a.id, a.username, a.display_name, a.role, a.is_active, s.expires_at
       FROM auth_sessions s
       JOIN app_accounts a ON a.id = s.account_id
       WHERE s.token_hash = $1 AND s.expires_at > NOW()`,
      [hashToken(rawToken)]
    );
    if (!rows.length || !rows[0].is_active) {
      res.clearCookie(COOKIE_NAME, cookieOptions(req));
      return next();
    }
    const r = rows[0];
    req.user = {
      id: r.id,
      username: r.username,
      displayName: r.display_name || r.username,
      role: r.role,
      label: r.role === 'admin' ? 'Admin' : 'Viewer',
    };
    return next();
  } catch (err) {
    return next(err);
  }
}

function requireAuth(req, res, next) {
  if (!req.user) return res.status(401).json({ error: 'Authentication required. Please sign in.' });
  return next();
}

function requireAdmin(req, res, next) {
  if (!req.user) return res.status(401).json({ error: 'Authentication required.' });
  if (req.user.role !== 'admin') return res.status(403).json({ error: 'Admin access required.' });
  return next();
}

module.exports = {
  COOKIE_NAME,
  hashPassword,
  verifyPassword,
  checkRateLimit,
  createSession,
  destroySession,
  revokeAccountSessions,
  loadSession,
  requireAuth,
  requireAdmin,
};
