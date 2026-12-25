'use strict';

const crypto = require('crypto');
const db = require('./db');

const COOKIE_NAME = 'sod_sid';
const SESSION_HOURS = Math.max(1, Number(process.env.SESSION_HOURS || 12));
const IDLE_TIMEOUT_MINUTES = Math.max(2, Number(process.env.IDLE_TIMEOUT_MINUTES || 15));
// 'block' (default): reject a 2nd concurrent login while an active session exists
// 'replace': sign out the previous session and let the new login take over
const CONCURRENT_LOGIN_POLICY = String(process.env.CONCURRENT_LOGIN_POLICY || 'block').toLowerCase();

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

// Session cookie (no maxAge/expires -> browser drops it on close; reload also clears it via logout)
function cookieOptions(req) {
  const isHttps = !!(req && (req.secure || req.headers['x-forwarded-proto'] === 'https'));
  const forceSecure = process.env.COOKIE_SECURE === 'true' || (process.env.NODE_ENV === 'production' && isHttps);
  return {
    httpOnly: true,
    sameSite: 'lax',
    secure: forceSecure,
    path: '/',
  };
}

// Per-IP login rate limiter (25 attempts per 10 minutes)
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

async function cleanupExpiredSessions() {
  await db.query(
    `DELETE FROM auth_sessions
     WHERE expires_at < NOW() - INTERVAL '24 hours'
        OR (revoked_reason IS NULL AND last_active_at < NOW() - ($1 * INTERVAL '1 minute'))`,
    [IDLE_TIMEOUT_MINUTES]
  ).catch(() => {});
}

async function checkConcurrentSession(req, accountId) {
  await cleanupExpiredSessions();
  const rawExisting = req.cookies && req.cookies[COOKIE_NAME];
  const ownHash = rawExisting ? hashToken(rawExisting) : null;
  if (ownHash) {
    await db.query(`DELETE FROM auth_sessions WHERE token_hash = $1`, [ownHash]).catch(() => {});
  }
  if (CONCURRENT_LOGIN_POLICY === 'replace') {
    await db.query(
      `UPDATE auth_sessions SET revoked_reason = 'replaced'
       WHERE account_id = $1 AND revoked_reason IS NULL`,
      [accountId]
    );
    return { allowed: true };
  }
  const { rows } = await db.query(
    `SELECT token_hash FROM auth_sessions
     WHERE account_id = $1
       AND revoked_reason IS NULL
       AND expires_at > NOW()
       AND last_active_at > NOW() - ($2 * INTERVAL '1 minute')
     LIMIT 1`,
    [accountId, IDLE_TIMEOUT_MINUTES]
  );
  if (rows.length) {
    return {
      allowed: false,
      error: `This account is already signed in on another browser or device. Sign out there first, ask an Admin to end the active session, or wait ${IDLE_TIMEOUT_MINUTES} minutes for inactivity timeout.`,
    };
  }
  return { allowed: true };
}

async function createSession(req, res, accountId) {
  const rawToken = crypto.randomBytes(32).toString('hex');
  const tokenHash = hashToken(rawToken);
  const ttlMs = SESSION_HOURS * 3600 * 1000;
  const expiresAt = new Date(Date.now() + ttlMs);
  await db.query(
    `INSERT INTO auth_sessions (token_hash, account_id, last_active_at, expires_at, revoked_reason)
     VALUES ($1, $2, NOW(), $3, NULL)`,
    [tokenHash, accountId, expiresAt.toISOString()]
  );
  cleanupExpiredSessions();
  res.cookie(COOKIE_NAME, rawToken, cookieOptions(req));
}

async function destroySession(req, res) {
  const rawToken = req.cookies && req.cookies[COOKIE_NAME];
  if (rawToken) {
    await db.query(`DELETE FROM auth_sessions WHERE token_hash = $1`, [hashToken(rawToken)]).catch(() => {});
  }
  res.clearCookie(COOKIE_NAME, cookieOptions(req));
}

async function revokeAccountSessions(accountId, client, reason) {
  const runner = client || db;
  if (reason) {
    await runner.query(
      `UPDATE auth_sessions SET revoked_reason = $2 WHERE account_id = $1 AND revoked_reason IS NULL`,
      [accountId, reason]
    );
  } else {
    await runner.query(`DELETE FROM auth_sessions WHERE account_id = $1`, [accountId]);
  }
}

async function loadSession(req, res, next) {
  req.user = null;
  req.authCode = null;
  req.authMessage = null;
  const rawToken = req.cookies && req.cookies[COOKIE_NAME];
  if (!rawToken) return next();

  const tHash = hashToken(rawToken);
  try {
    const { rows } = await db.query(
      `SELECT a.id, a.username, a.display_name, a.role, a.is_active,
              s.expires_at, s.last_active_at, s.revoked_reason,
              (s.expires_at <= NOW()) AS is_expired,
              (s.last_active_at <= NOW() - ($2 * INTERVAL '1 minute')) AS is_idle
       FROM auth_sessions s
       JOIN app_accounts a ON a.id = s.account_id
       WHERE s.token_hash = $1`,
      [tHash, IDLE_TIMEOUT_MINUTES]
    );
    if (!rows.length) {
      res.clearCookie(COOKIE_NAME, cookieOptions(req));
      return next();
    }
    const r = rows[0];
    if (!r.is_active || r.revoked_reason === 'disabled') {
      res.clearCookie(COOKIE_NAME, cookieOptions(req));
      req.authCode = 'SESSION_DISABLED';
      req.authMessage = 'Your account was disabled or your password was reset by an Admin. Please sign in again.';
      return next();
    }
    if (r.revoked_reason === 'replaced') {
      res.clearCookie(COOKIE_NAME, cookieOptions(req));
      req.authCode = 'SESSION_REPLACED';
      req.authMessage = 'Signed out because this account was signed in from another browser or device.';
      return next();
    }
    if (r.revoked_reason === 'forced') {
      res.clearCookie(COOKIE_NAME, cookieOptions(req));
      req.authCode = 'SESSION_ENDED';
      req.authMessage = 'Your session was ended by an Admin. Please sign in again.';
      return next();
    }
    if (r.is_expired || r.is_idle) {
      await db.query(`DELETE FROM auth_sessions WHERE token_hash = $1`, [tHash]).catch(() => {});
      res.clearCookie(COOKIE_NAME, cookieOptions(req));
      req.authCode = 'SESSION_TIMEOUT';
      req.authMessage = `You were signed out after ${IDLE_TIMEOUT_MINUTES} minutes of inactivity. Please sign in again.`;
      return next();
    }

    if (req.path !== '/auth/ping' && req.path !== '/auth/logout') {
      await db.query(`UPDATE auth_sessions SET last_active_at = NOW() WHERE token_hash = $1`, [tHash]).catch(() => {});
    }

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
  if (!req.user) {
    return res.status(401).json({
      error: req.authMessage || 'Authentication required. Please sign in.',
      code: req.authCode || 'AUTH_REQUIRED',
    });
  }
  return next();
}

function requireAdmin(req, res, next) {
  if (!req.user) {
    return res.status(401).json({
      error: req.authMessage || 'Authentication required.',
      code: req.authCode || 'AUTH_REQUIRED',
    });
  }
  if (req.user.role !== 'admin') return res.status(403).json({ error: 'Admin access required.' });
  return next();
}

module.exports = {
  COOKIE_NAME,
  IDLE_TIMEOUT_MINUTES,
  CONCURRENT_LOGIN_POLICY,
  hashPassword,
  verifyPassword,
  checkRateLimit,
  checkConcurrentSession,
  createSession,
  destroySession,
  revokeAccountSessions,
  loadSession,
  requireAuth,
  requireAdmin,
};
