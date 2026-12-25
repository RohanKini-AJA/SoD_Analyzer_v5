'use strict';

require('dotenv').config();
const path = require('path');
const crypto = require('crypto');
const express = require('express');
const helmet = require('helmet');
const cookieParser = require('cookie-parser');
const multer = require('multer');

const db = require('./server/db');
const auth = require('./server/auth');
const sod = require('./server/sodService');

const app = express();
app.set('trust proxy', 1);

app.use(helmet({ contentSecurityPolicy: false }));
app.use(cookieParser());
app.use(express.json({ limit: '10mb' }));
app.use(express.static(path.join(__dirname, 'public'), { index: false }));

const upload = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: 15 * 1024 * 1024, files: 10 },
});

const asyncRoute = (fn) => (req, res, next) => Promise.resolve(fn(req, res, next)).catch(next);
const newBatchId = () => 'b' + Date.now().toString(36) + crypto.randomBytes(3).toString('hex');
const lc = (v) => String(v || '').toLowerCase().trim();
const plural = (n, one, many) => `${n.toLocaleString()} ${n === 1 ? one : many || one + 's'}`;

function sendExcel(res, buffer, fileName) {
  const safeName = String(fileName || 'export.xlsx').replace(/[^\w.-]+/g, '_');
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', `attachment; filename="${safeName}"`);
  res.send(buffer);
}

// Prevent proxy/browser caching of authenticated API responses
app.use('/api', (req, res, next) => {
  res.setHeader('Cache-Control', 'no-store, no-cache, must-revalidate, private');
  next();
});

// Load session cookie onto req.user for all API routes
app.use('/api', auth.loadSession);

// ================================================================ Healthcheck
app.get('/healthz', asyncRoute(async (req, res) => {
  await db.ensureInit();
  await db.query('SELECT 1');
  res.json({ ok: true, db: true, time: new Date().toISOString() });
}));

// ================================================================ Authentication
app.post('/api/auth/login', asyncRoute(async (req, res) => {
  if (!auth.checkRateLimit(req)) {
    return res.status(429).json({ error: 'Too many login attempts. Please wait a few minutes and try again.' });
  }
  const username = lc(req.body && req.body.username);
  const password = String((req.body && req.body.password) || '');
  if (!username || !password) {
    return res.status(400).json({ error: 'Enter both username and password.' });
  }
  const { rows } = await db.query(
    `SELECT id, username, display_name, role, password_hash, is_active FROM app_accounts WHERE username = $1`,
    [username]
  );
  if (!rows.length) {
    return res.status(401).json({ error: 'Invalid username or password.' });
  }
  const acct = rows[0];
  if (!acct.is_active) {
    return res.status(403).json({ error: 'This account has been disabled. Contact an Admin.' });
  }
  const check = auth.verifyPassword(password, acct.password_hash);
  if (!check.ok) {
    return res.status(401).json({ error: 'Invalid username or password.' });
  }
  // Enforce single active session per account
  const conc = await auth.checkConcurrentSession(req, acct.id);
  if (!conc.allowed) {
    return res.status(409).json({ error: conc.error, code: 'CONCURRENT_LOGIN' });
  }
  // Transparently upgrade legacy SHA-256 seed hash to scrypt on first successful login
  if (check.needsUpgrade) {
    const upgraded = auth.hashPassword(password);
    await db.query(`UPDATE app_accounts SET password_hash = $1, last_login_at = NOW() WHERE id = $2`, [upgraded, acct.id]);
  } else {
    await db.query(`UPDATE app_accounts SET last_login_at = NOW() WHERE id = $1`, [acct.id]);
  }
  await auth.createSession(req, res, acct.id);
  return res.json({
    user: {
      id: acct.id,
      username: acct.username,
      displayName: acct.display_name || acct.username,
      role: acct.role,
      label: acct.role === 'admin' ? 'Admin' : 'Viewer',
    },
    idleTimeoutMinutes: auth.IDLE_TIMEOUT_MINUTES,
  });
}));

app.post('/api/auth/logout', asyncRoute(async (req, res) => {
  await auth.destroySession(req, res);
  res.json({ ok: true });
}));

app.get('/api/auth/me', (req, res) => {
  if (!req.user) {
    return res.status(401).json({
      user: null,
      error: req.authMessage || 'Authentication required.',
      code: req.authCode || 'AUTH_REQUIRED',
    });
  }
  return res.json({ user: req.user, idleTimeoutMinutes: auth.IDLE_TIMEOUT_MINUTES });
});

app.get('/api/auth/ping', (req, res) => {
  if (!req.user) {
    return res.status(401).json({
      ok: false,
      error: req.authMessage || 'Your session has expired. Please sign in again.',
      code: req.authCode || 'AUTH_REQUIRED',
    });
  }
  return res.json({ ok: true, idleTimeoutMinutes: auth.IDLE_TIMEOUT_MINUTES });
});

// ================================================================ Authenticated Viewer & Check Endpoints
app.get('/api/meta', auth.requireAuth, asyncRoute(async (req, res) => {
  const [rt, cntRes] = await Promise.all([
    sod.getRuntime(),
    db.query('SELECT COUNT(*)::int AS cnt FROM assignment_ledger'),
  ]);
  const meta = sod.getMeta(rt);
  meta.ledgerCount = cntRes.rows[0].cnt;
  res.json(meta);
}));

app.get('/api/users/search', auth.requireAuth, asyncRoute(async (req, res) => {
  const q = String(req.query.q || '').trim();
  const rt = await sod.getRuntime();
  res.json({ results: sod.searchPeople(rt, q) });
}));

app.get('/api/users/browse', auth.requireAuth, asyncRoute(async (req, res) => {
  const appFilter = String(req.query.app || '').trim();
  const rt = await sod.getRuntime();
  res.json({ people: sod.browsePeople(rt, appFilter) });
}));

app.get('/api/users/:key', auth.requireAuth, asyncRoute(async (req, res) => {
  const rt = await sod.getRuntime();
  const profile = await sod.getPersonProfile(rt, req.params.key);
  if (!profile) return res.status(404).json({ error: 'User not found.' });
  res.json(profile);
}));

app.get('/api/users/:key/export', auth.requireAuth, asyncRoute(async (req, res) => {
  const rt = await sod.getRuntime();
  const profile = await sod.getPersonProfile(rt, req.params.key);
  if (!profile) return res.status(404).json({ error: 'User not found.' });
  const buf = sod.buildExistingCheckExcel(profile, req.user.username);
  const slug = String(profile.person.name).replace(/[^\w.-]+/g, '_');
  sendExcel(res, buf, `SoD_Existing_Conflicts_${slug}_${new Date().toISOString().slice(0, 10)}.xlsx`);
}));

app.post('/api/check/user', auth.requireAuth, asyncRoute(async (req, res) => {
  const personKey = String((req.body && req.body.personKey) || '');
  const additions = Array.isArray(req.body && req.body.additions) ? req.body.additions : [];
  if (!personKey) return res.status(400).json({ error: 'personKey is required.' });
  const rt = await sod.getRuntime();
  const assessment = await sod.assessUserAssignment(rt, personKey, additions);
  if (!assessment) return res.status(404).json({ error: 'User not found.' });
  res.json(assessment);
}));

app.post('/api/check/user/export', auth.requireAuth, asyncRoute(async (req, res) => {
  const personKey = String((req.body && req.body.personKey) || '');
  const additions = Array.isArray(req.body && req.body.additions) ? req.body.additions : [];
  const decision = String((req.body && req.body.decision) || 'auto');
  const note = String((req.body && req.body.note) || '');
  const rt = await sod.getRuntime();
  const assessment = await sod.assessUserAssignment(rt, personKey, additions);
  if (!assessment) return res.status(404).json({ error: 'User not found.' });
  const buf = sod.buildUserCheckExcel(assessment, decision, req.user.username, note);
  const slug = String(assessment.person.name).replace(/[^\w.-]+/g, '_');
  sendExcel(res, buf, `SoD_Access_Check_${slug}_${new Date().toISOString().slice(0, 10)}.xlsx`);
}));

app.post('/api/check/roles', auth.requireAuth, asyncRoute(async (req, res) => {
  const additions = Array.isArray(req.body && req.body.additions) ? req.body.additions : [];
  const rt = await sod.getRuntime();
  const result = sod.assessRoles(rt, additions);
  res.json(result);
}));

app.post('/api/check/roles/export', auth.requireAuth, asyncRoute(async (req, res) => {
  const additions = Array.isArray(req.body && req.body.additions) ? req.body.additions : [];
  const rt = await sod.getRuntime();
  const result = sod.assessRoles(rt, additions);
  const buf = sod.buildRoleCheckExcel(result, req.user.username);
  const slug = result.adds.map((x) => x.role).join('_vs_').replace(/[^\w.-]+/g, '_').slice(0, 60) || 'roles';
  sendExcel(res, buf, `SoD_Role_Check_${slug}_${new Date().toISOString().slice(0, 10)}.xlsx`);
}));

// ================================================================ Assignment Log (Immutable Audit Trail)
function mapLedgerRow(r) {
  return {
    id: r.id,
    at: r.saved_at,
    by: r.saved_by,
    key: r.person_key,
    name: r.person_name,
    ids: Array.isArray(r.person_ids_json) ? r.person_ids_json : [],
    emails: Array.isArray(r.person_emails_json) ? r.person_emails_json : [],
    designation: r.designation || '',
    department: r.department || '',
    items: Array.isArray(r.items_json) ? r.items_json : [],
    newConflicts: Array.isArray(r.new_conflicts_json) ? r.new_conflicts_json : [],
    decision: r.decision,
    approver: r.approver,
    note: r.note || '',
    revokedAt: r.revoked_at || null,
    revokedBy: r.revoked_by || '',
    revokeNote: r.revoke_note || '',
  };
}

app.get('/api/assignments', auth.requireAuth, asyncRoute(async (req, res) => {
  const { rows } = await db.query(`SELECT * FROM assignment_ledger ORDER BY saved_at DESC, id DESC`);
  res.json({ entries: rows.map(mapLedgerRow) });
}));

app.post('/api/assignments', auth.requireAuth, asyncRoute(async (req, res) => {
  const personKey = String((req.body && req.body.personKey) || '');
  const additions = Array.isArray(req.body && req.body.additions)
    ? req.body.additions.filter((x) => x && x.app && x.role).map((x) => ({ app: String(x.app), role: String(x.role) }))
    : [];
  const reqDecision = String((req.body && req.body.decision) || 'auto');
  const note = String((req.body && req.body.note) || '').trim();
  if (!personKey || !additions.length) {
    return res.status(400).json({ error: 'Select a user and at least one role to assign.' });
  }
  // Always re-run SoD assessment server-side (never trust client-submitted conflict claims)
  const rt = await sod.getRuntime();
  const assessment = await sod.assessUserAssignment(rt, personKey, additions);
  if (!assessment) return res.status(404).json({ error: 'User not found.' });

  const hasConflict = assessment.newRiskIds.length > 0;
  let finalDecision = 'no-conflict';
  if (hasConflict) {
    if (!['approved', 'mitigated', 'rejected'].includes(reqDecision)) {
      return res.status(400).json({ error: 'Conflicts were detected. Choose Approved, Approved with Mitigating Control, or Rejected.' });
    }
    if (['approved', 'mitigated'].includes(reqDecision) && !note) {
      return res.status(400).json({ error: 'Mitigating control / remarks are required to approve a conflicting role.' });
    }
    finalDecision = reqDecision;
  }

  // Approver is strictly enforced server-side to the authenticated user
  const actor = req.user.username;
  const p = assessment.person;
  const { rows } = await db.query(
    `INSERT INTO assignment_ledger
      (saved_by, person_key, person_name, person_ids_json, person_emails_json, designation, department, items_json, new_conflicts_json, decision, approver, note)
     VALUES ($1,$2,$3,$4::jsonb,$5::jsonb,$6,$7,$8::jsonb,$9::jsonb,$10,$11,$12)
     RETURNING *`,
    [
      actor, p.key, p.name,
      JSON.stringify((p.ids || []).slice(0, 4)),
      JSON.stringify((p.emails || []).slice(0, 2)),
      (p.designations || []).join(', '),
      (p.departments || []).join(', '),
      JSON.stringify(additions),
      JSON.stringify(assessment.newRiskIds || []),
      finalDecision,
      actor,
      finalDecision === 'no-conflict' ? '' : note,
    ]
  );
  res.status(201).json({ entry: mapLedgerRow(rows[0]) });
}));

app.post('/api/assignments/:id/revoke', auth.requireAuth, asyncRoute(async (req, res) => {
  const id = Number(req.params.id);
  const reason = String((req.body && req.body.reason) || '').trim();
  if (!Number.isInteger(id) || id <= 0) return res.status(400).json({ error: 'Invalid entry ID.' });
  if (!reason) return res.status(400).json({ error: 'A revocation reason is required.' });

  const { rows } = await db.query(
    `UPDATE assignment_ledger
     SET revoked_at = NOW(), revoked_by = $1, revoke_note = $2
     WHERE id = $3 AND revoked_at IS NULL AND decision <> 'rejected'
     RETURNING *`,
    [req.user.username, reason, id]
  );
  if (!rows.length) {
    return res.status(404).json({ error: 'Active access grant not found (it may already be revoked or rejected).' });
  }
  res.json({ entry: mapLedgerRow(rows[0]) });
}));

app.get('/api/assignments/export', auth.requireAuth, asyncRoute(async (req, res) => {
  const { rows } = await db.query(`SELECT * FROM assignment_ledger ORDER BY saved_at ASC, id ASC`);
  const buf = sod.buildLedgerExcel(rows.map(mapLedgerRow));
  sendExcel(res, buf, `SoD_Assignment_Log_${new Date().toISOString().slice(0, 10)}.xlsx`);
}));

// ================================================================ Admin Endpoints
async function insertAdminLog(client, { batchId, kind, fileName, summary, detail, superseded, by }) {
  await client.query(
    `INSERT INTO admin_activity_log (batch_id, kind, file_name, summary, detail_json, superseded_json, created_by)
     VALUES ($1,$2,$3,$4,$5::jsonb,$6::jsonb,$7)`,
    [
      batchId || '',
      kind,
      fileName || '',
      summary || '',
      JSON.stringify(detail || []),
      superseded ? JSON.stringify(superseded) : null,
      by || 'system',
    ]
  );
}

app.get('/api/admin/overview', auth.requireAdmin, asyncRoute(async (req, res) => {
  const [rt, accRes, logRes, ledRes] = await Promise.all([
    sod.getRuntime(),
    db.query(
      `SELECT a.id, a.username, a.display_name, a.role, a.is_active, a.created_by, a.created_at, a.last_login_at,
              EXISTS (
                SELECT 1 FROM auth_sessions s
                WHERE s.account_id = a.id
                  AND s.revoked_reason IS NULL
                  AND s.expires_at > NOW()
                  AND s.last_active_at > NOW() - ($1 * INTERVAL '1 minute')
              ) AS has_active_session
       FROM app_accounts a
       ORDER BY a.role ASC, a.username ASC`,
      [auth.IDLE_TIMEOUT_MINUTES]
    ),
    db.query(`SELECT * FROM admin_activity_log ORDER BY created_at DESC, id DESC`),
    db.query(`SELECT * FROM assignment_ledger ORDER BY saved_at DESC, id DESC`),
  ]);

  const fnOptions = rt.model.functions.slice(0, 900).map((f) => ({ id: f.id, app: f.app, name: f.name }));
  const sapScope = rt.model.sap && rt.model.sap.scope ? Array.from(rt.model.sap.scope) : [];

  res.json({
    meta: sod.getMeta(rt),
    builtAt: rt.builtAt,
    regsMeta: rt.regsMeta,
    sapMeta: rt.sapMeta,
    mode: rt.mode,
    settings: rt.settings,
    recSettings: rt.recSettings,
    accessDetails: rt.accessDetails,
    sapCategories: sod.E.SAP_CATEGORIES,
    sapScope,
    fnOptions,
    accounts: accRes.rows.map((a) => ({
      id: a.id, username: a.username, displayName: a.display_name,
      role: a.role, isActive: a.is_active, createdBy: a.created_by,
      createdAt: a.created_at, lastLoginAt: a.last_login_at,
      hasActiveSession: !!a.has_active_session,
    })),
    roleOverlayDefs: rt.roleOverlay,
    addedUsers: rt.extraUsers,
    userWarnings: rt.userWarnings,
    customFunctions: rt.customFunctions,
    customRisks: rt.customRisks,
    suggestedRules: sod.getSuggestedRules(rt),
    activityLog: logRes.rows.map((l) => ({
      id: l.id, batch: l.batch_id, kind: l.kind, file: l.file_name,
      summary: l.summary, detail: Array.isArray(l.detail_json) ? l.detail_json : [],
      by: l.created_by, at: l.created_at,
      removedAt: l.reverted_at, removedBy: l.reverted_by,
    })),
    ledger: ledRes.rows.map(mapLedgerRow),
  });
}));

// ---- Admin: Manage Login Accounts (Viewers & Admins)
app.post('/api/admin/accounts', auth.requireAdmin, asyncRoute(async (req, res) => {
  const username = lc(req.body && req.body.username);
  const displayName = String((req.body && req.body.displayName) || '').trim() || username;
  const role = lc(req.body && req.body.role);
  const password = String((req.body && req.body.password) || '');

  if (!/^[a-z0-9._-]{3,40}$/.test(username)) {
    return res.status(400).json({ error: 'Username must be 3–40 characters (letters, numbers, dot, underscore, hyphen).' });
  }
  if (!['admin', 'viewer'].includes(role)) {
    return res.status(400).json({ error: 'Role must be Viewer or Admin.' });
  }
  if (password.length < 8) {
    return res.status(400).json({ error: 'Password must be at least 8 characters.' });
  }
  const hash = auth.hashPassword(password);
  try {
    const created = await db.withTransaction(async (client) => {
      const { rows } = await client.query(
        `INSERT INTO app_accounts (username, display_name, role, password_hash, is_active, created_by)
         VALUES ($1,$2,$3,$4,TRUE,$5)
         RETURNING id, username, display_name, role, is_active, created_by, created_at`,
        [username, displayName, role, hash, req.user.username]
      );
      await insertAdminLog(client, {
        kind: 'account',
        fileName: 'Admin UI',
        summary: `Created ${role} login account: ${username}`,
        detail: [`NEW ${role} account: ${username} (${displayName})`],
        by: req.user.username,
      });
      return rows[0];
    });
    res.status(201).json({ account: created });
  } catch (err) {
    if (err.code === '23505') return res.status(409).json({ error: `Username "${username}" already exists.` });
    throw err;
  }
}));

app.patch('/api/admin/accounts/:id/status', auth.requireAdmin, asyncRoute(async (req, res) => {
  const id = Number(req.params.id);
  const isActive = !!(req.body && req.body.isActive);
  if (!Number.isInteger(id) || id <= 0) return res.status(400).json({ error: 'Invalid account ID.' });
  if (id === req.user.id && !isActive) {
    return res.status(400).json({ error: 'You cannot disable your own currently signed-in account.' });
  }

  const updated = await db.withTransaction(async (client) => {
    const curRes = await client.query(`SELECT id, username, role, is_active FROM app_accounts WHERE id = $1`, [id]);
    if (!curRes.rows.length) return null;
    const target = curRes.rows[0];
    if (!isActive && target.role === 'admin') {
      const cntRes = await client.query(`SELECT COUNT(*)::int AS cnt FROM app_accounts WHERE role = 'admin' AND is_active = TRUE AND id <> $1`, [id]);
      if (cntRes.rows[0].cnt < 1) {
        const err = new Error('At least one active Admin account must remain.');
        err.status = 400;
        throw err;
      }
    }
    const { rows } = await client.query(
      `UPDATE app_accounts SET is_active = $1 WHERE id = $2 RETURNING id, username, display_name, role, is_active`,
      [isActive, id]
    );
    if (!isActive) await auth.revokeAccountSessions(id, client, 'disabled');
    await insertAdminLog(client, {
      kind: 'account',
      fileName: 'Admin UI',
      summary: `${isActive ? 'Enabled' : 'Disabled'} ${target.role} account: ${target.username}`,
      detail: [`${isActive ? 'ENABLED' : 'DISABLED'} account: ${target.username} (${target.role})`],
      by: req.user.username,
    });
    return rows[0];
  });
  if (!updated) return res.status(404).json({ error: 'Account not found.' });
  res.json({ account: updated });
}));

app.patch('/api/admin/accounts/:id/password', auth.requireAdmin, asyncRoute(async (req, res) => {
  const id = Number(req.params.id);
  const password = String((req.body && req.body.password) || '');
  if (!Number.isInteger(id) || id <= 0) return res.status(400).json({ error: 'Invalid account ID.' });
  if (password.length < 8) return res.status(400).json({ error: 'New password must be at least 8 characters.' });

  const hash = auth.hashPassword(password);
  const updated = await db.withTransaction(async (client) => {
    const { rows } = await client.query(
      `UPDATE app_accounts SET password_hash = $1 WHERE id = $2 RETURNING id, username, role`,
      [hash, id]
    );
    if (!rows.length) return null;
    if (id !== req.user.id) await auth.revokeAccountSessions(id, client, 'disabled');
    await insertAdminLog(client, {
      kind: 'account',
      fileName: 'Admin UI',
      summary: `Reset password for ${rows[0].role} account: ${rows[0].username}`,
      detail: [`PASSWORD RESET: ${rows[0].username} (${rows[0].role})`],
      by: req.user.username,
    });
    return rows[0];
  });
  if (!updated) return res.status(404).json({ error: 'Account not found.' });
  res.json({ ok: true, account: updated });
}));


app.post('/api/admin/accounts/:id/end-session', auth.requireAdmin, asyncRoute(async (req, res) => {
  const id = Number(req.params.id);
  if (!Number.isInteger(id) || id <= 0) return res.status(400).json({ error: 'Invalid account ID.' });
  if (id === req.user.id) {
    return res.status(400).json({ error: 'Use Sign out in the top bar to end your own session.' });
  }
  const target = await db.withTransaction(async (client) => {
    const { rows } = await client.query(`SELECT id, username, role FROM app_accounts WHERE id = $1`, [id]);
    if (!rows.length) return null;
    await auth.revokeAccountSessions(id, client, 'forced');
    await insertAdminLog(client, {
      kind: 'account',
      fileName: 'Admin UI',
      summary: `Ended active session for ${rows[0].role} account: ${rows[0].username}`,
      detail: [`SESSION ENDED: ${rows[0].username} (${rows[0].role})`],
      by: req.user.username,
    });
    return rows[0];
  });
  if (!target) return res.status(404).json({ error: 'Account not found.' });
  res.json({ ok: true, account: target });
}));

// ---- Admin: Upload Roles & Functions
app.post('/api/admin/roles/preview', auth.requireAdmin, upload.array('files', 10), asyncRoute(async (req, res) => {
  if (!req.files || !req.files.length) return res.status(400).json({ error: 'Upload at least one Excel or CSV file.' });
  const rt = await sod.getRuntime();
  const defaultApp = String((req.body && req.body.defaultApp) || '').trim();
  const preview = sod.previewRoleImport(rt, req.files, defaultApp);
  res.json(preview);
}));

app.post('/api/admin/roles/apply', auth.requireAdmin, asyncRoute(async (req, res) => {
  const entries = Array.isArray(req.body && req.body.entries) ? req.body.entries : [];
  const rulesNew = Array.isArray(req.body && req.body.rules) ? req.body.rules : [];
  const fileName = String((req.body && req.body.file) || 'Uploaded file');

  const fresh = sod.E.overlayFromDiff(entries, fileName);
  if (!fresh.length && !rulesNew.length) {
    return res.status(400).json({ error: 'Nothing to apply – every role is skipped or already identical.' });
  }
  const batchId = newBatchId();
  const detail = entries
    .filter((e) => e.action !== 'skip' && (e.action === 'replace' || (e.added && e.added.length)))
    .map((e) => `${e.status === 'new' ? 'NEW role' : e.action === 'replace' ? 'REPLACED role' : 'UPDATED role'}: ${e.app} › ${e.role} – ${e.action === 'replace' ? `now exactly ${(e.incoming || []).length} function(s)` : `+${(e.added || []).length} function(s): ${(e.added || []).join(', ')}`}${e.newApp ? ' (new application)' : ''}`)
    .concat(rulesNew.map((x) => `NEW rule: ${x.riskId} (${x.level}) – ${x.desc}`));

  const nNew = entries.filter((e) => e.action !== 'skip' && e.status === 'new').length;
  const nUpd = entries.filter((e) => e.action !== 'skip' && e.status !== 'new' && (e.action === 'replace' || (e.added && e.added.length))).length;
  const summary = [
    nNew && plural(nNew, 'new role'),
    nUpd && `${plural(nUpd, 'role')} updated`,
    rulesNew.length && `${plural(rulesNew.length, 'conflict rule')} added`,
  ].filter(Boolean).join(', ') || 'Imported';

  await db.withTransaction(async (client) => {
    const replacedKeys = new Set(fresh.filter((x) => x.mode === 'replace').map((x) => x.app + '|' + lc(x.role)));
    let superseded = [];
    if (replacedKeys.size) {
      const existingDefs = await client.query(`SELECT * FROM role_overlay_defs`);
      const toRemove = existingDefs.rows.filter((r) => replacedKeys.has(r.app + '|' + lc(r.role_name)));
      superseded = toRemove.map((r) => ({
        app: r.app, role: r.role_name, mode: r.mode, fns: r.fns_json, file: r.file_name, batch: r.batch_id, by: r.created_by,
      }));
      if (toRemove.length) {
        await client.query(`DELETE FROM role_overlay_defs WHERE id = ANY($1::int[])`, [toRemove.map((r) => r.id)]);
      }
    }
    for (const d of fresh) {
      await client.query(
        `INSERT INTO role_overlay_defs (app, role_name, mode, fns_json, file_name, batch_id, created_by)
         VALUES ($1,$2,$3,$4::jsonb,$5,$6,$7)`,
        [d.app, d.role, d.mode, JSON.stringify(d.fns || []), fileName, batchId, req.user.username]
      );
    }
    for (const r of rulesNew) {
      await client.query(
        `INSERT INTO custom_risks (kind, risk_id, description, risk_level, app, sides_json, source_kind, file_name, batch_id, created_by)
         VALUES ('intra',$1,$2,$3,$4,$5::jsonb,'overlay',$6,$7,$8)`,
        [String(r.riskId || '').toUpperCase(), r.desc || '', r.level || 'Medium', r.app || '', JSON.stringify(r.sides || []), fileName, batchId, req.user.username]
      );
    }
    await insertAdminLog(client, {
      batchId, kind: 'roles', fileName, summary, detail,
      superseded: superseded.length ? superseded : null,
      by: req.user.username,
    });
    await db.bumpVersion(client, req.user.username);
  });

  sod.invalidateCache();
  await sod.getRuntime(true);
  res.json({ ok: true, rolesCount: fresh.length, rulesCount: rulesNew.length });
}));

app.post('/api/admin/roles/suggestions/apply', auth.requireAdmin, asyncRoute(async (req, res) => {
  const picks = Array.isArray(req.body && req.body.rules) ? req.body.rules : [];
  if (!picks.length) return res.status(400).json({ error: 'Select at least one suggested rule.' });
  const batchId = newBatchId();
  await db.withTransaction(async (client) => {
    for (const x of picks) {
      await client.query(
        `INSERT INTO custom_risks (kind, risk_id, description, risk_level, app, sides_json, source_kind, file_name, batch_id, created_by)
         VALUES ('intra',$1,$2,$3,$4,$5::jsonb,'overlay','Suggested rules',$6,$7)`,
        [String(x.riskId || '').toUpperCase(), x.desc || '', x.level || 'Medium', x.app || '', JSON.stringify(x.sides || []), batchId, req.user.username]
      );
    }
    await insertAdminLog(client, {
      batchId, kind: 'rules', fileName: 'Suggested rules',
      summary: `${plural(picks.length, 'conflict rule')} accepted from suggestions`,
      detail: picks.map((x) => `NEW rule: ${x.riskId} (${x.level}) – ${x.desc}`),
      by: req.user.username,
    });
    await db.bumpVersion(client, req.user.username);
  });
  sod.invalidateCache();
  await sod.getRuntime(true);
  res.json({ ok: true, count: picks.length });
}));

app.delete('/api/admin/roles', auth.requireAdmin, asyncRoute(async (req, res) => {
  await db.withTransaction(async (client) => {
    const dCnt = (await client.query(`SELECT COUNT(*)::int AS cnt FROM role_overlay_defs`)).rows[0].cnt;
    const rCnt = (await client.query(`SELECT COUNT(*)::int AS cnt FROM custom_risks WHERE source_kind = 'overlay'`)).rows[0].cnt;
    await client.query(`DELETE FROM role_overlay_defs`);
    await client.query(`DELETE FROM custom_risks WHERE source_kind = 'overlay'`);
    await insertAdminLog(client, {
      kind: 'removed',
      summary: `Removed all imported roles (${dCnt}) and imported rules (${rCnt})`,
      by: req.user.username,
    });
    await db.bumpVersion(client, req.user.username);
  });
  sod.invalidateCache();
  await sod.getRuntime(true);
  res.json({ ok: true });
}));

// ---- Admin: Add Users (Employees)
app.post('/api/admin/users', auth.requireAdmin, asyncRoute(async (req, res) => {
  const b = req.body || {};
  const u = {
    userId: String(b.userId || '').trim(),
    name: String(b.name || '').trim(),
    email: String(b.email || '').trim(),
    designation: String(b.designation || '').trim(),
    department: String(b.department || '').trim(),
    app: String(b.app || '').trim(),
    role: String(b.role || '').trim(),
  };
  if (!u.userId || !u.name || !u.app) {
    return res.status(400).json({ error: 'Enter at least User ID, Name, and Application.' });
  }
  const rt = await sod.getRuntime();
  const exists = rt.people.some((p) => p.accounts.some((a) => a.app === u.app && lc(a.userId) === lc(u.userId)));
  if (exists && !u.role) {
    return res.status(400).json({ error: `${u.userId} already exists in ${u.app}. Pick a role to add to them, or search for them on the Viewer page.` });
  }
  const batchId = newBatchId();
  await db.withTransaction(async (client) => {
    await client.query(
      `INSERT INTO added_users (user_id, name, email, designation, department, app, role_name, file_name, batch_id, created_by)
       VALUES ($1,$2,$3,$4,$5,$6,$7,'Entered by hand',$8,$9)`,
      [u.userId, u.name, u.email, u.designation, u.department, u.app, u.role, batchId, req.user.username]
    );
    await insertAdminLog(client, {
      batchId, kind: 'users', fileName: 'Entered by hand',
      summary: '1 user added',
      detail: [`${u.name} (${u.userId}) › ${u.app}${u.role ? ' › ' + u.role : ''}`],
      by: req.user.username,
    });
    await db.bumpVersion(client, req.user.username);
  });
  sod.invalidateCache();
  await sod.getRuntime(true);
  res.status(201).json({ ok: true });
}));

app.post('/api/admin/users/upload', auth.requireAdmin, upload.array('files', 10), asyncRoute(async (req, res) => {
  if (!req.files || !req.files.length) return res.status(400).json({ error: 'Upload an Excel or CSV file.' });
  const { list, warns } = sod.parseUsersUpload(req.files);
  if (!list.length) {
    return res.status(400).json({ error: warns[0] || 'No users found. File needs at least "User ID" and "Application" columns.' });
  }
  const batchId = newBatchId();
  const fileNames = req.files.map((f) => f.originalname).join(', ');
  let added = 0;
  await db.withTransaction(async (client) => {
    const existing = await client.query(`SELECT user_id, app, role_name FROM added_users`);
    const seen = new Set(existing.rows.map((r) => `${lc(r.user_id)}|${lc(r.app)}|${lc(r.role_name)}`));
    for (const u of list) {
      const k = `${lc(u.userId)}|${lc(u.app)}|${lc(u.role)}`;
      if (seen.has(k)) continue;
      seen.add(k);
      await client.query(
        `INSERT INTO added_users (user_id, name, email, designation, department, app, role_name, file_name, batch_id, created_by)
         VALUES ($1,$2,$3,$4,$5,$6,$7,$8,$9,$10)`,
        [u.userId, u.name, u.email, u.designation, u.department, u.app, u.role, fileNames, batchId, req.user.username]
      );
      added++;
    }
    if (added > 0) {
      await insertAdminLog(client, {
        batchId, kind: 'users', fileName: fileNames,
        summary: `${plural(added, 'user row')} added`,
        detail: list.slice(0, 300).map((u) => `${u.name || u.userId} (${u.userId}) › ${u.app}${u.role ? ' › ' + u.role : ''}`),
        by: req.user.username,
      });
      await db.bumpVersion(client, req.user.username);
    }
  });
  sod.invalidateCache();
  await sod.getRuntime(true);
  res.json({ ok: true, added, skipped: list.length - added });
}));

app.delete('/api/admin/users/:id', auth.requireAdmin, asyncRoute(async (req, res) => {
  const id = Number(req.params.id);
  if (!Number.isInteger(id) || id <= 0) return res.status(400).json({ error: 'Invalid user row ID.' });
  await db.withTransaction(async (client) => {
    const { rows } = await client.query(`DELETE FROM added_users WHERE id = $1 RETURNING *`, [id]);
    if (!rows.length) return;
    const u = rows[0];
    await insertAdminLog(client, {
      kind: 'removed', fileName: u.file_name || '',
      summary: 'Removed one added user',
      detail: [`${u.name || u.user_id} (${u.user_id}) › ${u.app}${u.role_name ? ' › ' + u.role_name : ''}`],
      by: req.user.username,
    });
    await db.bumpVersion(client, req.user.username);
  });
  sod.invalidateCache();
  await sod.getRuntime(true);
  res.json({ ok: true });
}));

app.delete('/api/admin/users', auth.requireAdmin, asyncRoute(async (req, res) => {
  await db.withTransaction(async (client) => {
    const cnt = (await client.query(`SELECT COUNT(*)::int AS cnt FROM added_users`)).rows[0].cnt;
    await client.query(`DELETE FROM added_users`);
    await insertAdminLog(client, { kind: 'removed', summary: `Removed all ${cnt} added user rows`, by: req.user.username });
    await db.bumpVersion(client, req.user.username);
  });
  sod.invalidateCache();
  await sod.getRuntime(true);
  res.json({ ok: true });
}));

// ---- Admin: Activity Log Row Removal & Batch Revert
app.delete('/api/admin/activity/row/:kind/:id', auth.requireAdmin, asyncRoute(async (req, res) => {
  const kind = req.params.kind;
  const id = Number(req.params.id);
  if (!Number.isInteger(id) || id <= 0) return res.status(400).json({ error: 'Invalid row ID.' });

  await db.withTransaction(async (client) => {
    let label = '', file = '', batch = '';
    if (kind === 'def') {
      const { rows } = await client.query(`DELETE FROM role_overlay_defs WHERE id = $1 RETURNING *`, [id]);
      if (!rows.length) return;
      const x = rows[0];
      label = `${x.app} › ${x.role_name} (${(x.fns_json || []).length} function(s))`;
      file = x.file_name; batch = x.batch_id;
    } else if (kind === 'risk') {
      const { rows } = await client.query(`DELETE FROM custom_risks WHERE id = $1 RETURNING *`, [id]);
      if (!rows.length) return;
      const x = rows[0];
      label = `${x.risk_id} – ${x.description}`;
      file = x.file_name; batch = x.batch_id;
    } else if (kind === 'user') {
      const { rows } = await client.query(`DELETE FROM added_users WHERE id = $1 RETURNING *`, [id]);
      if (!rows.length) return;
      const x = rows[0];
      label = `${x.name || x.user_id} (${x.user_id}) › ${x.app}`;
      file = x.file_name; batch = x.batch_id;
    } else {
      const err = new Error('Unknown row kind.'); err.status = 400; throw err;
    }
    await insertAdminLog(client, { kind: 'removed', fileName: file, summary: `Removed one row: ${label}`, by: req.user.username });
    if (batch) {
      const remD = (await client.query(`SELECT COUNT(*)::int AS cnt FROM role_overlay_defs WHERE batch_id = $1`, [batch])).rows[0].cnt;
      const remR = (await client.query(`SELECT COUNT(*)::int AS cnt FROM custom_risks WHERE batch_id = $1`, [batch])).rows[0].cnt;
      const remU = (await client.query(`SELECT COUNT(*)::int AS cnt FROM added_users WHERE batch_id = $1`, [batch])).rows[0].cnt;
      if (remD + remR + remU === 0) {
        await client.query(`UPDATE admin_activity_log SET reverted_at = NOW(), reverted_by = $1 WHERE batch_id = $2 AND kind <> 'removed' AND reverted_at IS NULL`, [req.user.username, batch]);
      }
    }
    await db.bumpVersion(client, req.user.username);
  });
  sod.invalidateCache();
  await sod.getRuntime(true);
  res.json({ ok: true });
}));

app.post('/api/admin/activity/:logId/revert', auth.requireAdmin, asyncRoute(async (req, res) => {
  const logId = Number(req.params.logId);
  if (!Number.isInteger(logId) || logId <= 0) return res.status(400).json({ error: 'Invalid log ID.' });

  await db.withTransaction(async (client) => {
    const { rows } = await client.query(`SELECT * FROM admin_activity_log WHERE id = $1`, [logId]);
    if (!rows.length || !rows[0].batch_id || rows[0].reverted_at) return;
    const e = rows[0], batch = e.batch_id;
    const nd = (await client.query(`DELETE FROM role_overlay_defs WHERE batch_id = $1`, [batch])).rowCount;
    const nr = (await client.query(`DELETE FROM custom_risks WHERE batch_id = $1`, [batch])).rowCount;
    const nu = (await client.query(`DELETE FROM added_users WHERE batch_id = $1`, [batch])).rowCount;
    let restored = 0;
    if (Array.isArray(e.superseded_json) && e.superseded_json.length) {
      const curDefs = await client.query(`SELECT app, role_name FROM role_overlay_defs`);
      const curKeys = new Set(curDefs.rows.map((x) => x.app + '|' + lc(x.role_name)));
      for (const s of e.superseded_json) {
        if (curKeys.has(s.app + '|' + lc(s.role))) continue;
        await client.query(
          `INSERT INTO role_overlay_defs (app, role_name, mode, fns_json, file_name, batch_id, created_by)
           VALUES ($1,$2,$3,$4::jsonb,$5,$6,$7)`,
          [s.app, s.role, s.mode || 'append', JSON.stringify(s.fns || []), s.file || '', s.batch || '', s.by || req.user.username]
        );
        restored++;
      }
    }
    await client.query(`UPDATE admin_activity_log SET reverted_at = NOW(), reverted_by = $1, superseded_json = NULL WHERE id = $2`, [req.user.username, logId]);
    const what = [nd && plural(nd, 'imported role entry', 'imported role entries'), nr && plural(nr, 'conflict rule'), nu && plural(nu, 'added user row')].filter(Boolean).join(', ') || 'nothing still in use';
    await insertAdminLog(client, {
      kind: 'removed', fileName: e.file_name || '',
      summary: `Reverted upload “${e.file_name || e.summary}” (${what}${restored ? `; ${plural(restored, 'earlier role entry', 'earlier role entries')} restored` : ''})`,
      by: req.user.username,
    });
    await db.bumpVersion(client, req.user.username);
  });
  sod.invalidateCache();
  await sod.getRuntime(true);
  res.json({ ok: true });
}));

// ---- Admin: Custom Risks & Custom Functions
app.post('/api/admin/custom-risks', auth.requireAdmin, asyncRoute(async (req, res) => {
  const b = req.body || {};
  const kind = b.kind === 'inter' ? 'inter' : 'intra';
  const riskId = String(b.riskId || '').trim().toUpperCase();
  const level = String(b.level || 'Medium').trim();
  const desc = String(b.desc || '').trim();
  const s1 = sod.E.splitIds(b.side1 || '');
  if (!riskId) return res.status(400).json({ error: 'Enter a Risk ID (e.g. CUST001).' });
  if (!s1.length) return res.status(400).json({ error: 'Enter at least one valid Function ID in Side 1.' });

  let sides = [], fnIds = [], sapFunction = '', tcodes = [];
  if (kind === 'intra') {
    const s2 = sod.E.splitIds(b.side2 || '');
    if (!s2.length) return res.status(400).json({ error: 'Enter at least one valid Function ID in Side 2.' });
    sides = [s1, s2];
  } else {
    fnIds = s1;
    sapFunction = String(b.sapFunction || '').trim();
    tcodes = sod.E.parseCustomTcodes(b.tcodes || '');
    if (!tcodes.length) return res.status(400).json({ error: 'Enter at least one SAP T-code (e.g. ME21N, ME22N).' });
  }

  await db.withTransaction(async (client) => {
    await client.query(`DELETE FROM custom_risks WHERE source_kind = 'custom' AND kind = $1 AND risk_id = $2`, [kind, riskId]);
    await client.query(
      `INSERT INTO custom_risks (kind, risk_id, description, risk_level, sides_json, fn_ids_json, sap_function, tcodes_json, source_kind, created_by)
       VALUES ($1,$2,$3,$4,$5::jsonb,$6::jsonb,$7,$8::jsonb,'custom',$9)`,
      [kind, riskId, desc || `${riskId} (Custom risk)`, level, JSON.stringify(sides), JSON.stringify(fnIds), sapFunction, JSON.stringify(tcodes), req.user.username]
    );
    await insertAdminLog(client, {
      kind: 'rules', fileName: 'Custom risk form',
      summary: `Saved custom ${kind === 'inter' ? 'Inter-SAP' : 'Intra / Cross-app'} risk ${riskId}`,
      detail: [`CUSTOM RISK: ${riskId} (${level}) – ${desc}`],
      by: req.user.username,
    });
    await db.bumpVersion(client, req.user.username);
  });
  sod.invalidateCache();
  const rt = await sod.getRuntime(true);
  const existingIds = new Set(rt.model.functions.map((f) => f.id));
  const usedFns = kind === 'inter' ? fnIds : sides.flat();
  const firstMissing = usedFns.find((f) => !existingIds.has(f)) || null;
  res.status(201).json({ ok: true, riskId, firstMissing });
}));

app.post('/api/admin/custom-risks/upload', auth.requireAdmin, upload.array('files', 5), asyncRoute(async (req, res) => {
  if (!req.files || !req.files.length) return res.status(400).json({ error: 'Upload an Excel or CSV file.' });
  const { risks, functions, warnings } = sod.parseCustomRisksUpload(req.files);
  if (!risks.length && !functions.length) {
    return res.status(400).json({ error: warnings[0] || 'No valid risk or function rows found in the uploaded file.', warnings });
  }
  const fileNames = req.files.map((f) => f.originalname).join(', ');
  await db.withTransaction(async (client) => {
    for (const f of functions) {
      const fid = String(f.id || '').trim().toUpperCase();
      if (!fid) continue;
      await client.query(
        `INSERT INTO custom_functions (fn_id, app, name, module, given_to, created_by)
         VALUES ($1,$2,$3,$4,$5,$6)
         ON CONFLICT (fn_id) DO UPDATE SET app = EXCLUDED.app, name = EXCLUDED.name, module = EXCLUDED.module, given_to = EXCLUDED.given_to`,
        [fid, String(f.app || '').trim(), String(f.name || '').trim() || fid, String(f.module || '').trim(), String(f.givenTo || '').trim(), req.user.username]
      );
    }
    for (const r of risks) {
      await client.query(`DELETE FROM custom_risks WHERE source_kind = 'custom' AND kind = $1 AND risk_id = $2`, [r.kind, r.riskId]);
      await client.query(
        `INSERT INTO custom_risks (kind, risk_id, description, risk_level, sides_json, fn_ids_json, sap_function, tcodes_json, source_kind, file_name, created_by)
         VALUES ($1,$2,$3,$4,$5::jsonb,$6::jsonb,$7,$8::jsonb,'custom',$9,$10)`,
        [r.kind, r.riskId, r.desc || '', r.level || 'Medium', JSON.stringify(r.sides || []), JSON.stringify(r.fnIds || []), r.sapFunction || '', JSON.stringify(r.tcodes || []), fileNames, req.user.username]
      );
    }
    await insertAdminLog(client, {
      kind: 'rules', fileName: fileNames,
      summary: `Uploaded ${[risks.length && plural(risks.length, 'custom risk'), functions.length && plural(functions.length, 'custom function')].filter(Boolean).join(' & ')}`,
      by: req.user.username,
    });
    await db.bumpVersion(client, req.user.username);
  });
  sod.invalidateCache();
  await sod.getRuntime(true);
  res.json({ ok: true, addedRisks: risks.length, addedFunctions: functions.length, warnings });
}));

app.delete('/api/admin/custom-risks/:id', auth.requireAdmin, asyncRoute(async (req, res) => {
  const id = Number(req.params.id);
  if (!Number.isInteger(id) || id <= 0) return res.status(400).json({ error: 'Invalid risk ID.' });
  await db.withTransaction(async (client) => {
    const { rows } = await client.query(`DELETE FROM custom_risks WHERE id = $1 RETURNING risk_id`, [id]);
    if (rows.length) {
      await insertAdminLog(client, { kind: 'removed', summary: `Removed custom risk ${rows[0].risk_id}`, by: req.user.username });
      await db.bumpVersion(client, req.user.username);
    }
  });
  sod.invalidateCache();
  await sod.getRuntime(true);
  res.json({ ok: true });
}));

app.delete('/api/admin/custom-risks', auth.requireAdmin, asyncRoute(async (req, res) => {
  await db.withTransaction(async (client) => {
    await client.query(`DELETE FROM custom_risks WHERE source_kind = 'custom'`);
    await client.query(`DELETE FROM custom_functions`);
    await insertAdminLog(client, { kind: 'removed', summary: 'Cleared all custom risks and custom functions', by: req.user.username });
    await db.bumpVersion(client, req.user.username);
  });
  sod.invalidateCache();
  await sod.getRuntime(true);
  res.json({ ok: true });
}));

app.post('/api/admin/custom-functions', auth.requireAdmin, asyncRoute(async (req, res) => {
  const b = req.body || {};
  const fnId = String(b.id || '').trim().toUpperCase();
  const appName = String(b.app || '').trim() || 'Custom';
  const name = String(b.name || '').trim() || fnId;
  const givenTo = String(b.givenTo || '').trim();
  const mod = String(b.module || '').trim();
  if (!fnId) return res.status(400).json({ error: 'Enter a Function ID (e.g. SAUF999).' });
  if (!givenTo && !mod) return res.status(400).json({ error: 'Enter at least one role (or module for TEG).' });

  await db.withTransaction(async (client) => {
    await client.query(
      `INSERT INTO custom_functions (fn_id, app, name, module, given_to, created_by)
       VALUES ($1,$2,$3,$4,$5,$6)
       ON CONFLICT (fn_id) DO UPDATE SET app = EXCLUDED.app, name = EXCLUDED.name, module = EXCLUDED.module, given_to = EXCLUDED.given_to`,
      [fnId, appName, name, mod, givenTo, req.user.username]
    );
    await insertAdminLog(client, { kind: 'rules', fileName: 'Custom function form', summary: `Saved custom function ${fnId} (${appName})`, by: req.user.username });
    await db.bumpVersion(client, req.user.username);
  });
  sod.invalidateCache();
  await sod.getRuntime(true);
  res.status(201).json({ ok: true });
}));

app.delete('/api/admin/custom-functions/:id', auth.requireAdmin, asyncRoute(async (req, res) => {
  const id = Number(req.params.id);
  if (!Number.isInteger(id) || id <= 0) return res.status(400).json({ error: 'Invalid function ID.' });
  await db.withTransaction(async (client) => {
    const { rows } = await client.query(`DELETE FROM custom_functions WHERE id = $1 RETURNING fn_id`, [id]);
    if (rows.length) {
      await insertAdminLog(client, { kind: 'removed', summary: `Removed custom function ${rows[0].fn_id}`, by: req.user.username });
      await db.bumpVersion(client, req.user.username);
    }
  });
  sod.invalidateCache();
  await sod.getRuntime(true);
  res.json({ ok: true });
}));

// ---- Admin: Settings & Rules Tuning
app.put('/api/admin/settings', auth.requireAdmin, asyncRoute(async (req, res) => {
  const b = req.body || {};
  const mode = b.mode === 'intra' ? 'intra' : 'inter';
  const settings = {
    nonHolding: Array.isArray(b.nonHolding) ? b.nonHolding : [],
    sapCountCategories: Array.isArray(b.sapCountCategories) ? b.sapCountCategories : sod.E.SAP_CATEGORIES.slice(),
    maxSides: Math.max(1, Math.min(3, Number(b.maxSides) || 1)),
    multiRow: b.multiRow === 'anyTwo' ? 'anyTwo' : 'firstVsRest',
  };
  await db.withTransaction(async (client) => {
    await client.query(
      `UPDATE app_settings SET mode = $1, settings = $2::jsonb, version = version + 1, updated_by = $3, updated_at = NOW() WHERE id = 1`,
      [mode, JSON.stringify(settings), req.user.username]
    );
    await insertAdminLog(client, { kind: 'settings', fileName: 'Admin settings', summary: `Updated rules (${mode === 'inter' ? 'Apps + SAP' : 'Apps only'})`, by: req.user.username });
  });
  sod.invalidateCache();
  await sod.getRuntime(true);
  res.json({ ok: true });
}));

// ---- Admin: Excel Templates & Custom Risks Export
app.get('/api/admin/templates/:kind', auth.requireAdmin, asyncRoute(async (req, res) => {
  const kind = req.params.kind;
  const rt = await sod.getRuntime();
  const { buffer, fileName } = sod.buildTemplateExcel(kind, rt.customRisks.filter((r) => r.sourceKind === 'custom'), rt.customFunctions);
  sendExcel(res, buffer, fileName);
}));

// ================================================================ SPA Routes
const indexFile = path.join(__dirname, 'public', 'index.html');
app.get(['/', '/viewer', '/admin'], (req, res) => {
  res.sendFile(indexFile);
});

// Centralized error handler
app.use((err, req, res, next) => {
  console.error('[ERROR]', err.message);
  const status = err.status || (err.name === 'MulterError' ? 400 : 500);
  if (req.path.startsWith('/api/')) {
    return res.status(status).json({ error: status < 500 ? err.message : 'Server error while processing request.' });
  }
  return res.status(status).send('Internal server error');
});

if (require.main === module) {
  const PORT = Number(process.env.PORT || 3000);
  db.ensureInit()
    .then(() => sod.getRuntime(true))
    .then((rt) => {
      app.listen(PORT, () => {
        console.log(`AWL SoD Analyzer server listening on http://localhost:${PORT}`);
        console.log(`Loaded ${rt.people.length} people (${rt.model.users.length} accounts) · ${rt.model.rules.length + rt.model.inter.length} SoD rules · ${rt.sapTcList.length} SAP T-codes`);
      });
    })
    .catch((err) => {
      console.error('Startup failed:', err.message);
      process.exit(1);
    });
}

module.exports = app;
