'use strict';

const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');
const E = require('./engine');
const db = require('./db');

const SAP_APP = 'SAP';
const SAP_TC_APP = 'SAP T-Code';
const EMPTY_PERSON = {
  key: '__role_check__', name: 'Role Check', status: 'Active',
  ids: [], emails: [], designations: [], departments: [], apps: [], accounts: [], hay: '',
};

const lc = (v) => String(v || '').toLowerCase().trim();
const uniq = (a) => Array.from(new Set(a || []));
const clone = (o) => JSON.parse(JSON.stringify(o));
const isVirtualSapApp = (app) => app === SAP_TC_APP || app === 'SAP Function';
const levelRank = (l) => (/^(high|critical)/i.test(l) ? 0 : /^medium/i.test(l) ? 1 : /^low/i.test(l) ? 2 : 3);
const rolePairKey = (r) => [r.riskId, [r.fn1 || '', r.fn2 || ''].sort().join('::')].join('|');

function levelCounts(rows) {
  const by = new Map();
  (rows || []).forEach((r) => by.set(r.riskId, r.level));
  const lv = [...by.values()];
  return {
    high: lv.filter((l) => /^(high|critical)/i.test(l)).length,
    med: lv.filter((l) => /^medium/i.test(l)).length,
    low: lv.filter((l) => /^low/i.test(l)).length,
  };
}

// ---- Load pre-packed bundle.js once from private server/data/bundle.js
let baseCache = null;
function loadBaseBundle() {
  if (baseCache) return baseCache;
  const bundlePath = path.join(__dirname, 'data', 'bundle.js');
  if (!fs.existsSync(bundlePath)) {
    throw new Error(`Missing data bundle at ${bundlePath}`);
  }
  const raw = fs.readFileSync(bundlePath, 'utf8');
  const eq = raw.indexOf('=');
  if (eq < 0) throw new Error('Invalid bundle.js format.');
  const parsed = JSON.parse(raw.slice(eq + 1).trim().replace(/;\s*$/, ''));
  const unpacked = E.unpackBundle(parsed);
  const regs = unpacked.registers.map((wb) => {
    const rec = E.recommend(wb);
    return { wb, rec, map: clone(rec) };
  });
  baseCache = {
    builtAt: unpacked.builtAt || new Date().toISOString(),
    regs,
    sap: unpacked.sap,
  };
  return baseCache;
}

function cloneSap(baseSap) {
  if (!baseSap) return null;
  const roleT = new Map();
  for (const [k, v] of baseSap.roleT.entries()) {
    roleT.set(k, new Set(v));
  }
  return {
    fileName: baseSap.fileName,
    rows: baseSap.rows,
    roleT,
    scope: baseSap.scope ? new Set(baseSap.scope) : new Set(),
    packed: !!baseSap.packed,
  };
}

function accessDetailsOf(regs) {
  const cnt = {};
  regs.forEach((reg) => {
    const m = reg.map;
    if (!m.functions || m.accessModel === 'moduleFlags') return;
    const gc = m.functions.cols.givenTo.col;
    if (gc < 0) return;
    reg.wb.sheets[m.functions.sheet].rows.forEach((r) => {
      E.parseGivenTo(r[gc]).forEach((e) => {
        if (e.detail && !/users$/.test(e.detail)) cnt[e.detail] = (cnt[e.detail] || 0) + 1;
      });
    });
  });
  return Object.entries(cnt).sort((a, b) => b[1] - a[1]).map(([detail, n]) => ({ detail, n }));
}

function recommendSettings(regs) {
  const s = clone(E.DEFAULT_SETTINGS);
  s.nonHolding = accessDetailsOf(regs)
    .filter((d) => /^(view|view only|default display|display|display only|read only)$/i.test(d.detail))
    .map((d) => d.detail);
  return s;
}

function pruneInactiveDuplicateRoles(model) {
  if (!model || !Array.isArray(model.users)) return;
  const isAct = (u) => u.active === 'Yes' || /^(true|active|1|yes)$/i.test(String(u.status || '').trim());
  const isInact = (u) => u.active === 'No' || /^(false|inactive|0|no)$/i.test(String(u.status || '').trim());
  const hasActive = new Set();
  model.users.forEach((u) => {
    if (isAct(u)) hasActive.add(u.app + '|' + lc(u.userId));
  });
  if (!hasActive.size) return;
  model.users = model.users.filter((u) => !(isInact(u) && hasActive.has(u.app + '|' + lc(u.userId))));
}

function extractTcodeLinePairs(line, cleanScope) {
  const out = [];
  const trimmed = String(line || '').trim();
  if (!trimmed) return out;
  const segs = [];
  let rest = trimmed;
  while (rest) {
    const m = rest.match(/^(.*?\s-\s+[^/]+?)\s*\/\s*(?=[A-Z0-9][A-Z0-9_-]{1,15}\s*-\s+)/i);
    if (m) {
      segs.push(m[1].trim());
      rest = rest.slice(m[0].length).trim();
    } else {
      segs.push(rest);
      break;
    }
  }
  for (const seg of segs) {
    let left = seg, desc = '';
    const mDash = seg.match(/^([A-Z0-9_/\s,-]+?)\s*-\s+(.+)$/i);
    const mPar = !mDash && seg.match(/^([A-Z0-9_/\s,-]+?)\s*\(([^)]+)\)\s*$/i);
    if (mDash) { left = mDash[1]; desc = mDash[2].trim(); }
    else if (mPar) { left = mPar[1]; desc = mPar[2].trim(); }
    let toks = (left.toUpperCase().match(/\b[A-Z0-9][A-Z0-9_-]{1,15}\b/g) || [])
      .map((t) => t.replace(/-+$/, ''))
      .filter((t) => (cleanScope.size ? cleanScope.has(t) : /^[A-Z0-9_-]{2,15}$/.test(t)));
    if (!toks.length) {
      toks = (seg.toUpperCase().match(/\b[A-Z0-9][A-Z0-9_-]{1,15}\b/g) || [])
        .map((t) => t.replace(/-+$/, ''))
        .filter((t) => (cleanScope.size ? cleanScope.has(t) : /^[A-Z0-9_-]{2,15}$/.test(t)));
    }
    toks.forEach((t) => out.push({ code: t, desc }));
  }
  return out;
}

function prepareSapTcodes(regs, sapInput, mode, customRisks) {
  const result = {
    sapTcList: [],
    sapTcMap: new Map(),
    sapTcByEngineKey: new Map(),
    sapTcByCode: new Map(),
    interRulesIndex: [],
  };
  if (!sapInput || !sapInput.roleT || mode !== 'inter') return result;

  const rawScope = sapInput.scope instanceof Set ? [...sapInput.scope] : Array.from(sapInput.scope || []);
  const cleanScope = new Set(rawScope.map((t) => String(t || '').trim().toUpperCase().replace(/-+$/, '')).filter(Boolean));
  const rawVariants = new Map();
  rawScope.forEach((rawT) => {
    const up = String(rawT || '').trim().toUpperCase();
    const clean = up.replace(/-+$/, '');
    if (!clean) return;
    if (!rawVariants.has(clean)) rawVariants.set(clean, new Set([clean]));
    rawVariants.get(clean).add(up);
  });

  const byCode = new Map();
  const upsertTc = (code, desc, sapFnName, appLabel, riskId) => {
    const clean = String(code || '').trim().toUpperCase().replace(/-+$/, '');
    if (!clean) return;
    let rec = byCode.get(clean);
    if (!rec) {
      rec = { code: clean, desc: '', sapFn: '', apps: new Set(), rules: new Set(), rawTcodes: new Set([clean]) };
      byCode.set(clean, rec);
    }
    if (rawVariants.has(clean)) rawVariants.get(clean).forEach((v) => rec.rawTcodes.add(v));
    const cleanDesc = String(desc || '').trim().replace(/\.$/, '');
    const formatted = cleanDesc ? cleanDesc.charAt(0).toUpperCase() + cleanDesc.slice(1) : '';
    if (formatted && (!rec.desc || (formatted.length > 3 && formatted.length < rec.desc.length && rec.desc.length > 52))) {
      rec.desc = formatted;
    }
    if (sapFnName && !rec.sapFn) rec.sapFn = String(sapFnName).trim();
    if (appLabel) rec.apps.add(appLabel);
    if (riskId) rec.rules.add(`${appLabel || 'Custom'}:${riskId}`);
  };

  const indexedRules = [];
  const extractFnIds = (txt) => uniq((String(txt || '').toUpperCase().match(/[A-Z]+(?:-[A-Z0-9]+)+|[A-Z]{2,}\d+/g) || []));

  for (const reg of regs) {
    const gm = reg.map && reg.map.inter;
    if (!gm || !gm.sheet || !reg.wb.sheets[gm.sheet]) continue;
    const sh = reg.wb.sheets[gm.sheet];
    const hdr = sh.header || [];
    const ridIdx = gm.cols && gm.cols.riskId && gm.cols.riskId.col >= 0 ? gm.cols.riskId.col : 0;
    const descIdx = gm.cols && gm.cols.desc && gm.cols.desc.col >= 0 ? gm.cols.desc.col : hdr.findIndex((h) => /^description$/i.test(String(h || '').trim()));
    const lvlIdx = gm.cols && gm.cols.level && gm.cols.level.col >= 0 ? gm.cols.level.col : hdr.findIndex((h) => /risk\s*level/i.test(String(h || '')));
    const afnIdIdx = gm.cols && gm.cols.appFnIds && gm.cols.appFnIds.col >= 0
      ? gm.cols.appFnIds.col
      : hdr.findIndex((h) => /fun(c)?tion\s*id/i.test(String(h || '')) && !/sap/i.test(String(h || '')));
    const afnNmIdx = hdr.findIndex((h) => /fun(c)?tion/i.test(String(h || '')) && !/id/i.test(String(h || '')) && !/sap/i.test(String(h || '')));
    const sfnNmIdx = hdr.findIndex((h) => /^sap\s*fun(c)?tion$/i.test(String(h || '').trim()));
    const fallbackNmIdx = gm.cols && gm.cols.sapFunction && gm.cols.sapFunction.col >= 0 ? gm.cols.sapFunction.col : -1;
    const nmIdx = sfnNmIdx >= 0 ? sfnNmIdx : fallbackNmIdx;
    const tcIdx = gm.cols && gm.cols.tcodes && gm.cols.tcodes.col >= 0
      ? gm.cols.tcodes.col
      : hdr.findIndex((h) => /t-?code/i.test(String(h || '')));
    const appLabel = reg.wb.label || '';

    for (const r of sh.rows) {
      if (!r || !r[ridIdx]) continue;
      const rid = String(r[ridIdx]).trim();
      if (!rid || /^note/i.test(rid) || !/\d/.test(rid)) continue;
      const desc = descIdx >= 0 && r[descIdx] !== undefined ? String(r[descIdx]).trim() : '';
      const level = lvlIdx >= 0 && r[lvlIdx] !== undefined ? String(r[lvlIdx]).trim() || 'Medium' : 'Medium';
      const fnIds = extractFnIds(afnIdIdx >= 0 ? r[afnIdIdx] : '');
      const fnName = afnNmIdx >= 0 && r[afnNmIdx] !== undefined ? String(r[afnNmIdx]).trim() : '';
      const sfnm = nmIdx >= 0 && r[nmIdx] !== undefined ? String(r[nmIdx]).trim() : '';
      const tcRaw = tcIdx >= 0 && r[tcIdx] !== undefined ? String(r[tcIdx]).trim() : '';
      const rowCodes = new Set();
      tcRaw.split(/\r?\n/).forEach((line) => {
        extractTcodeLinePairs(line, cleanScope).forEach(({ code, desc: tcDesc }) => {
          rowCodes.add(code);
          upsertTc(code, tcDesc, sfnm, appLabel, rid);
        });
      });
      if (!rowCodes.size && tcRaw && E.parseCustomTcodes) {
        E.parseCustomTcodes(tcRaw).forEach((t) => {
          const clean = String(t || '').trim().toUpperCase().replace(/-+$/, '');
          if (clean) { rowCodes.add(clean); upsertTc(clean, '', sfnm, appLabel, rid); }
        });
      }
      if (fnIds.length && rowCodes.size) {
        indexedRules.push({ app: appLabel, riskId: rid.toUpperCase(), desc, level, fnIds, fnName, sapFn: sfnm, tcodes: rowCodes, custom: false });
      }
    }
  }

  (customRisks || []).forEach((r) => {
    if (r.kind !== 'inter' || !Array.isArray(r.tcodes) || !r.tcodes.length) return;
    const fnIds = (r.fnIds || []).map((f) => String(f || '').trim().toUpperCase()).filter(Boolean);
    const rowCodes = new Set();
    r.tcodes.forEach((t) => {
      const clean = String(t || '').trim().toUpperCase().replace(/-+$/, '');
      if (clean) { rowCodes.add(clean); upsertTc(clean, '', r.sapFunction || `Custom (${r.riskId})`, 'Custom', r.riskId); }
    });
    if (fnIds.length && rowCodes.size) {
      indexedRules.push({ app: '', riskId: String(r.riskId || '').toUpperCase(), desc: r.desc || '', level: r.level || 'Medium', fnIds, fnName: '', sapFn: r.sapFunction || '', tcodes: rowCodes, custom: true });
    }
  });

  result.interRulesIndex = indexedRules;

  const realRoles = [...sapInput.roleT.entries()];
  const entries = [...byCode.values()]
    .sort((a, b) => a.code.localeCompare(b.code, undefined, { numeric: true }))
    .map((rec, idx) => {
      let shortDesc = rec.desc || rec.sapFn || '';
      if (shortDesc.length > 58) shortDesc = shortDesc.slice(0, 55).trimEnd() + '…';
      const label = shortDesc ? `${rec.code} – ${shortDesc}` : rec.code;
      const engineKey = `ZS_TC_${String(idx + 1).padStart(3, '0')}`;
      const holdingRoles = [];
      for (const [rName, rtSet] of realRoles) {
        for (const variant of rec.rawTcodes) {
          if (rtSet && rtSet.has(variant)) { holdingRoles.push(rName); break; }
        }
      }
      holdingRoles.sort();
      return {
        engineKey, label, code: rec.code, desc: rec.desc || rec.sapFn || '', sapFn: rec.sapFn || '',
        rawTcodes: [...rec.rawTcodes], apps: [...rec.apps].sort(),
        ruleCount: rec.rules.size, holdingRoles, matchingSapRoles: holdingRoles.length,
      };
    });

  result.sapTcList = entries;
  entries.forEach((tc) => {
    result.sapTcMap.set(tc.label, tc);
    result.sapTcByEngineKey.set(tc.engineKey, tc);
    result.sapTcByCode.set(tc.code, tc);
    if (!sapInput.roleT.has(tc.engineKey)) {
      sapInput.roleT.set(tc.engineKey, new Set(tc.rawTcodes));
    }
  });
  return result;
}

function applyExtraUsers(model, extraUsers) {
  const have = new Set(model.users.map((u) => u.app + '|' + lc(u.userId)));
  const moduleApps = E.moduleAppsOf(model);
  const skipped = [];
  for (const x of extraUsers || []) {
    const app = model.apps.find((a) => lc(a) === lc(x.app));
    if (!app) { skipped.push(`${x.userId}: application “${x.app}” is not loaded`); continue; }
    const roles = String(x.role || '').split(/[;\n]+/).map((r) => r.trim()).filter(Boolean);
    const id = String(x.userId).trim();
    const id0 = lc(id).replace(/@.*$/, '');
    if (!roles.length && have.has(app + '|' + lc(id))) continue;
    for (const role of roles.length ? roles : ['']) {
      if (role && model.users.some((u) => u.app === app && lc(u.userId) === lc(id) && (lc(u.role) === lc(role) || (u.modules || []).some((m) => lc(m) === lc(role))))) continue;
      model.users.push({
        app, sheet: 'Added by Admin', userId: id, name: x.name || id, status: 'Active',
        designation: x.designation || '', department: x.department || '',
        email: x.email || (/@/.test(id) ? id : ''), active: 'Yes',
        role: moduleApps.has(app) ? '' : role,
        modules: moduleApps.has(app) && role ? [role] : [],
        sapIds: /^\d{4,}$/.test(id0) ? [id0] : [],
        sapRoles: null, sapRolesSource: 'None', regRisks: null,
      });
    }
    have.add(app + '|' + lc(id));
  }
  return skipped;
}

// ---- Warm in-memory model synced with Postgres app_settings.version
let runtimeCache = null;
let rebuildPromise = null;

async function buildRuntimeForVersion(version, mode, savedSettings) {
  const base = loadBaseBundle();
  const [defsRes, usersRes, cfRes, crRes] = await Promise.all([
    db.query(`SELECT id, app, role_name, mode, fns_json, file_name, batch_id, created_by, created_at FROM role_overlay_defs ORDER BY id ASC`),
    db.query(`SELECT id, user_id, name, email, designation, department, app, role_name, file_name, batch_id, created_by, created_at FROM added_users ORDER BY id ASC`),
    db.query(`SELECT id, fn_id, app, name, module, given_to, created_by, created_at FROM custom_functions ORDER BY id ASC`),
    db.query(`SELECT id, kind, risk_id, description, risk_level, app, sides_json, fn_ids_json, sap_function, tcodes_json, source_kind, file_name, batch_id, created_by, created_at FROM custom_risks ORDER BY id ASC`),
  ]);

  const roleOverlay = defsRes.rows.map((r) => ({
    id: r.id, app: r.app, role: r.role_name, mode: r.mode,
    fns: Array.isArray(r.fns_json) ? r.fns_json : [],
    file: r.file_name, batch: r.batch_id, by: r.created_by, at: r.created_at,
  }));
  const extraUsers = usersRes.rows.map((r) => ({
    id: r.id, userId: r.user_id, name: r.name, email: r.email,
    designation: r.designation, department: r.department, app: r.app, role: r.role_name,
    file: r.file_name, batch: r.batch_id, by: r.created_by, at: r.created_at,
  }));
  const customFunctions = cfRes.rows.map((r) => ({
    dbId: r.id, id: r.fn_id, app: r.app, name: r.name, module: r.module, givenTo: r.given_to,
  }));
  const customRisks = crRes.rows.map((r) => ({
    dbId: r.id, kind: r.kind, riskId: r.risk_id, desc: r.description, level: r.risk_level, app: r.app,
    sides: Array.isArray(r.sides_json) ? r.sides_json : [],
    fnIds: Array.isArray(r.fn_ids_json) ? r.fn_ids_json : [],
    sapFunction: r.sap_function,
    tcodes: Array.isArray(r.tcodes_json) ? r.tcodes_json : [],
    sourceKind: r.source_kind, file: r.file_name, batch: r.batch_id,
  }));

  const recSettings = recommendSettings(base.regs);
  const settings = Object.assign(clone(recSettings), savedSettings || {});
  const effectiveMode = mode === 'intra' || !base.sap ? 'intra' : 'inter';
  const sapInput = effectiveMode === 'inter' ? cloneSap(base.sap) : null;
  const sapTc = prepareSapTcodes(base.regs, sapInput, effectiveMode, customRisks);

  const runSettings = Object.assign({}, settings, {
    customRisks,
    customFunctions,
    roleOverlay,
  });
  const model = E.buildModel(base.regs.map((r) => ({ wb: r.wb, map: r.map })), sapInput, runSettings);
  const userWarnings = applyExtraUsers(model, extraUsers);
  pruneInactiveDuplicateRoles(model);

  const picks = E.pickList(model);
  const people = E.buildPeople(model);
  const peopleByKey = new Map(people.map((p) => [p.key, p]));

  return {
    version,
    builtAt: base.builtAt,
    mode: effectiveMode,
    settings,
    recSettings,
    accessDetails: accessDetailsOf(base.regs),
    regsMeta: base.regs.map((r) => ({ label: r.wb.label, fileName: r.wb.fileName })),
    sapMeta: base.sap ? { fileName: base.sap.fileName, rows: base.sap.rows, roles: base.sap.roleT.size } : null,
    model,
    picks,
    people,
    peopleByKey,
    userWarnings,
    roleOverlay,
    extraUsers,
    customFunctions,
    customRisks,
    sapTcList: sapTc.sapTcList,
    sapTcMap: sapTc.sapTcMap,
    sapTcByEngineKey: sapTc.sapTcByEngineKey,
    sapTcByCode: sapTc.sapTcByCode,
    interRulesIndex: sapTc.interRulesIndex,
    roleFnCache: new Map(),
  };
}

async function getRuntime(forceRebuild) {
  const { rows } = await db.query('SELECT version, mode, settings FROM app_settings WHERE id = 1');
  const row = rows[0] || { version: 1, mode: 'inter', settings: {} };
  const version = Number(row.version);
  if (!forceRebuild && runtimeCache && runtimeCache.version === version) {
    return runtimeCache;
  }
  if (!rebuildPromise) {
    rebuildPromise = buildRuntimeForVersion(version, row.mode, row.settings)
      .then((rt) => { runtimeCache = rt; return rt; })
      .finally(() => { rebuildPromise = null; });
  }
  return rebuildPromise;
}

function invalidateCache() {
  runtimeCache = null;
}

// ---- Helpers operating on runtime (rt)
function isVirtualSapKey(rt, r) {
  return rt.sapTcByEngineKey.has(r) || rt.sapTcMap.has(r);
}
function displaySapName(rt, r) {
  const t = rt.sapTcByEngineKey.get(r);
  return t ? t.label : r;
}
function toEngineItem(rt, x) {
  if (!x || !isVirtualSapApp(x.app)) return x;
  const t = rt.sapTcMap.get(x.role);
  return { app: SAP_APP, role: t ? t.engineKey : x.role };
}
function relabelConflictRow(rt, row) {
  if (!row) return row;
  let changed = false;
  const mapStr = (s) => {
    if (!s || typeof s !== 'string') return s;
    return s.replace(/\bZS_TC_\d{3}\b/g, (k) => {
      const tc = rt.sapTcByEngineKey.get(k);
      if (tc) { changed = true; return tc.label; }
      return k;
    });
  };
  const r1 = mapStr(row.role1);
  const r2 = mapStr(row.role2);
  return changed ? Object.assign({}, row, { role1: r1, role2: r2 }) : row;
}

function getRoleAccessInfo(rt, app, role) {
  const model = rt.model;
  if (app === SAP_TC_APP) {
    const t = rt.sapTcMap.get(role);
    const roles = t ? t.holdingRoles : [];
    return {
      app, role, kind: 'saptc', isSapTc: true, badge: 'SAP T-Code', counted: true,
      code: t ? t.code : role, desc: t ? t.desc : '',
      totalCount: roles.length, inScopeCount: 1,
      linkedApps: t ? t.apps : [], ruleCount: t ? t.ruleCount : 0, matchingSapRoles: roles.length,
      items: roles.map((rName) => ({ id: rName, name: '', detail: E.sapCategory(rName) })),
    };
  }
  if (app === SAP_APP) {
    const sap = model.sap;
    const raw = sap && sap.roleT && sap.roleT.get(role);
    const tcodes = raw ? Array.from(raw).sort() : [];
    const cat = E.sapCategory(role);
    const counted = new Set(rt.settings.sapCountCategories).has(cat);
    const inScope = sap && sap.scope ? tcodes.filter((t) => sap.scope.has(t)).length : 0;
    return {
      app, role, kind: 'sap', badge: cat, counted,
      totalCount: tcodes.length, inScopeCount: inScope,
      items: tcodes.map((t) => ({ id: t, name: '', detail: sap && sap.scope && sap.scope.has(t) ? 'In SoD scope' : '' })),
    };
  }
  const pick = (rt.picks[app] || []).find((p) => p.name === role);
  let items = [];
  try {
    const diff = E.diffRoleImport(model, [{ app, role, id: '__PROBE__', fnId: '__PROBE__', name: '', detail: '' }]);
    const entry = diff && Array.isArray(diff.entries) ? diff.entries.find((e) => lc(e.app) === lc(app) && lc(e.role) === lc(role)) || diff.entries[0] : null;
    if (entry && Array.isArray(entry.existing) && entry.existing.length) {
      items = entry.existing.map((f) => ({ id: f.id || '', name: f.name || '', detail: f.detail || '' }));
    }
  } catch (_) {}
  items.sort((a, b) => String(a.id).localeCompare(String(b.id), undefined, { numeric: true }));
  return {
    app, role, kind: pick ? pick.kind : 'role', badge: pick && pick.kind === 'module' ? 'Module' : 'Role', counted: true,
    totalCount: items.length || (pick ? pick.fns : 0), inScopeCount: 0, items,
  };
}

function holdingFnMapForRole(rt, app, role) {
  const key = `${app}|${lc(role)}`;
  if (rt.roleFnCache.has(key)) return rt.roleFnCache.get(key);
  const nonHold = new Set((rt.settings.nonHolding || []).map(lc));
  const info = getRoleAccessInfo(rt, app, role);
  const map = new Map();
  (info.items || []).forEach((f) => {
    if (!f || !f.id) return;
    if (f.detail && nonHold.has(lc(f.detail))) return;
    map.set(String(f.id).trim().toUpperCase(), f.name || f.id);
  });
  rt.roleFnCache.set(key, map);
  return map;
}

function evalInterTcodePairs(rt, appPicks, tcList) {
  const out = [];
  if (!appPicks.length || !tcList.length || !rt.interRulesIndex.length) return out;
  const heldFns = new Map();
  for (const p of appPicks) {
    if (!p || !p.app || !p.role || p.app === SAP_APP || isVirtualSapApp(p.app)) continue;
    const fMap = holdingFnMapForRole(rt, p.app, p.role);
    for (const [fid, fname] of fMap.entries()) {
      let rec = heldFns.get(fid);
      if (!rec) { rec = { app: p.app, fnName: fname, roles: new Set() }; heldFns.set(fid, rec); }
      rec.roles.add(p.role);
    }
  }
  if (!heldFns.size) return out;

  const seen = new Set();
  for (const rule of rt.interRulesIndex) {
    for (const tc of tcList) {
      if (!rule.tcodes.has(tc.code)) continue;
      for (const fid of rule.fnIds) {
        const held = heldFns.get(fid);
        if (!held) continue;
        if (rule.app && lc(held.app) !== lc(rule.app)) continue;
        const k = `${rule.riskId}|${fid}|${tc.code}`;
        if (seen.has(k)) continue;
        seen.add(k);
        out.push({
          app1: held.app,
          type: 'Inter',
          app2: SAP_APP,
          riskId: rule.riskId,
          desc: rule.desc,
          fn1: fid,
          fn1Name: held.fnName || rule.fnName || fid,
          role1: [...held.roles].join(', '),
          fn2: tc.code,
          fn2Name: tc.desc || rule.sapFn || tc.code,
          role2: tc.label,
          level: rule.level,
          custom: !!rule.custom,
        });
      }
    }
  }
  return out;
}

function assessWithTcodes(rt, person, extraItems, addItems) {
  const model = rt.model;
  const a = E.assessAssignment(
    model,
    person,
    (extraItems || []).map((x) => toEngineItem(rt, x)),
    (addItems || []).map((x) => toEngineItem(rt, x))
  );
  if (!a) return a;

  a.newRows = (a.newRows || []).map((r) => relabelConflictRow(rt, r));
  a.existingRows = (a.existingRows || []).map((r) => relabelConflictRow(rt, r));

  const curTcs = [];
  const addedTcs = [];
  const collectTc = (arr, item) => {
    if (!item) return;
    const t = isVirtualSapApp(item.app) ? rt.sapTcMap.get(item.role) : rt.sapTcByEngineKey.get(item.role);
    if (t && !arr.some((x) => x.code === t.code)) arr.push(t);
  };
  (extraItems || []).forEach((x) => collectTc(curTcs, x));
  (addItems || []).forEach((x) => collectTc(addedTcs, x));
  if (a.cur && Array.isArray(a.cur.sapRoles)) {
    a.cur.sapRoles.forEach((r) => {
      const t = rt.sapTcByEngineKey.get(r) || rt.sapTcMap.get(r);
      if (t && !curTcs.some((x) => x.code === t.code)) curTcs.push(t);
    });
  }

  if (curTcs.length || addedTcs.length) {
    const curAppPicks = (a.cur && Array.isArray(a.cur.picks) ? a.cur.picks : []).map((x) => ({ app: x.app, role: x.name }));
    const addedAppPicks = (addItems || []).filter((x) => x && x.app !== SAP_APP && !isVirtualSapApp(x.app)).map((x) => ({ app: x.app, role: x.role }));
    const allAppPicks = curAppPicks.concat(addedAppPicks);
    const allTcs = curTcs.concat(addedTcs.filter((t) => !curTcs.some((c) => c.code === t.code)));

    const rowKey = (r) => `${String(r.riskId || '').toUpperCase()}|${String(r.fn1 || '').toUpperCase()}|${String(r.fn2 || '').toUpperCase()}`;
    const existKeys = new Set(a.existingRows.map(rowKey));
    const existRisks = new Set(a.existingRows.map((r) => String(r.riskId || '').toUpperCase()));
    const newKeys = new Set(a.newRows.map(rowKey));

    evalInterTcodePairs(rt, curAppPicks, curTcs).forEach((r) => {
      const k = rowKey(r);
      if (!existKeys.has(k)) { a.existingRows.push(r); existKeys.add(k); existRisks.add(r.riskId); }
    });
    if (addItems && addItems.length) {
      evalInterTcodePairs(rt, allAppPicks, allTcs).forEach((r) => {
        const k = rowKey(r);
        if (!existKeys.has(k) && !existRisks.has(r.riskId) && !newKeys.has(k)) {
          a.newRows.push(r);
          newKeys.add(k);
        }
      });
    }
    a.newRiskIds = uniq(a.newRows.map((r) => r.riskId));
    const minChecked = (model.rules ? model.rules.length : 0) + Math.max(model.inter ? model.inter.length : 0, rt.interRulesIndex.length);
    if (!a.checkedRules || a.checkedRules < minChecked) a.checkedRules = minChecked;
  }

  return a;
}

function getMeta(rt) {
  const sap = rt.model.sap;
  const counted = new Set(rt.settings.sapCountCategories);
  const sapRoles = sap && rt.mode === 'inter'
    ? [...sap.roleT.keys()]
      .filter((r) => !isVirtualSapKey(rt, r))
      .map((r) => ({ name: r, cat: E.sapCategory(r), counted: counted.has(E.sapCategory(r)) }))
      .sort((a, b) => (b.counted - a.counted) || a.name.localeCompare(b.name))
    : [];
  const apps = rt.model.apps.slice().sort((a, b) => a.localeCompare(b));
  const fullApps = sap && rt.mode === 'inter'
    ? (rt.sapTcList.length ? [...apps, SAP_APP, SAP_TC_APP] : [...apps, SAP_APP])
    : apps;

  return {
    version: rt.version,
    builtAt: rt.builtAt,
    mode: rt.mode,
    apps,
    allApps: fullApps,
    picks: rt.picks,
    sapRoles,
    sapTcodes: rt.sapTcList.map((t) => ({ label: t.label, code: t.code, apps: t.apps, ruleCount: t.ruleCount, matchingSapRoles: t.matchingSapRoles })),
    totalRules: rt.model.rules.length + rt.model.inter.length,
    peopleCount: rt.people.length,
    accountsCount: rt.model.users.length,
  };
}

function searchPeople(rt, q) {
  const toks = lc(q).split(/\s+/).filter(Boolean);
  if (!toks.length) return [];
  const out = [];
  for (const p of rt.people) {
    if (toks.every((t) => p.hay.includes(t))) {
      out.push({
        key: p.key, name: p.name, status: p.status,
        ids: p.ids.slice(0, 2), emails: p.emails.slice(0, 2),
        designations: p.designations.slice(0, 2), departments: p.departments.slice(0, 2),
        apps: p.apps,
      });
      if (out.length >= 15) break;
    }
  }
  return out;
}

function browsePeople(rt, appFilter) {
  const list = appFilter ? rt.people.filter((p) => p.apps.includes(appFilter)) : rt.people;
  return list.map((p) => ({
    key: p.key,
    name: p.name,
    id: p.ids[0] || '',
    designation: p.designations[0] || '',
  }));
}

async function getActiveLedgerForPerson(personKey) {
  const { rows } = await db.query(
    `SELECT id, saved_at, saved_by, items_json, decision, approver, note
     FROM assignment_ledger
     WHERE person_key = $1 AND decision <> 'rejected' AND revoked_at IS NULL
     ORDER BY saved_at ASC`,
    [personKey]
  );
  return rows.map((r) => ({
    id: r.id,
    at: r.saved_at,
    by: r.saved_by,
    items: Array.isArray(r.items_json) ? r.items_json : [],
    decision: r.decision,
    approver: r.approver,
    note: r.note,
  }));
}

function serializeCurrentAccess(rt, cur) {
  const realSapRoles = (cur.sapRoles || []).filter((r) => !isVirtualSapKey(rt, r));
  const sapTcodeLabels = (cur.sapRoles || []).filter((r) => isVirtualSapKey(rt, r)).map((r) => displaySapName(rt, r));
  return {
    picks: cur.picks || [],
    sapRoles: realSapRoles,
    sapTcodes: sapTcodeLabels,
    heldKeys: Array.from(cur.held || []),
  };
}

async function getPersonProfile(rt, personKey) {
  const p = rt.peopleByKey.get(personKey);
  if (!p) return null;
  const activeLedger = await getActiveLedgerForPerson(personKey);
  const extraItems = activeLedger.flatMap((l) => l.items);
  const a = assessWithTcodes(rt, p, extraItems, []);
  const existingRows = (a && a.existingRows) ? a.existingRows : [];
  const riskIds = uniq(existingRows.map((r) => r.riskId));
  return {
    person: {
      key: p.key, name: p.name, status: p.status,
      ids: p.ids, emails: p.emails, designations: p.designations,
      departments: p.departments, apps: p.apps, accounts: p.accounts,
    },
    activeLedger,
    cur: serializeCurrentAccess(rt, a.cur),
    baseline: {
      existingRows,
      riskIds,
      lv: levelCounts(existingRows),
      checkedRules: a.checkedRules || 0,
      notes: a.notes || [],
      existingSapWithoutTcodes: a.existingSapWithoutTcodes || 0,
    },
  };
}

async function assessUserAssignment(rt, personKey, additions) {
  const p = rt.peopleByKey.get(personKey);
  if (!p) return null;
  const activeLedger = await getActiveLedgerForPerson(personKey);
  const extraItems = activeLedger.flatMap((l) => l.items);
  const cleanAdds = (additions || []).filter((x) => x && x.app && x.role).map((x) => ({ app: String(x.app), role: String(x.role) }));
  const a = assessWithTcodes(rt, p, extraItems, cleanAdds);
  return {
    person: {
      key: p.key, name: p.name, status: p.status,
      ids: p.ids, emails: p.emails, designations: p.designations,
      departments: p.departments, apps: p.apps,
    },
    cur: serializeCurrentAccess(rt, a.cur),
    added: {
      picks: a.added.picks || [],
      sapRoles: (a.added.sapRoles || []).map((r) => displaySapName(rt, r)),
    },
    newRows: a.newRows || [],
    existingRows: a.existingRows || [],
    newRiskIds: a.newRiskIds || [],
    checkedRules: a.checkedRules || 0,
    notes: a.notes || [],
    existingSapWithoutTcodes: a.existingSapWithoutTcodes || 0,
  };
}

function countUsersWithRole(rt, app, role) {
  const target = lc(role);
  if (app === SAP_TC_APP) {
    const t = rt.sapTcMap.get(role);
    return t ? t.matchingSapRoles : 0;
  }
  if (app === SAP_APP) {
    let n = 0;
    for (const p of rt.people) {
      if ((p.sapRoles || []).some((r) => lc(r) === target)) n++;
    }
    return n;
  }
  let n = 0;
  for (const p of rt.people) {
    if (p.accounts.some((a) => a.app === app && (a.modules.length ? a.modules : a.roles).some((r) => lc(r) === target))) n++;
  }
  return n;
}

function assessRoles(rt, rawAdditions) {
  const seen = new Set();
  const adds = [];
  for (const r of rawAdditions || []) {
    if (!r || !r.app || !r.role) continue;
    const k = r.app + '|' + lc(r.role);
    if (seen.has(k)) continue;
    seen.add(k);
    adds.push({ app: String(r.app), role: String(r.role) });
  }
  const combined = assessWithTcodes(rt, EMPTY_PERSON, [], adds);
  const perRole = [];
  const withinMap = new Map();
  if (adds.length === 1) {
    perRole.push({ app: adds[0].app, role: adds[0].role, risks: combined.newRiskIds.length, pairs: combined.newRows.length });
    combined.newRows.forEach((r) => {
      const k = rolePairKey(r);
      if (!withinMap.has(k)) withinMap.set(k, []);
      withinMap.get(k).push(`${adds[0].app}: ${adds[0].role}`);
    });
  } else {
    for (const item of adds) {
      const single = assessWithTcodes(rt, EMPTY_PERSON, [], [item]);
      perRole.push({ app: item.app, role: item.role, risks: single.newRiskIds.length, pairs: single.newRows.length });
      single.newRows.forEach((r) => {
        const k = rolePairKey(r);
        if (!withinMap.has(k)) withinMap.set(k, []);
        const lbl = `${item.app}: ${item.role}`;
        if (!withinMap.get(k).includes(lbl)) withinMap.get(k).push(lbl);
      });
    }
  }
  const enrichedRows = combined.newRows.map((r) => {
    const k = rolePairKey(r);
    const owners = withinMap.get(k) || [];
    const isWithin = adds.length === 1 || owners.length > 0;
    const scopeKind = isWithin ? 'within' : 'between';
    const scopeLabel = isWithin
      ? 'Within Role'
      : (r.type === 'Inter' ? 'Between Roles · SAP' : (r.app1 !== r.app2 ? 'Between Roles · Cross-app' : 'Between Roles'));
    return Object.assign({}, r, { scopeKind, scopeLabel, scopeOwners: owners.join('; ') });
  });
  const betweenRows = enrichedRows.filter((r) => r.scopeKind === 'between');
  const withinRows = enrichedRows.filter((r) => r.scopeKind === 'within');
  const infos = adds.map((x) => {
    const info = getRoleAccessInfo(rt, x.app, x.role);
    const usersN = countUsersWithRole(rt, x.app, x.role);
    const singleStat = perRole.find((pr) => pr.app === x.app && pr.role === x.role);
    return { info, usersN, singleStat };
  });

  return {
    adds,
    infos,
    perRole,
    enrichedRows,
    betweenRows,
    withinRows,
    totalRiskIds: combined.newRiskIds,
    betweenRiskIds: uniq(betweenRows.map((r) => r.riskId)),
    withinRiskIds: uniq(withinRows.map((r) => r.riskId)),
    notes: combined.notes || [],
    checkedRules: combined.checkedRules || 0,
  };
}

// ---- Grouping & Excel export helpers
const RESULT_COLS = [
  ['app1', 'Application 1'], ['type', 'Type'], ['app2', 'Application 2'], ['riskId', 'Risk ID'], ['desc', 'Description'],
  ['fn1', 'Function 1'], ['fn1Name', 'Function 1 Name'], ['role1', 'Function 1 Role'],
  ['fn2', 'Function 2'], ['fn2Name', 'Function 2 Name'], ['role2', 'Function 2 Role'], ['level', 'Risk Level'],
];
const RISK_SUMMARY_EXCEL_HDR = ['Risk ID', 'Risk Level', 'Type', 'Application(s)', 'Description', 'Duty 1 Role(s)', 'Duty 1 Function(s)', 'Duty 2 Role(s)', 'Duty 2 Function(s)', 'Function Pairs'];
const RISK_SUMMARY_EXCEL_W = [14, 12, 10, 22, 52, 28, 38, 28, 38, 15];

function splitRoleList(val) {
  return String(val || '').split(/[,;\n]+/).map((s) => s.trim()).filter(Boolean);
}

function groupConflictsByRisk(rows, opts) {
  opts = opts || {};
  const byKey = new Map();
  for (const r of rows || []) {
    const k = [
      String(r.riskId || '').toUpperCase(),
      String(r.type || ''),
      opts.byStatus ? (r.status || '') : '',
      opts.byScope ? (r.scopeKind || '') : '',
    ].join('|');
    let g = byKey.get(k);
    if (!g) {
      g = {
        riskId: r.riskId, level: r.level, type: r.type, custom: !!r.custom,
        desc: r.desc || '', status: r.status || '', scopeKind: r.scopeKind || '',
        scopeLabel: r.scopeLabel || '', scopeOwners: r.scopeOwners || '',
        appsSet: new Set(), roles1Set: new Set(), fns1Map: new Map(),
        roles2Set: new Set(), fns2Map: new Map(), pairCount: 0,
      };
      byKey.set(k, g);
    }
    if (r.app1) g.appsSet.add(r.app1);
    if (r.app2) g.appsSet.add(r.app2);
    splitRoleList(r.role1).forEach((x) => g.roles1Set.add(x));
    if (r.fn1) g.fns1Map.set(r.fn1, r.fn1Name || r.fn1);
    splitRoleList(r.role2).forEach((x) => g.roles2Set.add(x));
    if (r.fn2) g.fns2Map.set(r.fn2, r.fn2Name || r.fn2);
    if (r.scopeOwners && !g.scopeOwners) g.scopeOwners = r.scopeOwners;
    g.pairCount += 1;
  }
  return [...byKey.values()].map((g) => {
    const appsArr = [...g.appsSet];
    return {
      riskId: g.riskId, level: g.level, type: g.type, custom: g.custom, desc: g.desc,
      status: g.status, scopeKind: g.scopeKind, scopeLabel: g.scopeLabel, scopeOwners: g.scopeOwners,
      apps: appsArr.length > 1 ? appsArr.join(' ↔ ') : (appsArr[0] || ''),
      roles1: [...g.roles1Set].join(', '),
      fns1Full: [...g.fns1Map.entries()].map(([id, nm]) => (nm && nm !== id ? `${id} (${nm})` : id)).join('; '),
      roles2: [...g.roles2Set].join(', '),
      fns2Full: [...g.fns2Map.entries()].map(([id, nm]) => (nm && nm !== id ? `${id} (${nm})` : id)).join('; '),
      pairCount: g.pairCount,
    };
  }).sort((a, b) => (levelRank(a.level) - levelRank(b.level)) || String(a.riskId).localeCompare(String(b.riskId), undefined, { numeric: true }));
}

function riskSummaryExcelRow(g) {
  return {
    'Risk ID': g.riskId, 'Risk Level': g.level, 'Type': g.type, 'Application(s)': g.apps,
    'Description': g.desc, 'Duty 1 Role(s)': g.roles1, 'Duty 1 Function(s)': g.fns1Full,
    'Duty 2 Role(s)': g.roles2, 'Duty 2 Function(s)': g.fns2Full, 'Function Pairs': g.pairCount,
  };
}

function makeSheet(data, header, widths) {
  const ws = XLSX.utils.json_to_sheet(data, { header });
  ws['!cols'] = widths.map((w) => ({ wch: w }));
  if (data.length) ws['!autofilter'] = { ref: ws['!ref'] };
  return ws;
}

function decisionLabel(d) {
  if (d === 'no-conflict') return 'Approved (No Conflict)';
  if (d === 'approved') return 'Approved (With Conflict)';
  if (d === 'mitigated') return 'Approved with Mitigation';
  if (d === 'rejected') return 'Rejected';
  return String(d || 'Recorded');
}

function buildExistingCheckExcel(profile, checkedBy) {
  const p = profile.person, base = profile.baseline;
  const wb = XLSX.utils.book_new();
  const summary = [{
    'User': p.name, 'User IDs': p.ids.join(', '), 'Email': p.emails.join(', '),
    'Designation': p.designations.join(', '), 'Department': p.departments.join(', '),
    'Applications': p.apps.join(', '), 'Status': p.status,
    'Rules Checked': base.checkedRules, 'Existing Conflicts': base.riskIds.length,
    'Conflicting Pairs': base.existingRows.length, 'High Risks': base.lv.high,
    'Medium Risks': base.lv.med, 'Low Risks': base.lv.low,
    'Checked By': checkedBy, 'Checked At': new Date().toLocaleString(),
  }];
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(summary), 'User Summary');
  const sumRows = groupConflictsByRisk(base.existingRows).map(riskSummaryExcelRow);
  XLSX.utils.book_append_sheet(wb, makeSheet(sumRows, RISK_SUMMARY_EXCEL_HDR, RISK_SUMMARY_EXCEL_W), 'Conflicts by Risk');
  const hdr = RESULT_COLS.map(([, l]) => l);
  const widths = [16, 8, 16, 12, 50, 14, 32, 26, 14, 32, 26, 11];
  const outRows = base.existingRows.map((r) => Object.fromEntries(RESULT_COLS.map(([k, l]) => [l, r[k]])));
  XLSX.utils.book_append_sheet(wb, makeSheet(outRows, hdr, widths), 'Detailed Function Pairs');
  const roles = [
    ...(profile.cur.picks || []).map((x) => ({ Application: x.app, Role: x.name, Status: 'Current' })),
    ...(profile.cur.sapRoles || []).map((x) => ({ Application: SAP_APP, Role: x, Status: 'Current' })),
    ...(profile.cur.sapTcodes || []).map((x) => ({ Application: SAP_TC_APP, Role: x, Status: 'Current' })),
  ];
  XLSX.utils.book_append_sheet(wb, makeSheet(roles, ['Application', 'Role', 'Status'], [18, 40, 14]), 'Current Roles');
  return XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
}

function buildUserCheckExcel(a, decision, approver, note) {
  const p = a.person, lv = levelCounts(a.newRows), n = a.newRiskIds.length;
  const wb = XLSX.utils.book_new();
  const statusLbl = decision === 'mitigated' ? 'Approved with Mitigation'
    : decision === 'rejected' ? 'Rejected'
    : decision === 'approved' ? 'Approved'
    : n ? 'Approval Blocked' : 'Approved (No Conflict)';
  const summary = [{
    'User': p.name, 'User IDs': p.ids.join(', '), 'Email': p.emails.join(', '),
    'Designation': p.designations.join(', '), 'Department': p.departments.join(', '),
    'Applications': p.apps.join(', '), 'Approval Status': statusLbl,
    'Rules Checked': a.checkedRules, 'New Conflicts': n,
    'High Risks': lv.high, 'Medium Risks': lv.med, 'Low Risks': lv.low,
    'Existing Conflicts (before)': uniq(a.existingRows.map((r) => r.riskId)).length,
    'Approver': approver || '', 'Mitigating Control / Remarks': note || '',
    'Checked At': new Date().toLocaleString(),
  }];
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(summary), 'Approval Summary');
  const newByRisk = groupConflictsByRisk(a.newRows).map(riskSummaryExcelRow);
  XLSX.utils.book_append_sheet(wb, makeSheet(newByRisk, RISK_SUMMARY_EXCEL_HDR, RISK_SUMMARY_EXCEL_W), 'New Conflicts by Risk');
  const hdr = RESULT_COLS.map(([, l]) => l);
  const widths = [16, 8, 16, 12, 50, 14, 32, 26, 14, 32, 26, 11];
  const toOut = (rows) => rows.map((r) => Object.fromEntries(RESULT_COLS.map(([k, l]) => [l, r[k]])));
  XLSX.utils.book_append_sheet(wb, makeSheet(toOut(a.newRows), hdr, widths), 'New Detailed Pairs');
  XLSX.utils.book_append_sheet(wb, makeSheet(toOut(a.existingRows), hdr, widths), 'Existing Detailed Pairs');
  const roles = [
    ...(a.cur.picks || []).map((x) => ({ Application: x.app, Role: x.name, Status: 'Already held' })),
    ...(a.cur.sapRoles || []).map((x) => ({ Application: SAP_APP, Role: x, Status: 'Already held' })),
    ...(a.cur.sapTcodes || []).map((x) => ({ Application: SAP_TC_APP, Role: x, Status: 'Already held' })),
    ...(a.added.picks || []).map((x) => ({ Application: x.app, Role: x.name, Status: 'To assign' })),
    ...(a.added.sapRoles || []).map((x) => ({ Application: SAP_APP, Role: x, Status: 'To assign' })),
  ];
  XLSX.utils.book_append_sheet(wb, makeSheet(roles, ['Application', 'Role', 'Status'], [18, 40, 14]), 'Roles');
  return XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
}

function buildRoleCheckExcel(res, checkedBy) {
  const wb = XLSX.utils.book_new();
  const lv = levelCounts(res.enrichedRows);
  const modeName = res.adds.length === 1
    ? 'Within Single Role'
    : (uniq(res.adds.map((x) => x.app)).length === 1 ? 'Between Roles (Same App)' : 'Across Applications / SAP');
  const summary = [{
    'Check Type': modeName,
    'Selected Roles': res.adds.map((x) => `${x.app}: ${x.role}`).join(' | '),
    'Rules Checked': res.checkedRules,
    'Total Risks': res.totalRiskIds.length,
    'Between-Roles Risks': res.betweenRiskIds.length,
    'Within-Role Risks': res.withinRiskIds.length,
    'High Risks': lv.high, 'Medium Risks': lv.med, 'Low Risks': lv.low,
    'Checked By': checkedBy, 'Checked At': new Date().toLocaleString(),
  }];
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(summary), 'Role Check Summary');
  const sumHdr = ['Scope', 'Inherent Role(s)'].concat(RISK_SUMMARY_EXCEL_HDR);
  const sumW = [22, 28].concat(RISK_SUMMARY_EXCEL_W);
  const sumData = groupConflictsByRisk(res.enrichedRows, { byScope: res.adds.length > 1 }).map((g) => Object.assign(
    { 'Scope': g.scopeLabel, 'Inherent Role(s)': g.scopeOwners || '' },
    riskSummaryExcelRow(g)
  ));
  XLSX.utils.book_append_sheet(wb, makeSheet(sumData, sumHdr, sumW), 'Conflicts by Risk');
  const hdr = ['Scope', 'Inherent Role(s)'].concat(RESULT_COLS.map(([, l]) => l));
  const widths = [22, 28, 16, 8, 16, 12, 50, 14, 32, 26, 14, 32, 26, 11];
  const conflictData = res.enrichedRows.map((r) => Object.assign(
    { 'Scope': r.scopeLabel, 'Inherent Role(s)': r.scopeOwners || '' },
    Object.fromEntries(RESULT_COLS.map(([k, l]) => [l, r[k]]))
  ));
  XLSX.utils.book_append_sheet(wb, makeSheet(conflictData, hdr, widths), 'Detailed Function Pairs');
  const accessData = res.infos.map(({ info, usersN, singleStat }) => ({
    'Application': info.app, 'Role': info.role, 'Type / Category': info.badge,
    'Users Holding Role': usersN, 'Internal Risks': singleStat ? singleStat.risks : 0,
    'Functions / T-codes Count': info.totalCount,
    'Functions / T-codes': info.items.map((f) => `${f.id}${f.name ? ' - ' + f.name : ''}${f.detail ? ' (' + f.detail + ')' : ''}`).join('; '),
  }));
  XLSX.utils.book_append_sheet(wb, makeSheet(accessData, ['Application', 'Role', 'Type / Category', 'Users Holding Role', 'Internal Risks', 'Functions / T-codes Count', 'Functions / T-codes'], [18, 32, 16, 18, 14, 24, 65]), 'Role Access');
  return XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
}

function buildLedgerExcel(ledgerRows) {
  const wb = XLSX.utils.book_new();
  const data = (ledgerRows || []).flatMap((l) => (l.items || []).map((x) => ({
    'Saved At': new Date(l.at).toLocaleString(),
    'Saved By': l.by,
    'User': l.name,
    'User IDs': (l.ids || []).join(', '),
    'Email': (l.emails || []).join(', '),
    'Designation': l.designation || '',
    'Department': l.department || '',
    'Application': x.app,
    'Role': x.role,
    'Decision': decisionLabel(l.decision),
    'Status': l.revokedAt ? 'Revoked' : l.decision === 'rejected' ? 'Blocked' : 'Active',
    'New Conflicts': (l.newConflicts || []).join(', '),
    'Approver': l.approver || l.by || '',
    'Remarks': l.note || '',
    'Revoked At': l.revokedAt ? new Date(l.revokedAt).toLocaleString() : '',
    'Revoked By': l.revokedBy || '',
    'Revocation Reason': l.revokeNote || '',
  })));
  const ws = XLSX.utils.json_to_sheet(data.length ? data : [{ 'Saved At': '', 'Saved By': '', 'User': '', 'Application': '', 'Role': '', 'Decision': '', 'Status': '' }]);
  ws['!cols'] = [20, 12, 22, 18, 26, 20, 18, 16, 32, 24, 12, 24, 14, 34, 20, 14, 34].map((w) => ({ wch: w }));
  if (data.length) ws['!autofilter'] = { ref: ws['!ref'] };
  XLSX.utils.book_append_sheet(wb, ws, 'Assignments');
  return XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
}

function buildTemplateExcel(kind, customRisks, customFunctions) {
  const wb = XLSX.utils.book_new();
  if (kind === 'roles') {
    const ws = XLSX.utils.aoa_to_sheet([
      ['Application', 'Role', 'Function ID', 'Function Name', 'Access'],
      ['Sauda', 'State Trader', 'SAUF005', 'Create Contract', ''],
      ['Sauda', 'New Regional Trader', 'SAUF005', 'Create Contract', ''],
      ['Sauda', 'New Regional Trader', 'SAUF011', 'Approve Contract', 'Approve'],
    ]);
    ws['!cols'] = [16, 28, 14, 30, 12].map((w) => ({ wch: w }));
    XLSX.utils.book_append_sheet(wb, ws, 'Roles and Functions');
    return { buffer: XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }), fileName: 'SoD_Roles_Functions_Template.xlsx' };
  }
  if (kind === 'users') {
    const ws = XLSX.utils.aoa_to_sheet([
      ['User ID', 'Name', 'Email', 'Designation', 'Department', 'Application', 'Role'],
      ['30099999', 'Asha Verma', 'asha.verma@awl.in', 'Sr Executive', 'Sales', 'Sauda', 'State Trader'],
      ['30099999', 'Asha Verma', 'asha.verma@awl.in', 'Sr Executive', 'Sales', 'ARIBA', ''],
    ]);
    ws['!cols'] = [12, 22, 26, 18, 16, 14, 22].map((w) => ({ wch: w }));
    XLSX.utils.book_append_sheet(wb, ws, 'Users');
    return { buffer: XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }), fileName: 'SoD_Users_Template.xlsx' };
  }
  const rows = kind === 'custom-risks-export' ? (customRisks || []) : [
    { kind: 'intra', riskId: 'CUST001', desc: 'Example: Same user can create sauda AND approve discounts', level: 'High', sides: [['SAUF013'], ['SAUF012']] },
    { kind: 'inter', riskId: 'CUST_SAP01', desc: 'Example: Same user can register supplier in Ariba AND maintain PO in SAP', level: 'Medium', fnIds: ['ARBF006'], sapFunction: 'Maintain Purchase Order', tcodes: ['ME21N', 'ME22N'] },
  ];
  const fnRows = kind === 'custom-risks-export' ? (customFunctions || []) : [
    { id: 'SAUF999', app: 'Sauda', name: 'Example Custom Function', module: 'Trading', givenTo: 'HO Desk, MAAS' },
  ];
  const intra = rows.filter((r) => r.kind !== 'inter').map((r) => ({
    'Risk ID': r.riskId, Description: r.desc, 'Risk Level': r.level,
    'Side 1 (Function IDs)': (r.sides[0] || []).join(', '),
    'Side 2 (Function IDs)': (r.sides.slice(1).flat()).join(', '),
  }));
  const inter = rows.filter((r) => r.kind === 'inter').map((r) => ({
    'Risk ID': r.riskId, Description: r.desc, 'Risk Level': r.level,
    'Application Function ID(s)': (r.fnIds || []).join(', '),
    'SAP Function': r.sapFunction || '',
    'SAP T-codes': (r.tcodes || []).join(', '),
  }));
  const fns = fnRows.map((f) => ({
    'Function ID': f.id, Application: f.app, 'Function Name': f.name, Module: f.module || '', 'Currently Given To': f.givenTo || '',
  }));
  const ws1 = XLSX.utils.json_to_sheet(intra.length ? intra : [{ 'Risk ID': '', Description: '', 'Risk Level': '', 'Side 1 (Function IDs)': '', 'Side 2 (Function IDs)': '' }]);
  ws1['!cols'] = [{ wch: 12 }, { wch: 52 }, { wch: 12 }, { wch: 24 }, { wch: 24 }];
  XLSX.utils.book_append_sheet(wb, ws1, 'Intra Risks');
  const ws2 = XLSX.utils.json_to_sheet(inter.length ? inter : [{ 'Risk ID': '', Description: '', 'Risk Level': '', 'Application Function ID(s)': '', 'SAP Function': '', 'SAP T-codes': '' }]);
  ws2['!cols'] = [{ wch: 12 }, { wch: 52 }, { wch: 12 }, { wch: 26 }, { wch: 28 }, { wch: 24 }];
  XLSX.utils.book_append_sheet(wb, ws2, 'Inter SAP');
  const ws3 = XLSX.utils.json_to_sheet(fns.length ? fns : [{ 'Function ID': '', Application: '', 'Function Name': '', Module: '', 'Currently Given To': '' }]);
  ws3['!cols'] = [{ wch: 14 }, { wch: 16 }, { wch: 32 }, { wch: 18 }, { wch: 32 }];
  XLSX.utils.book_append_sheet(wb, ws3, 'Functions');
  const fileName = kind === 'custom-risks-export'
    ? `SoD_Custom_Risks_${new Date().toISOString().slice(0, 10)}.xlsx`
    : 'SoD_Custom_Risks_Template.xlsx';
  return { buffer: XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }), fileName };
}

// ---- Admin file parsers
function previewRoleImport(rt, files, defaultApp) {
  const rows = [], warns = [], names = [], report = [], rules = [];
  let rulesAlready = 0, rulesInter = 0;
  for (const file of files || []) {
    if (!file || String(file.originalname || '').startsWith('~$')) continue;
    try {
      const data = new Uint8Array(file.buffer);
      const res = E.parseRoleImportWorkbook(XLSX, data, file.originalname, defaultApp || '', rt.model.apps);
      const rr = E.parseRegisterRules(XLSX, data, file.originalname, rt.model);
      for (const r of rr.rules) if (!rules.some((x) => x.riskId === r.riskId)) rules.push(r);
      rulesAlready += rr.already;
      rulesInter += rr.inter;
      rows.push(...res.rows);
      names.push(file.originalname);
      report.push({
        name: file.originalname,
        rows: res.rows.length,
        skipped: res.skipped,
        apps: uniq(res.rows.map((r) => r.app)),
        roles: uniq(res.rows.map((r) => r.app + '|' + lc(r.role))).length,
        rules: rr.rules.length,
        problem: res.rows.length || rr.rules.length
          ? ''
          : (res.warnings[0] || 'The file has no rows with a role, a function and an application. Choose a default application above if your file has no Application column.'),
      });
    } catch (err) {
      report.push({ name: file.originalname, problem: `Could not open file (${err.message}). Save as .xlsx or .csv and try again.` });
    }
  }
  const diff = rows.length ? E.diffRoleImport(rt.model, rows) : { entries: [], duplicates: 0, conflictsInFile: [], counts: { roles: 0, new: 0, changed: 0, same: 0 } };
  return { diff, warnings: warns, file: names.join(', '), report, rules, rulesAlready, rulesInter };
}

const USER_COLS = {
  userId: [/^user\s*id$|^employee\s*(code|id)$|^emp\s*(code|id)$|^login$|^username$/i, /user\s*id|employee|login/i],
  name: [/^(user\s*)?name$|^employee\s*name$|^full\s*name$/i, /name/i],
  email: [/^e-?mail(\s*id)?$/i, /e-?mail/i],
  designation: [/^designation$|^(job\s*)?title$/i, /designation|title/i],
  department: [/^dep[a-z]*ment$|^dept$/i, /dep[a-z]*ment|dept|division/i],
  app: [/^app(lication)?(\s*name)?$/i, /application|system/i],
  role: [/^roles?$|^role\s*name$/i, /role|module/i],
};

function parseUsersUpload(files) {
  const list = [], warns = [];
  for (const file of files || []) {
    if (!file || String(file.originalname || '').startsWith('~$')) continue;
    try {
      const wb = E.readWorkbook(XLSX, new Uint8Array(file.buffer), file.originalname);
      for (const n of wb.sheetNames) {
        const sh = wb.sheets[n], c = {};
        Object.entries(USER_COLS).forEach(([k, res]) => {
          c[k] = -1;
          for (const re of res) {
            const i = sh.header.findIndex((h) => re.test(String(h).trim()));
            if (i >= 0) { c[k] = i; break; }
          }
        });
        if (c.userId < 0 || c.app < 0) continue;
        const g = (r, i) => (i >= 0 ? String(r[i] === undefined ? '' : r[i]).trim() : '');
        sh.rows.forEach((r) => {
          const userId = g(r, c.userId);
          if (userId) {
            list.push({
              userId, name: g(r, c.name), email: g(r, c.email),
              designation: g(r, c.designation), department: g(r, c.department),
              app: g(r, c.app), role: g(r, c.role),
            });
          }
        });
      }
    } catch (err) {
      warns.push(`${file.originalname}: ${err.message}`);
    }
  }
  return { list, warns };
}

function parseCustomRisksUpload(files) {
  const risks = [], functions = [], warnings = [];
  for (const file of files || []) {
    if (!file || String(file.originalname || '').startsWith('~$')) continue;
    try {
      const res = E.parseCustomRisksWorkbook(XLSX, new Uint8Array(file.buffer), file.originalname);
      if (res.functions) functions.push(...res.functions);
      if (res.risks) risks.push(...res.risks);
      if (res.warnings) warnings.push(...res.warnings);
    } catch (err) {
      warnings.push(`${file.originalname}: ${err.message}`);
    }
  }
  return { risks, functions, warnings };
}

function getSuggestedRules(rt) {
  const apps = uniq((rt.roleOverlay || []).map((d) => d.app));
  return apps.flatMap((a) => E.suggestRules(rt.model, a));
}

module.exports = {
  E,
  SAP_APP,
  SAP_TC_APP,
  getRuntime,
  invalidateCache,
  getMeta,
  searchPeople,
  browsePeople,
  getPersonProfile,
  assessUserAssignment,
  assessRoles,
  groupConflictsByRisk,
  buildExistingCheckExcel,
  buildUserCheckExcel,
  buildRoleCheckExcel,
  buildLedgerExcel,
  buildTemplateExcel,
  previewRoleImport,
  parseUsersUpload,
  parseCustomRisksUpload,
  getSuggestedRules,
};
