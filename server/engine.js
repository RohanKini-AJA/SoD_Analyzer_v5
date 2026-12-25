/*
 * SoD Analyzer – analysis engine (no UI code).
 * Runs in the browser (window.SoDEngine) and in Node (require('./engine.js')).
 *
 * Pipeline
 *   readWorkbook()      raw workbook  -> {name, sheets{name:{rows}}}
 *   classify()          register | sap | unknown
 *   recommend()         "feature selection" defaults: which sheet / column feeds which field (+ reason, confidence)
 *   buildModel()        registers + mapping -> functions, role access, key-pair rules, users, inter rules
 *   runIntra()          role x rule matrix (+ user-level cross-role check)
 *   runInter()          user x inter rule vs SAP T-codes from the S4 role -> T-code file
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.SoDEngine = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  // ---------------------------------------------------------------- helpers
  const S = (v) => (v === null || v === undefined ? '' : String(v)).replace(/ /g, ' ').trim();
  const lc = (v) => S(v).toLowerCase();
  const uniq = (a) => Array.from(new Set(a));
  const isNoteRow = (v) => /^(note|notes|\*|source|legend)\b/i.test(S(v)) || S(v).length > 80;

  const ID_TOKEN = /^[A-Z][A-Z0-9]*(?:[-_][A-Z0-9]+)*$/i;
  function splitIds(text) {
    return uniq(S(text).split(/[\n,;]+/).map((t) => S(t).toUpperCase()).filter((t) => t && ID_TOKEN.test(t) && /\d|-/.test(t)));
  }
  function splitList(text) {
    return uniq(S(text).split(/[\n,;]+/).map(S).filter((t) => t && !/^(none|nil|n\/a|-|—)$/i.test(t)));
  }

  // SAP T-codes from free text: split on line breaks and " / ", first token of every segment.
  // letter-led codes (VA01, BP, F-02) and digit-led customising codes (0VTC, 0VRF)
  const TCODE = /^(?:[A-Z][A-Z0-9_\-]{1,19}|[0-9][A-Z0-9_\-]{2,19})$/;
  function parseTcodes(text) {
    const out = [];
    S(text).split(/\r?\n/).forEach((line) => {
      line.split(/\s+\/\s+/).forEach((seg) => {
        const tok = S(seg).split(/[\s(]+/)[0].replace(/[.,;:]+$/, '');
        if (tok && TCODE.test(tok) && tok === tok.toUpperCase() && /[A-Z]/.test(tok)) out.push(tok);
      });
    });
    return uniq(out);
  }

  // Custom T-codes parser (also supports comma/semicolon-separated and lowercase input from admin uploads/forms)
  function parseCustomTcodes(text) {
    const out = [];
    S(text).split(/[\r\n,;]+/).forEach((line) => {
      line.split(/\s+\/\s+/).forEach((seg) => {
        const tok = S(seg).split(/[\s(]+/)[0].replace(/[.,;:]+$/, '').toUpperCase();
        if (tok && TCODE.test(tok) && /[A-Z]/.test(tok)) out.push(tok);
      });
    });
    return uniq(out);
  }

  function activeFlag(v) {
    const s = lc(v);
    if (!s) return 'Not given';
    if (['true', '1', 'active', 'yes', 'y'].includes(s)) return 'Yes';
    return 'No';
  }

  function sapCategory(role) {
    const r = S(role).toUpperCase();
    if (r.includes('_DSP') || r.includes('DISPLY') || r.includes('DISPLAY')) return 'Display-only';
    if (r.includes('REPORT')) return 'Report';
    if (r.includes('_EAM')) return 'Firefighter / emergency (EAM)';
    if (r.includes('CUTOVER')) return 'Cutover';
    return 'Business / IT role';
  }
  const SAP_CATEGORIES = ['Business / IT role', 'Display-only', 'Report', 'Firefighter / emergency (EAM)', 'Cutover'];

  // ---------------------------------------------------------------- workbook reading
  function rowsOf(XLSX, ws) {
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '', blankrows: false });
    return rows.map((r) => r.map((c) => (typeof c === 'string' ? c : c === '' ? '' : String(c))));
  }

  function detectHeader(rows) {
    // header = the first row (within the top 10) that looks like a row of labels
    let best = 0, bestScore = -1;
    const KW = /(id|name|role|risk|function|user|status|description|level|code|module|t-?code|application)/i;
    for (let i = 0; i < Math.min(10, rows.length); i++) {
      const cells = rows[i].map(S).filter(Boolean);
      const shortCells = cells.filter((c) => c.length <= 70);
      const score = shortCells.length + shortCells.filter((c) => KW.test(c)).length * 2;
      if (cells.length >= 3 && score > bestScore + 1) { best = i; bestScore = score; }
    }
    return best;
  }

  const RW_CACHE = typeof WeakMap !== 'undefined' ? new WeakMap() : null;          // the same upload is read by several parsers - open it once
  function readWorkbook(XLSX, data, fileName, opts) {
    if (RW_CACHE && !opts && data && typeof data === 'object') { const hit = RW_CACHE.get(data); if (hit && hit.fileName === fileName) return hit.wb; const wb0 = readWorkbookRaw(XLSX, data, fileName, opts); RW_CACHE.set(data, { fileName, wb: wb0 }); return wb0; }
    return readWorkbookRaw(XLSX, data, fileName, opts);
  }
  function readWorkbookRaw(XLSX, data, fileName, opts) {
    const wb = XLSX.read(data, Object.assign({ type: 'array', dense: true, cellDates: false, cellStyles: false, cellHTML: false }, opts || {}));
    const sheets = {};
    wb.SheetNames.forEach((name) => {
      const rows = rowsOf(XLSX, wb.Sheets[name]);
      const h = detectHeader(rows);
      const header = (rows[h] || []).map(S);
      const body = rows.slice(h + 1).filter((r) => r.some((c) => S(c) !== ''));
      sheets[name] = { name, headerRow: h, header, rows: body };
    });
    return { fileName, label: labelFromFile(fileName), sheetNames: wb.SheetNames.slice(), sheets };
  }

  function labelFromFile(fileName) {
    const base = S(fileName).replace(/\.[^.]+$/, '');
    const m = base.match(/^(.*?)[_\s-]+SoD/i);
    return S(m ? m[1] : base).replace(/_/g, ' / ');
  }

  // ---------------------------------------------------------------- classification
  function classify(wb) {
    const names = wb.sheetNames.map(lc);
    const hasKP = names.some((n) => n.includes('key pair'));
    const hasFn = names.some((n) => n.includes('function') || n.includes('annexure 1'));
    if (hasKP && hasFn) return 'register';
    for (const n of wb.sheetNames) {
      const h = wb.sheets[n].header.map(lc);
      if (h.some((x) => x.includes('role')) && h.some((x) => x === 'tcode' || x === 't-code' || x.includes('tcode') || x.includes('t-code'))) return 'sap';
    }
    return 'unknown';
  }

  // ---------------------------------------------------------------- feature selection (recommendations)
  // Each field: header patterns (+ weight) and an optional content profiler that scores sample values 0..1.
  const FIELD_SPECS = {
    functions: {
      sheet: [/annexure\s*1/i, /function/i],
      fields: {
        id: { label: 'Function ID', req: true, hdr: [[/^function\s*id$/i, 10], [/function.*id|func.*code/i, 6]], prof: 'fnid' },
        name: { label: 'Function name', req: true, hdr: [[/^function\s*name$/i, 10], [/function.*name|^name$/i, 5]] },
        module: { label: 'Module', hdr: [[/^module$/i, 10], [/module|menu/i, 6]] },
        type: { label: 'Function type', hdr: [[/function\s*type/i, 10], [/type/i, 3]] },
        givenTo: { label: 'Role access (Currently Given To)', req: true, hdr: [[/currently\s*given\s*to/i, 12], [/given\s*to|held\s*by|assigned\s*to/i, 6]], prof: 'roletext' },
        system: { label: 'System / application', hdr: [[/system\s*\(owner\)/i, 10], [/^application$|^system$/i, 8]] },
      },
    },
    keyPairs: {
      sheet: [/key\s*pair/i],
      fields: {
        riskId: { label: 'Risk ID', req: true, hdr: [[/^risk\s*id$/i, 12], [/risk.*id/i, 6]], prof: 'riskid' },
        desc: { label: 'Description', req: true, hdr: [[/^description$/i, 10], [/desc/i, 4]] },
        level: { label: 'Risk level', req: true, hdr: [[/risk\s*level|rating/i, 10]] },
        fnIds: { label: 'Function ID(s) – one side per row', req: true, hdr: [[/^function\s*id/i, 10], [/function/i, 4]], prof: 'fnref' },
      },
    },
    users: {
      sheet: [/user\s*list|user\s*extract|^users?$/i],
      fields: {
        userId: { label: 'User ID', req: true, hdr: [[/^user\s*id$|^employee\s*code$|^user\s*code$/i, 10], [/^email$/i, 7], [/user.*(id|code)|emp.*(code|id)/i, 6]], prof: 'unique' },
        name: { label: 'User name', hdr: [[/^name$|employee\s*name|^user\s*name$|^user$/i, 10], [/name/i, 4]] },
        status: { label: 'Status / active flag', hdr: [[/^status$|is\s*active|active\/inactive|^active$/i, 10], [/status|active/i, 5]] },
        role: { label: 'Role used for analysis', req: true, hdr: [[/role/i, 4], [/user\s*type/i, 4]], prof: 'rolematch' },
        sapId: { label: 'SAP user ID', hdr: [[/^sap\s*(user\s*)?id$/i, 12]] },
        sapRoles: { label: 'SAP roles held', hdr: [[/sap\s*roles\s*held/i, 12], [/sap\s*roles?(?!.*no\.)/i, 5]], prof: 'saproles' },
        regRisks: { label: 'Register: risk IDs flagged (for reconciliation)', hdr: [[/risk\s*ids.*(role|both)/i, 10], [/risk\s*ids/i, 5]] },
        appCol: { label: 'Application column', hdr: [[/^application$/i, 10]] },
        // shown on the user card of the Check access page (all optional)
        designation: { label: 'Designation / title', hdr: [[/^designation$|^(job\s*)?title$/i, 10], [/designation|title/i, 4]] },
        department: { label: 'Department', hdr: [[/^dep[a-z]*ment$|^dept$/i, 10], [/dep[a-z]*ment|dept|division/i, 4]] },
        email: { label: 'Email', hdr: [[/^e-?mail(\s*id)?$/i, 10], [/e-?mail/i, 5]] },
      },
    },
    inter: {
      sheet: [/inter\s*sap/i],
      fields: {
        riskId: { label: 'Risk ID', req: true, hdr: [[/^risk\s*id$/i, 12]], prof: 'riskid' },
        desc: { label: 'Description', hdr: [[/^description$/i, 10]] },
        level: { label: 'Risk level', hdr: [[/risk\s*level/i, 10]] },
        appFnIds: { label: 'Application function ID(s)', req: true, hdr: [[/function\s*id/i, 6]], prof: 'fnref' },
        sapFunction: { label: 'SAP function', hdr: [[/^sap\s*function$/i, 10], [/sap\s*fun/i, 4]] },
        tcodes: { label: 'SAP T-codes', req: true, hdr: [[/t-?codes?/i, 10]], prof: 'tcodes' },
        regUsers: { label: 'Register: users holding both', hdr: [[/users\s*holding\s*both/i, 10]] },
      },
    },
    sap: {
      sheet: [/sap\s*id|role|tcode/i],
      fields: {
        role: { label: 'SAP role name', req: true, hdr: [[/role\s*name/i, 10], [/role/i, 5]] },
        tcode: { label: 'T-code', req: true, hdr: [[/^t-?code$/i, 12], [/t-?code/i, 8]] },
        type: { label: 'Object type', hdr: [[/^type$/i, 8]] },
      },
    },
  };

  function headerScore(spec, h) {
    let s = 0;
    for (const [re, w] of spec.hdr || []) if (re.test(h)) s = Math.max(s, w);
    return s;
  }

  function sampleCol(sheet, idx, n) {
    const out = [];
    for (const r of sheet.rows) { const v = S(r[idx]); if (v) out.push(v); if (out.length >= (n || 300)) break; }
    return out;
  }

  // content profilers -> 0..1 and a short reason
  function profile(kind, values, ctx) {
    if (!values.length) return [0, 'column is empty'];
    const frac = (f) => values.filter(f).length / values.length;
    switch (kind) {
      case 'fnid': {
        const f = frac((v) => /^[A-Z]{2,8}[-_]?[A-Z]*\d{2,4}$|^[A-Z]{2,5}(-[A-Z0-9]{1,6}){1,3}$/i.test(v));
        const u = new Set(values).size / values.length;
        return [f * 0.7 + u * 0.3, `${Math.round(f * 100)}% look like function IDs, ${Math.round(u * 100)}% unique`];
      }
      case 'riskid': {
        const f = frac((v) => /^[A-Z]{2,5}\d{2,4}$/i.test(v));
        return [f, `${Math.round(f * 100)}% look like risk IDs`];
      }
      case 'fnref': {
        if (!ctx.fnIds || !ctx.fnIds.size) return [frac((v) => splitIds(v).length > 0) * 0.6, 'contains ID-like tokens'];
        const f = frac((v) => splitIds(v).some((t) => ctx.fnIds.has(t)));
        return [f, `${Math.round(f * 100)}% reference function IDs from the functions sheet`];
      }
      case 'roletext': {
        const f = frac((v) => /not assigned|automatic|\n|,|:|\(\d+ users?\)/i.test(v) || v.length < 60);
        return [f * 0.5, 'role / team text'];
      }
      case 'rolematch': {
        if (!ctx.roles || !ctx.roles.size) return [0.2, 'no role vocabulary to compare'];
        const f = frac((v) => ctx.roles.has(lc(v)));
        return [f, `${Math.round(f * 100)}% of values match roles in the functions sheet`];
      }
      case 'unique': {
        const u = new Set(values).size / values.length;
        return [u, `${Math.round(u * 100)}% unique`];
      }
      case 'saproles': {
        const f = frac((v) => /\bZ[A-Z]?_[A-Z]{2}_|SAP_/i.test(v));
        return [f, `${Math.round(f * 100)}% contain SAP role names`];
      }
      case 'tcodes': {
        const f = frac((v) => parseTcodes(v).length > 0);
        return [f, `${Math.round(f * 100)}% contain T-codes`];
      }
    }
    return [0, ''];
  }

  function recommendColumns(sheet, specGroup, ctx) {
    const result = {};
    const used = new Set();
    // order: required + profiled fields first so they claim the best columns
    const keys = Object.keys(specGroup.fields).sort((a, b) => (specGroup.fields[b].prof ? 1 : 0) - (specGroup.fields[a].prof ? 1 : 0));
    for (const key of keys) {
      const spec = specGroup.fields[key];
      let best = { col: -1, score: 0, reason: 'no matching column' };
      sheet.header.forEach((h, idx) => {
        if (!h) return;
        if (key === 'role' && /mapping|basis|no\.|risk|sap/i.test(h)) return; // helper columns, never the role itself
        if (key === 'name' && /function|role|reporting|cd\s*name|division/i.test(h) && specGroup === FIELD_SPECS.users) return;
        const hs = headerScore(spec, h);
        if (hs === 0) return;
        let score = hs, reason = `header "${h}"`;
        if (spec.prof) {
          const [p, why] = profile(spec.prof, sampleCol(sheet, idx), ctx);
          score = hs + p * 12;
          reason = `header "${h}"; ${why}`;
        }
        if (used.has(idx)) score -= 4;
        if (score > best.score) best = { col: idx, score, reason };
      });
      if (best.col >= 0) used.add(best.col);
      const conf = best.col < 0 ? 0 : Math.min(1, best.score / (spec.prof ? 20 : 10));
      result[key] = { col: best.col, header: best.col >= 0 ? sheet.header[best.col] : '', reason: best.reason, confidence: Math.round(conf * 100) };
    }
    return result;
  }

  function pickSheets(wb, re, exclude) {
    return wb.sheetNames.filter((n) => re.some((r) => r.test(n)) && !(exclude && exclude.test(n)));
  }

  // role vocabulary from "Currently Given To" so the user-list role column can be matched by content
  function roleVocabulary(sheet, givenToCol) {
    const set = new Set();
    if (givenToCol < 0) return set;
    for (const r of sheet.rows) for (const e of parseGivenTo(r[givenToCol])) set.add(lc(e.role));
    return set;
  }

  function recommend(wb) {
    const rec = { functions: null, keyPairs: null, users: [], inter: null, accessModel: 'roleText', notes: [] };
    // functions
    const fnSheet = pickSheets(wb, [/annexure\s*1/i])[0] || pickSheets(wb, [/function/i], /key|risk/i)[0];
    let fnIds = new Set(), roles = new Set(), modules = new Set();
    if (fnSheet) {
      const cols = recommendColumns(wb.sheets[fnSheet], FIELD_SPECS.functions, {});
      rec.functions = { sheet: fnSheet, cols };
      const sh = wb.sheets[fnSheet];
      if (cols.id.col >= 0) sh.rows.forEach((r) => { const v = S(r[cols.id.col]).toUpperCase(); if (v) fnIds.add(v); });
      roles = roleVocabulary(sh, cols.givenTo.col);
      if (cols.module.col >= 0) sh.rows.forEach((r) => { const v = S(r[cols.module.col]); if (v) modules.add(lc(v)); });
    }
    const kpSheet = pickSheets(wb, FIELD_SPECS.keyPairs.sheet)[0];
    if (kpSheet) rec.keyPairs = { sheet: kpSheet, cols: recommendColumns(wb.sheets[kpSheet], FIELD_SPECS.keyPairs, { fnIds }) };
    const itSheet = pickSheets(wb, FIELD_SPECS.inter.sheet)[0];
    if (itSheet) {
      const cols = recommendColumns(wb.sheets[itSheet], FIELD_SPECS.inter, { fnIds });
      // the application-side function ID is the "<App> Function ID" column, never the SAP one
      const sh = wb.sheets[itSheet];
      const appCol = sh.header.findIndex((h) => /function\s*id/i.test(h) && !/sap/i.test(h));
      if (appCol >= 0) cols.appFnIds = { col: appCol, header: sh.header[appCol], reason: `header "${sh.header[appCol]}" (application side, not SAP)`, confidence: 95 };
      rec.inter = { sheet: itSheet, cols };
    }
    // user lists: every user-list / extract sheet except "IDs not in ... user list"
    const userSheets = pickSheets(wb, FIELD_SPECS.users.sheet, /not\s+in|ids\s+not/i);
    for (const us of userSheets) {
      const sh = wb.sheets[us];
      const cols = recommendColumns(sh, FIELD_SPECS.users, { roles });
      // module-flag access (e.g. TEG): user columns named after function modules holding Yes/No
      const flagCols = sh.header.map((h, i) => ({ h, i })).filter(({ h, i }) => modules.has(lc(h)) && sampleCol(sh, i, 200).every((v) => /^(yes|no|y|n|true|false)$/i.test(v)));
      let accessModel = 'roleText';
      if (flagCols.length >= 2) {
        const roleHit = cols.role.col >= 0 ? profile('rolematch', sampleCol(sh, cols.role.col), { roles })[0] : 0;
        if (roleHit < 0.3) accessModel = 'moduleFlags';
      }
      rec.users.push({ sheet: us, cols, accessModel, flagCols: flagCols.map((f) => f.i) });
      if (accessModel === 'moduleFlags') rec.accessModel = 'moduleFlags';
    }
    if (rec.accessModel === 'moduleFlags') rec.notes.push('Access is given by module flags on the user list (Yes/No per module), so each user\'s "role" is their module profile.');
    return rec;
  }

  function recommendSap(wb) {
    const sheet = wb.sheetNames.find((n) => {
      const h = wb.sheets[n].header.map(lc);
      return h.some((x) => x.includes('role')) && h.some((x) => x.includes('tcode') || x.includes('t-code'));
    }) || wb.sheetNames[0];
    return { sheet, cols: recommendColumns(wb.sheets[sheet], FIELD_SPECS.sap, {}) };
  }

  // ---------------------------------------------------------------- role access text parsing
  // Handles:  "A, B, C" | lines "Role: permission" | "Role (12 users)" | "View only: Role" |
  //           "Held only by IDs not in AWL's user list: A, B" | "Not assigned" | "Automatic"
  function parseGivenTo(text) {
    const t = S(text);
    if (!t || /^(not assigned|none|nil|n\/a|-|—)$/i.test(t)) return [];
    const out = [];
    for (let line of t.split(/\r?\n/)) {
      line = S(line);
      if (!line || /^not assigned$/i.test(line)) continue;
      let m;
      if ((m = line.match(/^held only by .*?:\s*(.*)$/i))) {
        splitList(m[1]).forEach((r) => out.push({ role: r.replace(/[.…]+$/, ''), detail: '', source: 'Non-listed IDs only' }));
        continue;
      }
      if ((m = line.match(/^view only\s*:\s*(.*)$/i))) {
        splitList(m[1]).forEach((r) => out.push({ role: r, detail: 'View only', source: 'Function listing role' }));
        continue;
      }
      if (/^automatic$/i.test(line)) { out.push({ role: 'System (automatic)', detail: 'Automatic', source: 'System (automatic)' }); continue; }
      const ci = line.indexOf(':');
      if (ci > 0) {
        const role = S(line.slice(0, ci)), perm = S(line.slice(ci + 1));
        out.push({ role, detail: /not documented/i.test(perm) ? 'Not documented – confirm' : perm, source: 'Function listing role' });
        continue;
      }
      splitList(line).forEach((piece) => {
        const mm = piece.match(/^(.*?)\s*\((\d+)\s+users?\)\s*$/i);
        if (mm) out.push({ role: S(mm[1]), detail: `${mm[2]} users`, source: 'Function listing role' });
        else out.push({ role: piece, detail: '', source: 'Function listing role' });
      });
    }
    return out.filter((e) => e.role);
  }

  // ---------------------------------------------------------------- model building
  const DEFAULT_SETTINGS = {
    maxSides: 1,                                   // > this many sides held in one rule = ANOMALY
    multiRow: 'firstVsRest',                       // rules with 3+ rows: 'firstVsRest' = row 1 is one duty, later rows are alternative counter-duties; 'anyTwo' = any two rows
    nonHolding: ['View', 'Default display', 'View only'],
    sapCountCategories: SAP_CATEGORIES.slice(),    // SAP role categories whose T-codes count – every role that has T-codes (roles without T-codes never enter roleT)
    derivedInheritance: false,                     // ZD_x_y_ORG -> try master ZS_x_y
    excludeInactive: false,
    userLevel: true,                               // also test users across all their roles
    enrichSapById: true,                           // users without SAP roles: look them up by SAP ID in other loaded registers
  };

  function col(r, c) { return c === undefined || c === null || c < 0 ? '' : S(r[c]); }

  function buildRegister(wb, map, settings, regIndex) {
    const reg = { label: wb.label, fileName: wb.fileName, apps: [], functions: [], access: [], rules: [], users: [], inter: [], issues: [] };
    const nonHold = new Set(settings.nonHolding.map(lc));
    const userSheets = (map.users || []).filter((u) => u.include !== false);

    // app labels: one per user list (from its Application column), else the register label
    const sheetApp = {};
    userSheets.forEach((u) => {
      const sh = wb.sheets[u.sheet];
      let app = '';
      if (userSheets.length > 1 && u.cols.appCol && u.cols.appCol.col >= 0) {
        const cnt = {};
        sh.rows.forEach((r) => { const v = col(r, u.cols.appCol.col); if (v) cnt[v] = (cnt[v] || 0) + 1; });
        app = Object.keys(cnt).sort((a, b) => cnt[b] - cnt[a])[0] || '';
      }
      sheetApp[u.sheet] = app || (userSheets.length > 1 ? u.sheet.replace(/\s*user\s*(list|extract)\s*/i, '').trim() : reg.label);
    });
    const appLabels = uniq(Object.values(sheetApp));
    if (!appLabels.length) appLabels.push(reg.label);
    reg.apps = appLabels;
    const appFor = (system) => {
      const s = lc(system);
      return appLabels.find((a) => lc(a) === s) || appLabels.find((a) => s && (s.includes(lc(a)) || lc(a).includes(s))) || appLabels[0];
    };

    // functions + role access
    const fnById = {};
    if (map.functions) {
      const sh = wb.sheets[map.functions.sheet], c = map.functions.cols;
      sh.rows.forEach((r) => {
        const id = col(r, c.id.col).toUpperCase();
        if (!id || isNoteRow(id) || !ID_TOKEN.test(id) || !/\d|-/.test(id)) return;
        const fn = { app: appLabels.length > 1 ? appFor(col(r, c.system && c.system.col)) : appLabels[0], id, name: col(r, c.name.col), module: col(r, c.module && c.module.col), type: col(r, c.type && c.type.col), givenTo: col(r, c.givenTo && c.givenTo.col) };
        if (fnById[id]) return;
        fnById[id] = fn; reg.functions.push(fn);
        if (map.accessModel !== 'moduleFlags') {
          for (const e of parseGivenTo(fn.givenTo)) {
            reg.access.push({ app: fn.app, fnId: id, fnName: fn.name, role: e.role, detail: e.detail, source: e.source, holds: !nonHold.has(lc(e.detail)) });
          }
        }
      });
    }

    // key pair rules – each row of a risk is one side; several IDs on a row are alternatives
    if (map.keyPairs) {
      const sh = wb.sheets[map.keyPairs.sheet], c = map.keyPairs.cols;
      const byId = {};
      sh.rows.forEach((r) => {
        const rid = col(r, c.riskId.col).toUpperCase();
        if (!rid || isNoteRow(rid)) return;
        const ids = splitIds(col(r, c.fnIds.col));
        if (!ids.length) return;
        if (!byId[rid]) { byId[rid] = { app: '', riskId: rid, desc: col(r, c.desc.col), level: col(r, c.level.col), sides: [] }; reg.rules.push(byId[rid]); }
        byId[rid].sides.push(ids);
      });
      reg.rules.forEach((rule) => {
        const apps = uniq(rule.sides.flat().map((f) => (fnById[f] ? fnById[f].app : null)).filter(Boolean));
        rule.apps = apps.length ? apps : [appLabels[0]];
        rule.app = rule.apps[0];
        rule.crossApp = rule.apps.length > 1;
        rule.missing = rule.sides.flat().filter((f) => !fnById[f]);
        if (rule.missing.length) reg.issues.push({ type: 'Rule references unknown function', app: rule.app, item: rule.riskId, detail: rule.missing.join(', ') + ' not in the functions sheet' });
        if (rule.sides.length < 2) reg.issues.push({ type: 'Rule has one side only', app: rule.app, item: rule.riskId, detail: 'A key pair needs at least two rows (sides)' });
        if (rule.crossApp) reg.issues.push({ type: 'Rule spans two applications', app: rule.apps.join(' ↔ '), item: rule.riskId, detail: 'No single role exists in both systems – only testable by matching the same person across both user lists' });
      });
    }

    // users
    for (const u of userSheets) {
      const sh = wb.sheets[u.sheet], c = u.cols, app = sheetApp[u.sheet];
      const flagCols = (u.flagCols || []).map((i) => ({ i, module: sh.header[i] }));
      const moduleModel = map.accessModel === 'moduleFlags' && flagCols.length > 0;
      const seen = new Set();
      sh.rows.forEach((r) => {
        const userId = col(r, c.userId.col);
        if (!userId || isNoteRow(userId)) return;
        let role = col(r, c.role && c.role.col);
        let modules = [];
        if (moduleModel) {
          modules = flagCols.filter((f) => /^(yes|y|true)$/i.test(col(r, f.i))).map((f) => f.module);
          role = modules.length ? modules.join(' + ') : 'No module access';
        }
        const key = app + '|' + lc(userId) + '|' + lc(role);
        if (seen.has(key)) return;
        seen.add(key);
        const sapRolesTxt = col(r, c.sapRoles && c.sapRoles.col);
        let sapId = col(r, c.sapId && c.sapId.col);
        if (!sapId && !(c.sapId && c.sapId.col >= 0)) sapId = userId.replace(/@.*$/, '');
        if (/not matched|^n\/?a$|^none$/i.test(sapId)) sapId = '';
        reg.users.push({
          app, sheet: u.sheet, userId, name: col(r, c.name && c.name.col) || userId, status: col(r, c.status && c.status.col),
          designation: col(r, c.designation && c.designation.col), department: col(r, c.department && c.department.col), email: col(r, c.email && c.email.col) || (/@/.test(userId) ? userId : ''),
          active: activeFlag(col(r, c.status && c.status.col)), role, modules,
          sapIds: splitList(sapId), sapRoles: c.sapRoles && c.sapRoles.col >= 0 ? splitList(sapRolesTxt) : null,
          sapRolesSource: c.sapRoles && c.sapRoles.col >= 0 ? 'Own user list' : 'None', regRisks: c.regRisks && c.regRisks.col >= 0 ? splitIds(col(r, c.regRisks.col)) : null,
        });
      });
      // module-flag access: build the role access map from the profiles actually present
      if (moduleModel) {
        const profiles = uniq(reg.users.filter((x) => x.sheet === u.sheet).map((x) => x.role));
        const userByRole = {};
        reg.users.filter((x) => x.sheet === u.sheet).forEach((x) => (userByRole[x.role] = x.modules));
        for (const p of profiles) {
          const mods = new Set(userByRole[p].map(lc));
          reg.functions.filter((f) => f.app === app && mods.has(lc(f.module))).forEach((f) =>
            reg.access.push({ app, fnId: f.id, fnName: f.name, role: p, detail: `Module: ${f.module} = Yes`, source: 'Module profile (user flags)', holds: true }));
        }
      }
    }

    // inter SAP rules
    if (map.inter) {
      const sh = wb.sheets[map.inter.sheet], c = map.inter.cols;
      let n = 0;
      const prefix = reg.label.replace(/[^A-Za-z]/g, '').slice(0, 3).toUpperCase();
      sh.rows.forEach((r) => {
        const rid = col(r, c.riskId.col).toUpperCase();
        if (!rid || isNoteRow(rid) || !/\d/.test(rid)) return;
        const fnIds = splitIds(col(r, c.appFnIds.col));
        const tcodes = parseTcodes(col(r, c.tcodes.col));
        if (!fnIds.length && !tcodes.length) return;
        n++;
        const apps = uniq(fnIds.map((f) => (fnById[f] ? fnById[f].app : null)).filter(Boolean));
        reg.inter.push({ key: `${prefix}-I${String(n).padStart(2, '0')}`, app: apps[0] || appLabels[0], riskId: rid, desc: col(r, c.desc && c.desc.col), level: col(r, c.level && c.level.col), fnIds, sapFunction: col(r, c.sapFunction && c.sapFunction.col), tcodes, tcodeText: col(r, c.tcodes.col), regUsers: col(r, c.regUsers && c.regUsers.col) });
      });
    }

    // data quality: user roles with no function listing
    const accessRoles = new Set(reg.access.map((a) => a.app + '|' + lc(a.role)));
    const missingRoles = {};
    reg.users.forEach((u) => { if (u.role && u.role !== 'No module access' && !accessRoles.has(u.app + '|' + lc(u.role))) missingRoles[u.app + '|' + u.role] = (missingRoles[u.app + '|' + u.role] || 0) + 1; });
    Object.entries(missingRoles).forEach(([k, n]) => { const [app, role] = k.split('|'); reg.issues.push({ type: 'User role not in function listing', app, item: role, detail: `${n} user row(s) – functions unknown, cannot be assessed` }); });
    const noRole = reg.users.filter((u) => !u.role).length;
    if (noRole) reg.issues.push({ type: 'Users without a role', app: appLabels.join(', '), item: `${noRole} user row(s)`, detail: 'Role column empty – not assessed' });
    return reg;
  }

  function buildSap(wb, map) {
    const sh = wb.sheets[map.sheet], c = map.cols;
    const roleT = new Map();
    for (const r of sh.rows) {
      const role = S(r[c.role.col]).toUpperCase(), t = S(r[c.tcode.col]).toUpperCase();
      if (!role || !t) continue;
      if (c.type && c.type.col >= 0) { const ty = S(r[c.type.col]).toUpperCase(); if (ty && !/^(TR|T|TCODE|TRANSACTION)$/.test(ty)) continue; }
      let set = roleT.get(role);
      if (!set) { set = new Set(); roleT.set(role, set); }
      set.add(t);
    }
    return { fileName: wb.fileName, rows: sh.rows.length, roleT };
  }

  function buildModel(registers, sap, settings) {
    settings = Object.assign({}, DEFAULT_SETTINGS, settings || {});
    const regs = registers.map((r, i) => buildRegister(r.wb, r.map, settings, i));
    const model = { settings, registers: regs, sap, apps: [], functions: [], access: [], rules: [], users: [], inter: [], issues: [] };
    regs.forEach((r) => {
      model.apps.push(...r.apps); model.functions.push(...r.functions); model.access.push(...r.access);
      model.rules.push(...r.rules); model.users.push(...r.users); model.inter.push(...r.inter); model.issues.push(...r.issues);
    });
    // SAP-ID index across all loaded user lists (lets e.g. TEG users borrow SAP roles listed in Ariba / Sauda)
    const bySapId = new Map();
    model.users.forEach((u) => {
      if (!u.sapRoles || !u.sapRoles.length) return;
      u.sapIds.forEach((id) => {
        const e = bySapId.get(lc(id));
        if (!e) bySapId.set(lc(id), { roles: u.sapRoles.slice(), apps: [u.app] });
        else { u.sapRoles.forEach((r) => { if (!e.roles.includes(r)) e.roles.push(r); }); if (!e.apps.includes(u.app)) e.apps.push(u.app); }
      });
    });
    model.users.forEach((u) => {
      if (u.sapRoles === null && settings.enrichSapById && u.sapIds.length) {
        const found = u.sapIds.map((id) => bySapId.get(lc(id))).filter(Boolean);
        if (found.length) { u.sapRoles = uniq(found.flatMap((f) => f.roles)); u.sapRolesSource = 'Looked up by SAP ID in ' + uniq(found.flatMap((f) => f.apps)).join(', ') + ' user list'; }
      }
    });
    model.apps = uniq(model.apps);
    applyRoleOverlay(model, settings.roleOverlay || []);      // roles + functions imported by the Admin (Settings → Roles & functions import)
    applyCustomFunctions(model, settings.customFunctions || []);
    applyCustomRisks(model, settings.customRisks || []);
    return model;
  }

  function applyCustomFunctions(model, customFunctions) {
    if (!Array.isArray(customFunctions) || !customFunctions.length) return;
    const nonHold = new Set(model.settings.nonHolding.map(lc));
    const moduleApps = new Set(model.access.filter((a) => a.source === 'Module profile (user flags)').map((a) => lc(a.app)));
    for (const cf of customFunctions) {
      if (!cf || !cf.id) continue;
      const id = S(cf.id).toUpperCase();
      if (!id || !ID_TOKEN.test(id)) continue;
      const app = S(cf.app) || model.apps[0] || 'Custom';
      const name = S(cf.name) || id;
      const mod = S(cf.module);
      const givenTo = S(cf.givenTo);
      if (!model.apps.includes(app)) model.apps.push(app);
      const existingFn = model.functions.find((f) => f.id === id);
      if (existingFn) {
        existingFn.app = app;
        existingFn.name = name;
        if (mod) existingFn.module = mod;
        if (givenTo) existingFn.givenTo = givenTo;
      } else {
        model.functions.push({ app, id, name, module: mod, type: 'Custom', givenTo, custom: true });
      }
      if (givenTo && !moduleApps.has(lc(app))) {
        for (const e of parseGivenTo(givenTo)) {
          model.access.push({ app, fnId: id, fnName: name, role: e.role, detail: e.detail, source: 'Custom function', holds: !nonHold.has(lc(e.detail)) });
        }
      }
    }
    model.apps = uniq(model.apps);
  }

  function applyCustomRisks(model, customRisks) {
    if (!Array.isArray(customRisks) || !customRisks.length) return;
    const fnById = {};
    model.functions.forEach((f) => (fnById[f.id] = f));
    let custInter = 0;
    for (const cr of customRisks) {
      if (!cr || !cr.riskId) continue;
      const riskId = S(cr.riskId).toUpperCase();
      const desc = S(cr.desc);
      const level = S(cr.level) || 'Medium';
      if (cr.kind === 'inter') {
        const fnIds = uniq((Array.isArray(cr.fnIds) ? cr.fnIds : splitIds(cr.fnIds)).map((f) => S(f).toUpperCase()).filter(Boolean));
        const tcodes = uniq((Array.isArray(cr.tcodes) ? cr.tcodes : parseCustomTcodes(cr.tcodes)).map((t) => S(t).toUpperCase()).filter(Boolean));
        if (!fnIds.length || !tcodes.length) continue;
        const apps = uniq(fnIds.map((f) => (fnById[f] ? fnById[f].app : null)).filter(Boolean));
        const app = apps[0] || S(cr.app) || model.apps[0] || 'Custom';
        const existingIdx = model.inter.findIndex((r) => r.riskId === riskId && lc(r.app) === lc(app));
        const entry = {
          key: `CUST-I${String(++custInter).padStart(2, '0')}`,
          app,
          riskId,
          desc,
          level,
          fnIds,
          sapFunction: S(cr.sapFunction),
          tcodes,
          tcodeText: tcodes.join(', '),
          regUsers: '',
          custom: true,
        };
        if (existingIdx >= 0) model.inter[existingIdx] = entry;
        else model.inter.push(entry);
        const missing = fnIds.filter((f) => !fnById[f]);
        if (missing.length) model.issues.push({ type: 'Custom risk references unknown function', app, item: riskId, detail: missing.join(', ') + ' not in loaded functions' });
      } else {
        const rawSides = Array.isArray(cr.sides) ? cr.sides : [];
        const sides = rawSides.map((s) => uniq((Array.isArray(s) ? s : splitIds(s)).map((f) => S(f).toUpperCase()).filter(Boolean))).filter((s) => s.length);
        if (sides.length < 2) continue;
        const apps = uniq(sides.flat().map((f) => (fnById[f] ? fnById[f].app : null)).filter(Boolean));
        const ruleApps = apps.length ? apps : [S(cr.app) || model.apps[0] || 'Custom'];
        const entry = {
          app: ruleApps[0],
          apps: ruleApps,
          crossApp: ruleApps.length > 1,
          riskId,
          desc,
          level,
          sides,
          missing: sides.flat().filter((f) => !fnById[f]),
          custom: true,
        };
        const existingIdx = model.rules.findIndex((r) => r.riskId === riskId);
        if (existingIdx >= 0) model.rules[existingIdx] = entry;
        else model.rules.push(entry);
        if (entry.missing.length) model.issues.push({ type: 'Custom risk references unknown function', app: entry.app, item: riskId, detail: entry.missing.join(', ') + ' not in loaded functions' });
      }
    }
  }

  function parseCustomRisksWorkbook(XLSX, data, fileName, sheetOk) {
    const wb = readWorkbook(XLSX, data, fileName);
    const risks = [], functions = [], warnings = [];
    const findCol = (hdr, res) => {
      for (const re of res) {
        const idx = hdr.findIndex((h) => re.test(h));
        if (idx >= 0) return idx;
      }
      return -1;
    };
    for (const name of wb.sheetNames) {
      if (/^(document\s*info|risk\s*rating|instructions?|notes?|readme)/i.test(name)) continue;
      if (sheetOk && !sheetOk(name)) continue;
      const sh = wb.sheets[name];
      if (!sh || !sh.header.length || !sh.rows.length) continue;
      const hdr = sh.header;
      const ridCol = findCol(hdr, [/^risk\s*id$/i, /risk.*id/i]);
      const fnColDirect = findCol(hdr, [/^function\s*id$/i, /function.*id|func.*code/i]);
      const givenCol = findCol(hdr, [/currently\s*given\s*to/i, /given\s*to|roles?/i]);
      const isFnSheet = (/function/i.test(name) && !/risk|key\s*pair|inter/i.test(name)) || (ridCol < 0 && fnColDirect >= 0 && givenCol >= 0);
      if (isFnSheet) {
        if (fnColDirect < 0) {
          warnings.push(`Sheet "${name}": missing Function ID column.`);
          continue;
        }
        const appCol = findCol(hdr, [/^application$/i, /^system/i, /app/i]);
        const fnNameCol = findCol(hdr, [/^function\s*name$/i, /^name$/i, /desc/i]);
        const modCol = findCol(hdr, [/^module$/i, /module|menu/i]);
        sh.rows.forEach((r) => {
          const id = col(r, fnColDirect).toUpperCase();
          if (!id || isNoteRow(id) || !ID_TOKEN.test(id)) return;
          functions.push({
            id,
            app: col(r, appCol),
            name: col(r, fnNameCol) || id,
            module: col(r, modCol),
            givenTo: col(r, givenCol),
          });
        });
        continue;
      }
      if (ridCol < 0) continue;
      const descCol = findCol(hdr, [/^description$/i, /desc/i]);
      const lvlCol = findCol(hdr, [/risk\s*level/i, /level|rating|severity/i]);
      const typeCol = findCol(hdr, [/^(risk\s*)?type$/i, /^kind$/i]);
      const tcodeCol = findCol(hdr, [/sap\s*t-?codes?/i, /t-?codes?/i]);
      const sapFnCol = findCol(hdr, [/sap\s*fun/i]);
      const s1Col = findCol(hdr, [/^side\s*1/i, /^function\s*(id\s*)?1$/i, /^fn\s*1$/i]);
      const s2Col = findCol(hdr, [/^side\s*2/i, /^function\s*(id\s*)?2$/i, /^fn\s*2$/i]);
      const s3Col = findCol(hdr, [/^side\s*3/i, /^function\s*(id\s*)?3$/i, /^fn\s*3$/i]);
      const fnSingleCol = findCol(hdr, [/^(app(lication)?\s*)?function\s*id/i, /^function$/i]);

      const isInterSheet = /inter/i.test(name) || (tcodeCol >= 0 && s2Col < 0);
      if (isInterSheet) {
        const appFnCol = fnSingleCol >= 0 ? fnSingleCol : s1Col;
        if (appFnCol < 0 || tcodeCol < 0) {
          warnings.push(`Sheet "${name}": missing Application Function ID or SAP T-codes column.`);
          continue;
        }
        sh.rows.forEach((r) => {
          const riskId = col(r, ridCol).toUpperCase();
          if (!riskId || isNoteRow(riskId)) return;
          const fnIds = splitIds(col(r, appFnCol));
          const tcodes = parseCustomTcodes(col(r, tcodeCol));
          if (!fnIds.length || !tcodes.length) {
            warnings.push(`Row ${riskId} in "${name}": skipped (requires both application function ID(s) and SAP T-code(s)).`);
            return;
          }
          risks.push({
            kind: 'inter',
            riskId,
            desc: col(r, descCol) || `${riskId} (Custom Inter-SAP risk)`,
            level: col(r, lvlCol) || 'Medium',
            fnIds,
            sapFunction: col(r, sapFnCol),
            tcodes,
          });
        });
      } else if (s1Col >= 0 && s2Col >= 0) {
        // Wide single-row format (optionally mixed with Inter rows if Type / SAP T-codes present)
        sh.rows.forEach((r) => {
          const riskId = col(r, ridCol).toUpperCase();
          if (!riskId || isNoteRow(riskId)) return;
          const ty = lc(col(r, typeCol));
          const rowTcodes = tcodeCol >= 0 ? parseCustomTcodes(col(r, tcodeCol)) : [];
          if (/inter|sap/.test(ty) || rowTcodes.length > 0) {
            const fnIds = splitIds(col(r, s1Col) || col(r, fnSingleCol));
            if (!fnIds.length || !rowTcodes.length) {
              warnings.push(`Row ${riskId} in "${name}": skipped Inter-SAP row (missing function ID or T-code).`);
              return;
            }
            risks.push({
              kind: 'inter',
              riskId,
              desc: col(r, descCol) || `${riskId} (Custom Inter-SAP risk)`,
              level: col(r, lvlCol) || 'Medium',
              fnIds,
              sapFunction: col(r, sapFnCol),
              tcodes: rowTcodes,
            });
            return;
          }
          const sides = [s1Col, s2Col, s3Col].filter((c) => c >= 0).map((c) => splitIds(col(r, c))).filter((s) => s.length);
          if (sides.length < 2) {
            warnings.push(`Row ${riskId} in "${name}": skipped (needs valid Function IDs in both Side 1 and Side 2).`);
            return;
          }
          risks.push({
            kind: 'intra',
            riskId,
            desc: col(r, descCol) || `${riskId} (Custom risk)`,
            level: col(r, lvlCol) || 'Medium',
            sides,
          });
        });
      } else if (fnSingleCol >= 0) {
        // Key-Pairs multi-row format
        const byId = new Map();
        sh.rows.forEach((r) => {
          const riskId = col(r, ridCol).toUpperCase();
          if (!riskId || isNoteRow(riskId)) return;
          const ids = splitIds(col(r, fnSingleCol));
          if (!ids.length) return;
          if (!byId.has(riskId)) byId.set(riskId, { kind: 'intra', riskId, desc: col(r, descCol) || `${riskId} (Custom risk)`, level: col(r, lvlCol) || 'Medium', sides: [] });
          byId.get(riskId).sides.push(ids);
        });
        for (const item of byId.values()) {
          if (item.sides.length < 2) warnings.push(`Risk ${item.riskId} in "${name}": skipped (Key Pairs format needs at least 2 rows).`);
          else risks.push(item);
        }
      } else {
        warnings.push(`Sheet "${name}": could not find Function ID / Side 1 & Side 2 columns.`);
      }
    }
    return { risks, functions, warnings, fileName };
  }


  // ---- a register file also carries the conflict rules (the "SoD flag": a Risk ID against the functions that must not be held together).
  //   Returns the rules that are NOT loaded yet.  Rules whose Risk ID is already loaded are counted, not re-added; cross-system (SAP) rows are not read here.
  function parseRegisterRules(XLSX, data, fileName, model) {
    // The registers list every risk on "Application Risk (Intra)", but the rules the review kept are on "Key Pairs" - that is the sheet the app uses, so it is the one read here.
    let res, names = []; try { names = readWorkbook(XLSX, data, fileName).sheetNames; } catch (e) { return { rules: [], already: 0, inter: 0 }; }
    const kp = names.some((n) => /key\s*pair/i.test(n));
    try { res = parseCustomRisksWorkbook(XLSX, data, fileName, kp ? (n) => /key\s*pair/i.test(n) : (n) => !/inter/i.test(n)); } catch (e) { return { rules: [], already: 0, inter: 0 }; }
    const have = new Set(model.rules.map((r) => r.riskId)), seen = new Set(), rules = [], inter = new Set(); let already = 0;
    for (const r of res.risks) {
      if (r.kind !== 'intra') { inter.add(r.riskId); continue; }
      if (seen.has(r.riskId)) continue; seen.add(r.riskId);                       // the same risk is often listed on two sheets
      const sides = [], k = new Set();
      for (const sd of r.sides) { const j = sd.join(','); if (!k.has(j)) { k.add(j); sides.push(sd); } }
      if (sides.length < 2) continue;
      if (have.has(r.riskId)) { already++; continue; }
      rules.push({ kind: 'intra', riskId: r.riskId, desc: r.desc, level: r.level, sides });
    }
    return { rules, already, inter: names.filter((n) => /inter/i.test(n)).length };
  }

  // ---------------------------------------------------------------- admin role / function import (the "overlay")
  // overlay = [{ app, role, mode: 'append' | 'replace', fns: [{ id, name, detail }], file, at }]
  // It is applied on top of the registers.  'append' adds the functions a role does not have yet and never removes anything;
  // 'replace' makes the role hold exactly the listed functions.  A function a role already has is never added twice.
  const accessKey = (app, role) => app + '|' + lc(role);
  function moduleAppsOf(model) { return new Set(model.access.filter((a) => a.source === 'Module profile (user flags)').map((a) => a.app)); }

  function applyRoleOverlay(model, overlay) {
    if (!Array.isArray(overlay) || !overlay.length) return;
    const nonHold = new Set(model.settings.nonHolding.map(lc));
    const fnById = new Map(model.functions.map((f) => [f.id, f]));
    const spelling = new Map();                                   // the role spelling the registers already use
    model.access.forEach((a) => { const k = accessKey(a.app, a.role); if (!spelling.has(k)) spelling.set(k, a.role); });
    const seen = new Set(model.access.map((a) => accessKey(a.app, a.role) + '|' + a.fnId));
    const unknown = new Set();
    const moduleApps = moduleAppsOf(model);
    for (const d of overlay) {
      const k = accessKey(d.app, d.role);
      if (moduleApps.has(d.app)) {                                  // TEG: add the functions to the module (or create the module)
        const mod = model.functions.find((f) => f.app === d.app && lc(f.module) === lc(d.role));
        for (const f of d.fns || []) {
          const id = S(f.id).toUpperCase(); if (!id) continue;
          const known = fnById.get(id);
          if (!known) { const nf = { app: d.app, id, name: S(f.name), module: mod ? mod.module : d.role, type: '', givenTo: '' }; model.functions.push(nf); fnById.set(id, nf); unknown.add(id); }
          else if (!known.module && known.app === d.app) known.module = mod ? mod.module : d.role;
        }
        continue;
      }
      if (d.mode === 'replace') {
        model.access = model.access.filter((a) => accessKey(a.app, a.role) !== k);
        for (const s of Array.from(seen)) if (s.startsWith(k + '|')) seen.delete(s);
      }
      if (!spelling.has(k)) spelling.set(k, d.role);
      for (const f of d.fns || []) {
        const id = S(f.id).toUpperCase(), sk = k + '|' + id;
        if (!id || seen.has(sk)) continue;
        seen.add(sk);
        const known = fnById.get(id);
        if (!known) { const nf = { app: d.app, id, name: S(f.name), module: '', type: '', givenTo: '' }; model.functions.push(nf); fnById.set(id, nf); unknown.add(id); }
        model.access.push({ app: d.app, fnId: id, fnName: (known && known.name) || S(f.name), role: spelling.get(k), detail: S(f.detail), source: 'Imported role access', holds: !nonHold.has(lc(f.detail)) });
      }
      if (!model.apps.includes(d.app)) model.apps.push(d.app);
    }
    model.apps = uniq(model.apps);
    if (unknown.size) model.issues.push({ type: 'Imported function not in the registers', app: '', item: Array.from(unknown).sort().join(', '), detail: 'Imported roles use these Function IDs but no register defines them, so no risk rule can match them.' });
    // a user-list role that the import now defines is no longer a data-quality problem
    const have = new Set(model.access.map((a) => accessKey(a.app, a.role)));
    model.issues = model.issues.filter((i) => !(i.type === 'User role not in function listing' && have.has(accessKey(i.app, i.item))));
  }

  // ---- read an import file.  Two layouts are understood:
  //   flat  : Application | Role | Function ID | [Function Name] | [Access]            (one row per role + function)
  //   wide  : Function ID | [Function Name] | Currently Given To | [Application]       (same as the register's Annexure 1)
  // defaultApp is used for rows that have no Application.
  const IMPORT_COLS = {
    app: [/^application$/i, /^system$/i, /^app(lication)?\b/i],
    role: [/^role(\s*name)?$/i, /^role\b/i],
    fn: [/^function\s*id$/i, /function.*id|func.*code/i],
    fnName: [/^function\s*name$/i, /function.*name/i],
    detail: [/^access(\s*(level|type))?$/i, /permission|access\s*level|detail/i],
    givenTo: [/currently\s*given\s*to/i, /given\s*to/i],
  };
  function parseRoleImportWorkbook(XLSX, data, fileName, defaultApp, knownApps) {
    const wb = readWorkbook(XLSX, data, fileName);
    // The registers name the application in different ways: an "Application" column (Ariba), "System (owner)" (Sauda, TWMS, Trezix, "TWMS (Web)", DMS/IVY),
    // or nowhere (the file name is then the application).  A value that is not one of the loaded applications (e.g. "SAP") falls back to the file's application.
    const known = knownApps || [];
    const resolveApp = (v) => { const t = lc(S(v)); if (!t) return ''; return known.find((a) => lc(a) === t) || known.find((a) => t.startsWith(lc(a) + ' ') || t.startsWith(lc(a) + '(')) || ''; };
    const labelApp = resolveApp(wb.label);
    const rows = [], warnings = []; let sheetsUsed = 0, skipped = 0;
    for (const name of wb.sheetNames) {
      const sh = wb.sheets[name], c = {};
      Object.entries(IMPORT_COLS).forEach(([k, res]) => { c[k] = -1; for (const re of res) { const i = sh.header.findIndex((h) => re.test(S(h))); if (i >= 0) { c[k] = i; break; } } });
      const wide = c.givenTo >= 0 && c.fn >= 0;
      // module-style sheet (TEG): no role column, the "Menu / Module" column names what gives the functions
      if (c.role < 0 && !wide && !sh.header.some((h) => /^risk\s*id$/i.test(S(h)))) { const mi = sh.header.findIndex((h) => /^(menu\s*\/\s*)?module$/i.test(S(h))); if (mi >= 0) c.role = mi; }
      if (c.fn < 0 || (c.role < 0 && !wide)) continue;
      if (c.app < 0) { const si = sh.header.findIndex((h) => /^system(\s*\(owner\))?$/i.test(S(h))); if (si >= 0) c.app = si; }
      sheetsUsed++;
      sh.rows.forEach((r, i) => {
        const raw = col(r, c.app), line = sh.headerRow + i + 2, fnCell = col(r, c.fn);
        let app = resolveApp(raw) || (raw && lc(raw) !== 'sap' && (!(wide && sh.header.some((h) => /^system/i.test(S(h))) && !/application/i.test(S(sh.header[c.app]))) || !labelApp) ? raw : '') || labelApp || S(defaultApp) || '';
        if (!fnCell || isNoteRow(fnCell)) { if (fnCell) skipped++; return; }
        const ids = splitIds(fnCell), fnName = col(r, c.fnName);
        if (!ids.length) { skipped++; return; }
        const pairs = wide ? parseGivenTo(col(r, c.givenTo)).map((e) => ({ role: e.role, detail: e.detail })) : [{ role: col(r, c.role), detail: col(r, c.detail) }];
        pairs.forEach((p) => {
          if (!p.role) { skipped++; return; }
          if (!app) { skipped++; return; }
          ids.forEach((id) => rows.push({ app, role: p.role, fnId: id, fnName, detail: p.detail, line, sheet: name }));
        });
      });
    }
    if (!sheetsUsed) warnings.push('No sheet in this file lists functions against roles. A sheet needs a "Function ID" column and a "Role" column (or "Currently Given To", or "Module" for module-based applications).');
    return { rows, warnings, fileName, skipped, sheetsUsed, sheets: wb.sheetNames.length };
  }

  // ---- compare an import with what the model holds today.  One entry per application + role.
  //   status : 'new' (role unknown today) | 'changed' (differs from today) | 'same' (nothing to add)
  //   added  : functions only in the file     removed : functions today that the file does not list
  function diffRoleImport(model, rows) {
    const apps = new Map(model.apps.map((a) => [lc(a), a]));
    const moduleApps = moduleAppsOf(model);
    const fnById = new Map(model.functions.map((f) => [f.id, f]));
    const today = new Map(), spelling = new Map();
    for (const a of model.access) {                                // every link, view-only ones too
      const k = accessKey(a.app, a.role);
      if (!today.has(k)) { today.set(k, new Map()); spelling.set(k, a.role); }
      if (!today.get(k).has(a.fnId)) today.get(k).set(a.fnId, a.detail || '');
    }
    // module-based applications (TEG): a module "gives" every function listed under it in the register
    for (const f of model.functions) if (moduleApps.has(f.app) && f.module) {
      const k = accessKey(f.app, f.module);
      if (!today.has(k)) { today.set(k, new Map()); spelling.set(k, f.module); }
      if (!today.get(k).has(f.id)) today.get(k).set(f.id, '');
    }
    const groups = new Map(); let duplicates = 0; const conflictsInFile = [];
    for (const r of rows) {
      const app = apps.get(lc(r.app)) || S(r.app), role = S(r.role), id = S(r.fnId).toUpperCase();
      const k = accessKey(app, role);
      if (!groups.has(k)) groups.set(k, { app, role, fns: new Map() });
      const g = groups.get(k);
      if (g.fns.has(id)) {
        duplicates++;
        if (lc(g.fns.get(id).detail) !== lc(r.detail)) conflictsInFile.push(`${app} › ${role} › ${id} appears twice with different access ("${g.fns.get(id).detail}" and "${S(r.detail)}"); the first one is used.`);
        continue;
      }
      g.fns.set(id, { id, name: S(r.fnName), detail: S(r.detail) });
    }
    const nameOf = (id) => (fnById.get(id) || {}).name || '';
    const entries = [];
    for (const [k, g] of groups) {
      const ex = today.get(k) || new Map(), inc = g.fns;
      const moduleApp = moduleApps.has(g.app);
      // a function that already sits under another module cannot be moved by an import
      const otherModule = moduleApp ? [...inc.keys()].filter((id) => fnById.has(id) && fnById.get(id).app === g.app && fnById.get(id).module && lc(fnById.get(id).module) !== lc(g.role)) : [];
      const added = [...inc.keys()].filter((id) => !ex.has(id) && !otherModule.includes(id));
      const removed = [...ex.keys()].filter((id) => !inc.has(id));
      const same = [...inc.keys()].filter((id) => ex.has(id));
      const levelChanged = same.filter((id) => S(inc.get(id).detail) && lc(inc.get(id).detail) !== lc(ex.get(id))).map((id) => ({ id, from: ex.get(id), to: inc.get(id).detail }));
      const exists = spelling.has(k);
      const status = !exists ? 'new' : (added.length || removed.length || levelChanged.length) ? 'changed' : 'same';
      entries.push({
        app: g.app, role: spelling.get(k) || g.role, fileRole: g.role, spellingDiffers: exists && spelling.get(k) !== g.role,
        status, newApp: !apps.has(lc(g.app)), moduleApp, otherModule: otherModule.map((id) => `${id} (${fnById.get(id).module})`),
        existing: [...ex].map(([id, detail]) => ({ id, name: nameOf(id), detail })),
        incoming: [...inc.values()].map((f) => ({ id: f.id, name: f.name || nameOf(f.id), detail: f.detail })),
        added, removed, same, levelChanged,
        unknownFns: [...inc.keys()].filter((id) => !fnById.has(id)),
        foreignFns: [...inc.keys()].filter((id) => fnById.has(id) && fnById.get(id).app !== g.app),
        action: status === 'same' ? 'skip' : 'append',      // default: only add what is missing, never remove
      });
    }
    const rank = { changed: 0, new: 1, same: 2 };
    entries.sort((a, b) => rank[a.status] - rank[b.status] || a.app.localeCompare(b.app) || a.role.localeCompare(b.role));
    return { entries, duplicates, conflictsInFile, counts: { roles: entries.length, new: entries.filter((e) => e.status === 'new').length, changed: entries.filter((e) => e.status === 'changed').length, same: entries.filter((e) => e.status === 'same').length } };
  }

  // the Admin's per-role choices (append / replace / skip) -> overlay definitions
  function overlayFromDiff(entries, fileName) {
    const at = new Date().toISOString(), out = [];
    for (const e of entries) {
      if (e.action === 'skip') continue;
      if (e.moduleApp) e.action = 'append';                         // modules can only be added to
      const wanted = e.action === 'replace' ? e.incoming : e.incoming.filter((f) => e.added.includes(f.id));
      if (e.action === 'append' && !wanted.length) continue;
      out.push({ app: e.app, role: e.role, mode: e.action, file: fileName, at, fns: wanted.map((f) => ({ id: f.id, name: f.name, detail: f.detail })) });
    }
    return out;
  }

  // ---------------------------------------------------------------- analysis
  function roleIndex(model) {
    // app|role -> {fnIds:Set, byFn:{fnId:[access]}}
    const idx = new Map();
    for (const a of model.access) {
      const k = a.app + '|' + lc(a.role);
      if (!idx.has(k)) idx.set(k, { app: a.app, role: a.role, source: a.source, held: new Set(), byFn: {} });
      const e = idx.get(k);
      if (a.holds) { e.held.add(a.fnId); (e.byFn[a.fnId] = e.byFn[a.fnId] || []).push(a); }
    }
    return idx;
  }

  function sidesHeld(rule, held) {
    return rule.sides.map((side) => side.filter((f) => held.has(f)));
  }
  // A rule is broken when more than maxSides sides are held. For rules with 3+ rows the
  // registers write "duty A AND (duty B per pallet OR per batch)": row 1 is duty A and the
  // later rows are alternatives of the counter-duty, so row 1 must be among the sides held.
  function ruleBroken(rule, per, st) {
    const n = per.filter((s) => s.length).length;
    if (n <= st.maxSides) return false;
    if (rule.sides.length > 2 && st.multiRow !== 'anyTwo') return per[0].length > 0;
    return true;
  }

  function runIntra(model) {
    const st = model.settings;
    const idx = roleIndex(model);
    const fnName = {}; model.functions.forEach((f) => (fnName[f.id] = f.name));
    const usersByRole = new Map();
    model.users.forEach((u) => { const k = u.app + '|' + lc(u.role); if (!usersByRole.has(k)) usersByRole.set(k, []); usersByRole.get(k).push(u); });

    const matrix = [];
    for (const e of idx.values()) {
      const users = usersByRole.get(e.app + '|' + lc(e.role)) || [];
      const uniqUsers = uniq(users.map((u) => lc(u.userId)));
      const activeUsers = uniq(users.filter((u) => u.active !== 'No').map((u) => lc(u.userId)));
      for (const rule of model.rules) {
        if (!rule.apps.includes(e.app)) continue;
        const per = sidesHeld(rule, e.held);
        const sides = per.filter((s) => s.length).length;
        matrix.push({
          app: e.app, role: e.role, source: users.length ? e.source : (e.source === 'Function listing role' ? 'Listing only – no users' : e.source),
          riskId: rule.riskId, desc: rule.desc, level: rule.level, nSides: rule.sides.length, perSide: per, sidesHeld: sides,
          fnHeld: per.flat(), status: rule.crossApp ? 'Cross-app – not testable' : ruleBroken(rule, per, st) ? 'ANOMALY' : 'OK',
          users: users.length ? uniqUsers.length : 'n/a', activeUsers: users.length ? activeUsers.length : 'n/a',
          explain: per.map((s, i) => (s.length ? `Side ${i + 1}: ` + s.map((f) => `${f} ${fnName[f] || ''}`.trim()).join(', ') : '')).filter(Boolean).join('  |  '),
        });
      }
    }

    // user level – union of all roles a user holds (catches combinations no single role shows)
    const userLevel = [];
    if (st.userLevel) {
      const byUser = new Map();
      model.users.forEach((u) => {
        if (st.excludeInactive && u.active === 'No') return;
        const k = u.app + '|' + lc(u.userId);
        if (!byUser.has(k)) byUser.set(k, { app: u.app, userId: u.userId, name: u.name, active: u.active, roles: [] });
        const x = byUser.get(k);
        if (u.role && !x.roles.includes(u.role)) x.roles.push(u.role);
        if (u.active === 'Yes') x.active = 'Yes';
      });
      for (const x of byUser.values()) {
        if (x.roles.length < 2) continue;
        const held = new Set(); const giver = {};
        x.roles.forEach((r) => { const e = idx.get(x.app + '|' + lc(r)); if (e) e.held.forEach((f) => { held.add(f); (giver[f] = giver[f] || []).push(r); }); });
        for (const rule of model.rules) {
          if (!rule.apps.includes(x.app) || rule.crossApp) continue;
          const per = sidesHeld(rule, held);
          if (!ruleBroken(rule, per, st)) continue;
          const singleRole = x.roles.some((r) => { const e = idx.get(x.app + '|' + lc(r)); return e && ruleBroken(rule, sidesHeld(rule, e.held), st); });
          userLevel.push({ app: x.app, userId: x.userId, name: x.name, active: x.active, roles: x.roles.join('; '), riskId: rule.riskId, desc: rule.desc, level: rule.level,
            kind: singleRole ? 'Inherited from one role' : 'CROSS-ROLE (combination of roles)',
            explain: per.map((s, i) => (s.length ? `Side ${i + 1}: ` + s.map((f) => `${f} via ${uniq(giver[f]).join('/')}`).join(', ') : '')).filter(Boolean).join('  |  ') });
        }
      }
    }

    // register reconciliation: risk IDs the register lists for each role's users vs computed anomalies
    const recon = [];
    const computedByRole = {};
    matrix.forEach((m) => { if (m.status === 'ANOMALY') (computedByRole[m.app + '|' + lc(m.role)] = computedByRole[m.app + '|' + lc(m.role)] || new Set()).add(m.riskId); });
    const regByRole = {};
    model.users.forEach((u) => { if (u.regRisks && u.regRisks.length) { const k = u.app + '|' + lc(u.role); (regByRole[k] = regByRole[k] || { app: u.app, role: u.role, set: new Set() }); u.regRisks.forEach((r) => regByRole[k].set.add(r)); } });
    const roleKeys = uniq([...Object.keys(regByRole), ...Object.keys(computedByRole)]);
    const ruleIds = new Set(model.rules.map((r) => r.riskId));
    const stale = {};
    roleKeys.forEach((k) => {
      const reg = regByRole[k] ? regByRole[k].set : new Set(); const comp = computedByRole[k] || new Set();
      if (!regByRole[k] && !model.users.some((u) => u.app + '|' + lc(u.role) === k && u.regRisks !== null)) return;
      const onlyReg = [...reg].filter((r) => !comp.has(r)), onlyComp = [...comp].filter((r) => !reg.has(r));
      const crossIds = new Set(model.rules.filter((r) => r.crossApp).map((r) => r.riskId));
      const removed = onlyReg.filter((r) => !ruleIds.has(r)), cross = onlyReg.filter((r) => crossIds.has(r)), genuine = onlyReg.filter((r) => ruleIds.has(r) && !crossIds.has(r));
      const e = idx.get(k) || regByRole[k];
      const app = e ? e.app : k.split('|')[0];
      if (removed.length) (stale[app] = stale[app] || new Set()) && removed.forEach((r) => stale[app].add(r));
      const result = !genuine.length && !onlyComp.length ? (removed.length ? 'Agrees – register also cites rules no longer in Key Pairs' : cross.length ? 'Agrees – register also cites a cross-application rule (not testable per role)' : 'Agrees') : onlyComp.length && !genuine.length ? 'Differs – computed finds more than the register' : 'Differs';
      recon.push({ app, role: e ? e.role : k.split('|')[1], register: [...reg].sort().join(', ') || 'None', computed: [...comp].sort().join(', ') || 'None', onlyRegister: genuine.join(', '), notInKeyPairs: removed.concat(cross.map((r) => r + ' (cross-app)')).join(', '), onlyComputed: onlyComp.join(', '), result });
    });
    Object.entries(stale).forEach(([app, set]) => model.issues.push({ type: 'User list cites rules not in Key Pairs', app, item: [...set].sort().join(', '), detail: "The user list's risk-ID column still names these rules, but Key Pairs no longer has them (e.g. removed in a later version). The column is stale and over-states conflicts." }));

    return { matrix, userLevel, recon, roleIndex: idx };
  }

  function runInter(model) {
    const st = model.settings, sap = model.sap;
    const idx = roleIndex(model);
    const inScope = new Set(model.inter.flatMap((r) => r.tcodes));
    const countCat = new Set(st.sapCountCategories);
    const sapRoleTcodes = (role) => {
      const R = S(role).toUpperCase();
      let set = sap ? sap.roleT.get(R) : null, via = R;
      if (!set && st.derivedInheritance) {
        const m = R.match(/^ZD_(.+)_[^_]+$/);
        if (m && sap.roleT.get('ZS_' + m[1])) { via = 'ZS_' + m[1]; set = sap.roleT.get(via); }
      }
      return { set, via };
    };

    // one record per app + user, roles merged
    const users = new Map();
    model.users.forEach((u) => {
      if (st.excludeInactive && u.active === 'No') return;
      const k = u.app + '|' + lc(u.userId);
      if (!users.has(k)) users.set(k, { app: u.app, userId: u.userId, name: u.name, active: u.active, roles: [], sapRoles: u.sapRoles, sapSource: u.sapRolesSource, sapIds: u.sapIds.slice() });
      const x = users.get(k);
      if (u.role && !x.roles.includes(u.role)) x.roles.push(u.role);
      if (u.sapRoles && (!x.sapRoles || (!x.sapRoles.length && u.sapRoles.length))) { x.sapRoles = u.sapRoles; x.sapSource = u.sapRolesSource; }
      u.sapIds.forEach((id) => { if (!x.sapIds.includes(id)) x.sapIds.push(id); });
      if (u.active === 'Yes') x.active = 'Yes';
    });

    const coverage = { assignments: 0, resolved: 0, counted: 0, unresolvedRoles: new Map(), byCategory: {} };
    for (const x of users.values()) {
      x.tcodes = new Map(); // tcode -> [sap roles]
      if (!x.sapRoles) continue;
      for (const r of x.sapRoles) {
        coverage.assignments++;
        const { set, via } = sapRoleTcodes(r);
        if (!set) { coverage.unresolvedRoles.set(r.toUpperCase(), (coverage.unresolvedRoles.get(r.toUpperCase()) || 0) + 1); continue; }
        coverage.resolved++;
        const cat = sapCategory(via);
        coverage.byCategory[cat] = (coverage.byCategory[cat] || 0) + 1;
        if (!countCat.has(cat)) continue;
        coverage.counted++;
        set.forEach((t) => { if (inScope.has(t)) { if (!x.tcodes.has(t)) x.tcodes.set(t, []); x.tcodes.get(t).push(via === r.toUpperCase() ? r : `${r}→${via}`); } });
      }
    }

    if (sap && sap.scope) {
      const missing = [...inScope].filter((t) => !sap.scope.has(t));
      if (missing.length) model.issues.push({ type: 'SAP T-codes not in the packed SAP data', app: 'SAP', item: missing.join(', '), detail: 'These T-codes come from a newly added register. Add the S4 role → T-code file again in Data & settings so they can be tested.' });
    }
    const rows = [], summary = [];
    for (const rule of model.inter) {
      const appUsers = [...users.values()].filter((x) => x.app === rule.app);
      const testable = sap && appUsers.some((x) => x.sapRoles && x.sapRoles.length);
      let tested = 0, appSide = 0, sapSide = 0, conflicts = 0, toConfirm = 0; const names = [];
      for (const x of appUsers) {
        const fnGivers = [], appRoles = [];
        x.roles.forEach((r) => { const e = idx.get(x.app + '|' + lc(r)); if (e) rule.fnIds.forEach((f) => { if (e.held.has(f)) { fnGivers.push(`${f} via ${r}`); if (!appRoles.includes(r)) appRoles.push(r); } }); });
        const appHeld = fnGivers.length > 0;
        const tHeld = rule.tcodes.filter((t) => x.tcodes && x.tcodes.has(t));
        const sapHeld = tHeld.length > 0;
        if (x.sapRoles && x.sapRoles.length) tested++;
        if (appHeld) appSide++;
        if (sapHeld) sapSide++;
        const result = appHeld && sapHeld ? 'CONFLICT' : appHeld ? 'App side only' : sapHeld ? 'SAP side only' : 'Neither';
        if (result === 'CONFLICT') { conflicts++; names.push(`${x.name} (${x.userId}): ${tHeld.join(', ')}`); if (x.sapIds.length > 1 && x.sapSource !== 'Own user list') toConfirm++; }
        if (appHeld || sapHeld) rows.push({ key: rule.key, app: x.app, userId: x.userId, name: x.name, active: x.active, roles: x.roles.join('; '), riskId: rule.riskId, desc: rule.desc, level: rule.level, appFns: rule.fnIds.join(', '), appGiven: uniq(fnGivers).join('; '), sapFunction: rule.sapFunction, riskTcodes: rule.tcodes.join(', '), tcodesHeld: tHeld.map((t) => `${t} [${uniq(x.tcodes.get(t)).join(', ')}]`).join('; '), sapSource: x.sapSource, appRoles,
          sapIdCheck: x.sapIds.length > 1 && x.sapSource !== 'Own user list' ? `Confirm – user maps to ${x.sapIds.length} SAP IDs (${x.sapIds.join(', ')})` : '', result });
      }
      const reg = S(rule.regUsers);
      const regNone = !reg || /^none/i.test(reg);
      const comparison = !testable ? 'Not testable' : conflicts === 0 && regNone ? 'Agrees – none' : conflicts > 0 && !regNone ? 'Both report users – compare names' : conflicts > 0 ? 'Computed finds users; register says none' : 'Register lists users; computed none';
      summary.push({ key: rule.key, app: rule.app, riskId: rule.riskId, desc: rule.desc, level: rule.level, appFns: rule.fnIds.join(', '), sapFunction: rule.sapFunction, tcodes: rule.tcodes.join(', '),
        tested: testable ? tested : `Not testable – no SAP roles for ${rule.app} users`, appSide, sapSide, conflicts, toConfirm, names: names.join('\n') || 'None', register: reg || '(blank)', comparison });
    }
    return { rows, summary, coverage, users };
  }

  // per role / user drill-down (the "Access Check")
  function accessCheck(model, intra, inter, app, role, userId) {
    const idx = intra.roleIndex;
    const out = { functions: [], conflicts: [] };
    let roles = role ? [role] : [];
    if (userId) roles = uniq(model.users.filter((u) => u.app === app && lc(u.userId) === lc(userId)).map((u) => u.role).filter(Boolean));
    const fnById = {}; model.functions.forEach((f) => (fnById[f.id] = f));
    for (const r of roles) {
      const e = idx.get(app + '|' + lc(r));
      if (!e) continue;
      for (const fid of e.held) { const f = fnById[fid] || {}; out.functions.push({ role: r, fnId: fid, fnName: f.name || '', module: f.module || '', type: f.type || '', detail: (e.byFn[fid] || []).map((a) => a.detail).filter(Boolean).join(', ') }); }
    }
    out.functions.sort((a, b) => a.fnId.localeCompare(b.fnId, undefined, { numeric: true }));
    const given = (fid) => uniq(out.functions.filter((f) => f.fnId === fid).map((f) => f.role)).join('/');
    const label = (fid) => `${fid} ${(fnById[fid] || {}).name || ''}`.trim();
    if (!userId) {
      intra.matrix.filter((m) => m.app === app && lc(m.role) === lc(role) && m.status === 'ANOMALY').forEach((m) => out.conflicts.push({ riskId: m.riskId, type: 'Intra', level: m.level, desc: m.desc, side1: m.perSide.map((s) => s.map((f) => `${label(f)} – role ${role}`).join('; ')).filter(Boolean)[0] || '', side2: m.perSide.map((s) => s.map((f) => `${label(f)} – role ${role}`).join('; ')).filter(Boolean).slice(1).join(' | ') }));
    } else {
      const held = new Set(out.functions.map((f) => f.fnId));
      model.rules.filter((r) => r.apps.includes(app) && !r.crossApp).forEach((rule) => {
        const per = sidesHeld(rule, held); const hs = per.filter((s) => s.length);
        if (ruleBroken(rule, per, model.settings)) out.conflicts.push({ riskId: rule.riskId, type: 'Intra', level: rule.level, desc: rule.desc, side1: hs[0].map((f) => `${label(f)} – via ${given(f)}`).join('; '), side2: hs.slice(1).map((s) => s.map((f) => `${label(f)} – via ${given(f)}`).join('; ')).join(' | ') });
      });
    }
    if (inter) {
      const userIds = userId ? [lc(userId)] : uniq(model.users.filter((u) => u.app === app && lc(u.role) === lc(role)).map((u) => lc(u.userId)));
      const set = new Set(userIds);
      inter.rows.filter((r) => r.app === app && r.result === 'CONFLICT' && set.has(lc(r.userId)) && (userId || r.appRoles.some((x) => lc(x) === lc(role)))).forEach((r) => out.conflicts.push({ riskId: r.riskId, type: 'Inter SAP', level: r.level, desc: `${r.desc} – user ${r.name} (${r.userId})`, side1: `${r.appGiven} (in ${app})`, side2: `SAP ${r.sapFunction}: ${r.tcodesHeld}` }));
    }
    const usersWithRole = userId ? 1 : uniq(model.users.filter((u) => u.app === app && lc(u.role) === lc(role)).map((u) => lc(u.userId))).length;
    out.summary = { roles, usersWithRole, functionsHeld: uniq(out.functions.map((f) => f.fnId)).length, intra: out.conflicts.filter((c) => c.type === 'Intra').length, inter: out.conflicts.filter((c) => c.type !== 'Intra').length, high: out.conflicts.filter((c) => /high/i.test(c.level)).length, decision: out.conflicts.length ? 'ANOMALY' : 'OK' };
    return out;
  }

  // ---------------------------------------------------------------- pre-packed data (data/bundle.js)
  function unpackBundle(b) {
    const registers = (b.registers || []).map((r) => {
      const sheets = {};
      r.sheetNames.forEach((n) => {
        const s = r.sheets[n];
        sheets[n] = { name: n, headerRow: s.headerRow, header: s.header, rows: s.rows.map((row) => row.map((c) => (typeof c === 'number' ? s.pool[c] : c))) };
      });
      return { fileName: r.fileName, label: r.label, sheetNames: r.sheetNames.slice(), sheets, packed: true };
    });
    let sap = null;
    if (b.sap) {
      const roleT = new Map();
      Object.entries(b.sap.roles).forEach(([role, t]) => roleT.set(role, new Set(t ? t.split(' ') : [])));
      sap = { fileName: b.sap.fileName, rows: b.sap.rows, roleT, scope: new Set(b.sap.scope || []), packed: true };
    }
    return { registers, sap, builtAt: b.builtAt };
  }

  // ---------------------------------------------------------------- access request check ("what if")
  // Roles a person can be given, per application. Apps whose access is by module flags (TEG) offer the modules.
  function pickList(model) {
    const out = {};
    const moduleApps = new Set(model.access.filter((a) => a.source === 'Module profile (user flags)').map((a) => a.app));
    for (const app of model.apps) {
      let list;
      if (moduleApps.has(app)) {
        const mods = {};
        model.functions.filter((f) => f.app === app && f.module).forEach((f) => (mods[f.module] = (mods[f.module] || 0) + 1));
        list = Object.entries(mods).map(([name, n]) => ({ name, kind: 'module', fns: n }));
      } else {
        const m = new Map();
        model.access.filter((a) => a.app === app).forEach((a) => {
          const k = lc(a.role);
          if (!m.has(k)) m.set(k, { name: a.role, kind: 'role', held: new Set() });
          if (a.holds) m.get(k).held.add(a.fnId);
        });
        list = [...m.values()].map((r) => ({ name: r.name, kind: 'role', fns: r.held.size }));
      }
      out[app] = list.sort((a, b) => a.name.localeCompare(b.name));
    }
    return out;
  }

  // picks: [{app, name, kind}]  sapRoles: ['ZS_...']  -> every risk the combination breaks, with where each half comes from
  function simulate(model, picks, sapRoles) {
    const st = model.settings, idx = roleIndex(model);
    const fnById = {}; model.functions.forEach((f) => (fnById[f.id] = f));
    const held = new Set(), from = {}, roleFns = [];
    for (const p of picks) {
      let fns = [];
      if (p.kind === 'module') fns = model.functions.filter((f) => f.app === p.app && lc(f.module) === lc(p.name)).map((f) => f.id);
      else { const e = idx.get(p.app + '|' + lc(p.name)); fns = e ? [...e.held] : []; }
      roleFns.push({ app: p.app, name: p.name, fns: fns.length });
      fns.forEach((f) => { held.add(f); (from[f] = from[f] || []).push(`${p.app} › ${p.name}`); });
    }
    const fnOut = (f) => { const src = uniq(from[f] || []); return { id: f, name: (fnById[f] || {}).name || '', app: (fnById[f] || {}).app || (src[0] || '').split(' › ')[0], from: src }; };
    const conflicts = [];
    for (const rule of model.rules) {
      const per = sidesHeld(rule, held);
      if (!ruleBroken(rule, per, st)) continue;
      conflicts.push({ kind: rule.crossApp ? 'Across applications' : 'Inside the application', where: rule.apps.join(' + '), riskId: rule.riskId, desc: rule.desc, level: rule.level, custom: !!rule.custom,
        halves: per.map((s, i) => ({ part: i + 1, items: s.map(fnOut) })).filter((h) => h.items.length) });
    }
    // SAP side
    const tcodes = new Map(), sapNotes = [], sap = model.sap;
    for (const r of sapRoles || []) {
      const R = S(r).toUpperCase();
      const set = sap ? sap.roleT.get(R) : null;
      if (!set) { sapNotes.push(`${r}: not in the SAP role file, so its T-codes are unknown.`); continue; }
      const cat = sapCategory(R);
      if (!st.sapCountCategories.includes(cat)) { sapNotes.push(`${r} is a ${cat.toLowerCase()} role, which is not counted.`); continue; }
      set.forEach((t) => { if (!tcodes.has(t)) tcodes.set(t, []); tcodes.get(t).push(r); });
    }
    if ((sapRoles || []).length) {
      for (const rule of model.inter) {
        const appF = rule.fnIds.filter((f) => held.has(f)), t = rule.tcodes.filter((x) => tcodes.has(x));
        if (!appF.length || !t.length) continue;
        conflicts.push({ kind: 'Application + SAP', where: `${rule.app} + SAP`, riskId: rule.riskId, desc: rule.desc, level: rule.level, custom: !!rule.custom,
          halves: [{ part: 1, items: appF.map(fnOut) }, { part: 2, label: rule.sapFunction, items: t.map((x) => ({ id: x, name: rule.sapFunction ? `SAP T-code – ${rule.sapFunction}` : 'SAP T-code', app: 'SAP', from: uniq(tcodes.get(x)).map((r) => `SAP › ${r}`) })) }] });
      }
    }
    const rank = (l) => (/high/i.test(l) ? 0 : /medium/i.test(l) ? 1 : 2);
    conflicts.sort((a, b) => rank(a.level) - rank(b.level) || a.riskId.localeCompare(b.riskId));
    return { conflicts, roleFns, functions: [...held].map(fnOut), sapNotes, sapRoleCount: (sapRoles || []).length };
  }

  // ---------------------------------------------------------------- conflict rows (one row per conflicting function pair)
  // Moved here from app.js so the result table, the Excel export and the new-vs-existing comparison all use the same rows.
  const roleOf = (src) => String(src).split(' › ').slice(1).join(' › ') || String(src);
  function conflictRows(conflicts, settings) {
    const rows = [], seen = new Set(), anyTwo = !!settings && settings.multiRow === 'anyTwo';
    for (const c of conflicts) {
      const h = c.halves, pairs = [];
      // pairs of halves that break the rule: row 1 vs every other row (default), or every pair when "any two rows" is chosen
      for (let i = 0; i < h.length; i++) for (let j = i + 1; j < h.length; j++) if (i === 0 || anyTwo) pairs.push([h[i], h[j]]);
      for (const [a, b] of pairs) for (const f1 of a.items) for (const f2 of b.items) {
        const key = [c.riskId, f1.id, f2.id].join('|');
        if (seen.has(key)) continue; seen.add(key);
        rows.push({ app1: f1.app, app2: f2.app, type: f1.app === f2.app ? 'Intra' : 'Inter', riskId: c.riskId, desc: c.desc,
          fn1: f1.id, fn1Name: f1.name, role1: uniq(f1.from.map(roleOf)).join(', '),
          fn2: f2.id, fn2Name: f2.name, role2: uniq(f2.from.map(roleOf)).join(', '), custom: !!c.custom, level: c.level || 'Not rated' });
      }
    }
    return rows;
  }

  // ---------------------------------------------------------------- people (one person = all of their accounts in all applications)
  // The same person has different IDs in different applications (Sauda 30025816, Ariba 30025816@awl.in, TEG devang.rajput@awl.in with SAP ID 30024145).
  // Accounts are joined when they share an employee number or a firstname.lastname ID.  Generic IDs (admin, vapt, system …) never join accounts.
  function buildPeople(model) {
    const parent = new Map();
    const touch = (x) => { if (!parent.has(x)) parent.set(x, x); return x; };
    const find = (x) => { let r = x; while (parent.get(r) !== r) r = parent.get(r); while (parent.get(x) !== r) { const n = parent.get(x); parent.set(x, r); x = n; } return r; };
    const union = (a, b) => { const ra = find(touch(a)), rb = find(touch(b)); if (ra !== rb) parent.set(ra, rb); };
    const identifies = (k) => /^\d{4,}$/.test(k) || /^[a-z]+[._][a-z0-9._]+$/.test(k);
    const acctKey = (u) => u.app + '|' + lc(u.userId);
    model.users.forEach((u) => {
      const first = touch(acctKey(u));
      [u.userId, u.email, ...(u.sapIds || [])].forEach((v) => {
        const k = lc(v).replace(/@.*$/, '');
        if (k && identifies(k)) union(first, 'id:' + k);
      });
    });
    const people = new Map();
    for (const u of model.users) {
      const root = find(acctKey(u));
      if (!people.has(root)) people.set(root, { key: root, name: '', designations: [], departments: [], ids: new Set(), emails: new Set(), accounts: new Map() });
      const p = people.get(root);
      let a = p.accounts.get(acctKey(u));
      if (!a) { a = { app: u.app, userId: u.userId, status: u.status, active: u.active, roles: [], modules: [], sapRoles: [], sapRolesSource: u.sapRolesSource }; p.accounts.set(acctKey(u), a); }
      if (u.role && u.role !== 'No module access' && !a.roles.includes(u.role)) a.roles.push(u.role);
      (u.modules || []).forEach((m) => { if (!a.modules.includes(m)) a.modules.push(m); });
      (u.sapRoles || []).forEach((r) => { if (!a.sapRoles.includes(r)) a.sapRoles.push(r); });
      if (u.active === 'Yes') a.active = 'Yes';
      if (!p.name && u.name && lc(u.name) !== lc(u.userId)) p.name = u.name;
      if (u.designation && !p.designations.includes(u.designation)) p.designations.push(u.designation);
      if (u.department && !p.departments.includes(u.department)) p.departments.push(u.department);
      p.ids.add(u.userId); (u.sapIds || []).forEach((s) => p.ids.add(s)); if (u.email) p.emails.add(u.email);
    }
    return Array.from(people.values()).map((p) => {
      const accounts = Array.from(p.accounts.values());
      const act = accounts.map((a) => a.active);
      const sapRoles = uniq(accounts.flatMap((a) => a.sapRoles));
      const emails = Array.from(p.emails), ids = Array.from(p.ids);
      const name = p.name || accounts[0].userId;
      return { key: p.key, name, designations: p.designations, departments: p.departments, ids, emails, accounts, sapRoles,
        apps: uniq(accounts.map((a) => a.app)), status: act.includes('Yes') ? 'Active' : act.every((x) => x === 'No') ? 'Inactive' : 'Not stated',
        hay: lc([name, ...ids, ...emails].join(' ')) };
    }).sort((a, b) => a.name.localeCompare(b.name));
  }

  // what the person holds today: roles from the registers + roles granted through the app (extra = [{app, role}])
  function currentAccess(model, person, extra) {
    const moduleApps = moduleAppsOf(model), picks = [], held = new Set(), sap = new Set();
    const add = (app, name) => { const k = accessKey(app, name); if (!name || held.has(k)) return; held.add(k); picks.push({ app, name, kind: moduleApps.has(app) ? 'module' : 'role' }); };
    for (const a of person.accounts) {
      if (moduleApps.has(a.app)) a.modules.forEach((m) => add(a.app, m)); else a.roles.forEach((r) => add(a.app, r));
      a.sapRoles.forEach((r) => { sap.add(S(r).toUpperCase()); held.add(accessKey('SAP', r)); });
    }
    for (const x of extra || []) { if (x.app === 'SAP') { sap.add(S(x.role).toUpperCase()); held.add(accessKey('SAP', x.role)); } else add(x.app, x.role); }
    return { picks, sapRoles: model.sap ? Array.from(sap) : [], held };
  }
  const isHeld = (cur, app, role) => cur.held.has(accessKey(app, role));

  // "What if we give this person these roles?"  additions = [{app, role}] ('SAP' for SAP roles)
  //   existingRows : conflicts the person already has            newRows : conflicts that exist only because of the new roles

  // ---- starter risk rules for an application, suggested from the function NAMES (never applied until the Admin accepts them).
  //   maker-checker : the same business object is created/changed by one function and approved/released by another
  //   master vs payment : someone who maintains vendor / bank / customer / employee master data should not also pay or process payroll
  const MAKER_RE = /\b(create|creation|add|raise|initiate|enter|entry|submit|prepare|edit|change|modify|update|upload|generate|register|book|request|maintain|maintenance|define|set\s*up|setup|post|record|issue)\b/i;
  const CHECKER_RE = /\b(approve|approval|authori[sz]e|authori[sz]ation|release|verify|verification|review|confirm|validate|validation|sanction|certify|checker)\b/i;
  const MASTER_RE = /\b(vendor|supplier|customer|employee|bank|beneficiary|payee|master)\b/i;
  const MONEY_RE = /\b(payment|pay|payroll|salary|remittance|disburse\w*|refund|invoice)\b/i;
  function suggestRules(model, appName) {
    const stop = new Set(['a', 'an', 'the', 'of', 'for', 'to', 'and', 'in', 'on', 'by', 'new', 'existing', 'all', 'any']);
    const objOf = (name) => S(name).toLowerCase().replace(MAKER_RE, ' ').replace(CHECKER_RE, ' ').replace(/[^a-z0-9 ]+/g, ' ').split(/\s+/).filter((w) => w && !stop.has(w)).map((w) => w.replace(/(ies)$/, 'y').replace(/s$/, '')).join(' ');
    const fns = model.functions.filter((f) => f.app === appName && f.name);
    const have = new Set();                                                    // pairs already covered by a loaded rule
    for (const r of model.rules) if ((r.apps || [r.app]).includes(appName)) { const a = r.sides || []; for (let i = 0; i < a.length; i++) for (let j = 0; j < a.length; j++) if (i !== j) for (const x of a[i]) for (const y of a[j]) have.add(x + '|' + y); }
    const out = [], seen = new Set(); let n = 0;
    const push = (kind, A, B, desc, level, reason) => {
      const key = A.id + '|' + B.id; if (seen.has(key) || seen.has(B.id + '|' + A.id) || have.has(key)) return; seen.add(key);
      out.push({ kind, app: appName, riskId: `${appName.replace(/[^A-Za-z0-9]/g, '').slice(0, 4).toUpperCase()}-S${String(++n).padStart(2, '0')}`, desc, level, sides: [[A.id], [B.id]], fnNames: [A.name, B.name], reason });
    };
    const toks = (name) => objOf(name).split(' ').filter(Boolean), flat = (t) => t.join('');
    const makers = fns.filter((f) => !CHECKER_RE.test(f.name)), checkers = fns.filter((f) => CHECKER_RE.test(f.name));
    for (const c of checkers) { const tc = toks(c.name); if (!tc.length) continue;
      for (const m of makers) { if (m.id === c.id) continue; const tm = toks(m.name); if (!tm.length) continue;
        const shared = tm.filter((w) => tc.includes(w)).length, jac = shared / (new Set(tm.concat(tc)).size), same = flat(tm) === flat(tc) || flat(tm.slice().sort()) === flat(tc.slice().sort());
        if (!same && jac < 0.5) continue;
        const hi = MONEY_RE.test(objOf(c.name)) || MASTER_RE.test(objOf(c.name));
        push(same ? 'Maker – checker' : 'Maker – checker (possible)', m, c, `Same person can both do and approve: ${m.name} / ${c.name}`, hi ? 'High' : 'Medium', same ? `Both work on “${objOf(c.name)}”: one prepares it, the other approves it.` : `The names look related (“${objOf(m.name)}” and “${objOf(c.name)}”). Check this is really the same thing before accepting.`); } }
    const masters = fns.filter((f) => MASTER_RE.test(f.name) && MAKER_RE.test(f.name) && !MONEY_RE.test(f.name)), money = fns.filter((f) => MONEY_RE.test(f.name) && !CHECKER_RE.test(f.name) && !MAKER_RE.test(f.name.replace(/\b(post|record|issue)\b/ig, '')) || /\b(make|run|process|execute)\s+\w*\s*(payment|payroll)/i.test(f.name));
    for (const m of masters) for (const p of money) if (m.id !== p.id) push('Master data – payment', m, p, `Maintaining master data and processing payments: ${m.name} / ${p.name}`, 'High', 'Someone who can change vendor / bank / employee details should not also release the money.');
    return out;
  }
  function assessAssignment(model, person, extra, additions) {
    const cur = currentAccess(model, person, extra), moduleApps = moduleAppsOf(model);
    const add = { picks: [], sapRoles: [] };
    for (const x of additions) {
      if (!x.role || isHeld(cur, x.app, x.role)) continue;                        // never count a role twice
      if (x.app === 'SAP') add.sapRoles.push(S(x.role).toUpperCase());
      else add.picks.push({ app: x.app, name: x.role, kind: moduleApps.has(x.app) ? 'module' : 'role' });
    }
    const before = simulate(model, cur.picks, cur.sapRoles);
    const after = simulate(model, cur.picks.concat(add.picks), cur.sapRoles.concat(model.sap ? add.sapRoles : []));
    const rb = conflictRows(before.conflicts, model.settings), ra = conflictRows(after.conflicts, model.settings);
    const key = (r) => [r.riskId, r.fn1, r.fn2].join('|'), had = new Set(rb.map(key));
    const newRows = ra.filter((r) => !had.has(key(r)));
    const rank = (l) => (/^(high|critical)/i.test(l) ? 0 : /^medium/i.test(l) ? 1 : 2);
    newRows.sort((a, b) => rank(a.level) - rank(b.level) || a.riskId.localeCompare(b.riskId, undefined, { numeric: true }));
    const notes = after.sapNotes.filter((n) => add.sapRoles.some((r) => n.toUpperCase().startsWith(r)));
    for (const app of uniq(add.picks.map((x) => x.app))) {                        // an application with no risk rule can never show a conflict - say so instead of a silent "no conflict"
      const hasRule = model.rules.some((r) => (r.apps || [r.app]).includes(app)) || (model.sap && model.inter.some((r) => r.app === app));
      if (!hasRule) notes.push(`No risk rules are loaded for ${app}, so no conflict can be reported for it. Ask the Admin to add the ${app} risk rules (Admin data > Custom risk rules) before relying on this result.`);
    }
    const noTcodes = model.sap ? cur.sapRoles.filter((r) => !model.sap.roleT.has(r)).length : 0;
    return { cur, added: add, before, after, existingRows: rb, newRows, newRiskIds: uniq(newRows.map((r) => r.riskId)), notes, existingSapWithoutTcodes: noTcodes, checkedRules: model.rules.length + (cur.sapRoles.length + add.sapRoles.length ? model.inter.length : 0) };
  }

  // worst-case time of one check per application (all of its roles at once) – used to decide between live checking and "check on save"
  function benchmarkApps(model, now) {
    const clock = now || (() => Date.now()), picks = pickList(model), out = {};
    for (const app of model.apps) {
      const all = (picks[app] || []).map((p) => ({ app, name: p.name, kind: p.kind })), t0 = clock();
      simulate(model, all, []); out[app] = clock() - t0;
    }
    if (model.sap) { const t0 = clock(); simulate(model, [], Array.from(model.sap.roleT.keys())); out.SAP = clock() - t0; }
    return out;
  }

  return { FIELD_SPECS, DEFAULT_SETTINGS, SAP_CATEGORIES, unpackBundle, pickList, simulate, readWorkbook, classify, recommend, recommendSap, recommendColumns, buildModel, buildSap, runIntra, runInter, accessCheck, parseGivenTo, parseTcodes, parseCustomTcodes, parseCustomRisksWorkbook, splitIds, sapCategory, labelFromFile,
    parseRoleImportWorkbook, parseRegisterRules, diffRoleImport, overlayFromDiff, conflictRows, buildPeople, currentAccess, isHeld, assessAssignment, suggestRules, benchmarkApps, moduleAppsOf };
});
