/* AWL SoD Analyzer – Client UI.
   All registers, SAP T-code mappings, auth hashes, and SoD evaluations live strictly on the server. */
(function () {
  'use strict';

  const $ = (s, r) => (r || document).querySelector(s);
  const $$ = (s, r) => Array.from((r || document).querySelectorAll(s));
  const esc = (v) => String(v === null || v === undefined ? '' : v).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const lc = (v) => String(v || '').toLowerCase().trim();
  const fmt = (n) => (typeof n === 'number' ? n.toLocaleString() : n);
  const plural = (n, one, many) => `${fmt(n)} ${n === 1 ? one : many || one + 's'}`;
  const uniq = (a) => Array.from(new Set(a || []));

  const SAP_APP = 'SAP';
  const SAP_TC_APP = 'SAP T-Code';
  const ADMIN_CAN_ASSIGN = false;
  const PAGE_PATHS = { login: '/', check: '/viewer', data: '/admin' };
  const levelRank = (l) => (/^(high|critical)/i.test(l) ? 0 : /^medium/i.test(l) ? 1 : /^low/i.test(l) ? 2 : 3);

  const state = {
    page: 'login',
    user: null,
    idleTimeoutMinutes: 15,
    meta: null,
    checkTab: 'user',
    // User check state
    selKey: null,
    profile: null,
    rows: [],
    focus: null,
    assessed: null,
    approval: { decision: 'auto', note: '' },
    // Role check state
    rcMode: 'single',
    rcRows: [],
    rcFocus: null,
    rcAssessed: null,
    rcFilter: 'all',
    // Conflict table grouping ('risk' | 'pairs')
    conflictView: 'risk',
    // Assignment log state
    ledger: [],
    ledgerFilter: 'all',
    // Admin state
    admin: null,
    riPending: null,
    crUploadWarns: [],
    logOpen: new Set(),
    draftMode: 'inter',
    draftSettings: null,
  };

  // ============================================================ API & Downloads
  async function api(url, opts) {
    opts = opts || {};
    const fetchOpts = {
      method: opts.method || 'GET',
      credentials: 'same-origin',
      headers: Object.assign({}, opts.headers || {}),
    };
    if (opts.body instanceof FormData) {
      fetchOpts.body = opts.body;
    } else if (opts.body !== undefined) {
      fetchOpts.headers['Content-Type'] = 'application/json';
      fetchOpts.body = JSON.stringify(opts.body);
    }
    const resp = await fetch(url, fetchOpts);
    let data = null;
    const ct = resp.headers.get('content-type') || '';
    if (ct.includes('application/json')) {
      try { data = await resp.json(); } catch (_) {}
    }
    if (resp.status === 401 && !opts.allow401) {
      const msg = (data && data.error) || 'Your session expired. Please sign in again.';
      forceToLogin(msg);
      throw new Error(msg);
    }
    if (!resp.ok) {
      throw new Error((data && data.error) || `Request failed (${resp.status})`);
    }
    return data;
  }

  async function downloadExcel(url, opts) {
    opts = opts || {};
    overlay(true, 'Generating Excel', 'Preparing workbook on server…');
    try {
      const fetchOpts = {
        method: opts.method || 'GET',
        credentials: 'same-origin',
        headers: {},
      };
      if (opts.body !== undefined) {
        fetchOpts.headers['Content-Type'] = 'application/json';
        fetchOpts.body = JSON.stringify(opts.body);
      }
      const resp = await fetch(url, fetchOpts);
      if (resp.status === 401) {
        forceToLogin('Your session expired. Please sign in again.');
        return;
      }
      if (!resp.ok) {
        let msg = `Download failed (${resp.status})`;
        try { const j = await resp.json(); if (j && j.error) msg = j.error; } catch (_) {}
        throw new Error(msg);
      }
      const blob = await resp.blob();
      const cd = resp.headers.get('content-disposition') || '';
      const m = cd.match(/filename="([^"]+)"/i);
      const fileName = (m && m[1]) || opts.fallbackName || 'SoD_Export.xlsx';
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = fileName;
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(() => URL.revokeObjectURL(a.href), 5000);
    } catch (err) {
      toast(err.message, 'warn');
    } finally {
      overlay(false);
    }
  }

  // ============================================================ Chrome & Routing
  function overlay(on, text, sub) {
    $('#overlay').classList.toggle('on', on);
    if (text) $('#ovText').textContent = text;
    $('#ovSub').textContent = sub || '';
  }
  let noteTimer;
  function toast(msg, kind) {
    let el = $('#toast');
    if (!el) { el = document.createElement('div'); el.id = 'toast'; document.body.appendChild(el); }
    el.className = 'banner ' + (kind || '');
    el.textContent = msg;
    el.style.display = 'flex';
    clearTimeout(noteTimer);
    noteTimer = setTimeout(() => (el.style.display = 'none'), 5000);
  }

  if ($('#brandLogo')) $('#brandLogo').addEventListener('error', function () { this.style.display = 'none'; });
  if ($('#footYear')) $('#footYear').textContent = new Date().getFullYear();
  window.addEventListener('beforeprint', () => ($('#printDate').textContent = new Date().toLocaleString()));
  $('#themeBtn').onclick = () => {
    const cur = document.documentElement.getAttribute('data-theme');
    document.documentElement.setAttribute('data-theme', cur === 'dark' ? 'light' : 'dark');
  };

  function syncUrl(page) {
    if (!window.history || !window.history.replaceState) return;
    const target = PAGE_PATHS[page] || '/';
    if (location.pathname !== target) {
      try { window.history.replaceState(null, '', target); } catch (_) {}
    }
  }
  function routeRoleFromUrl() {
    const p = location.pathname.replace(/\/+$/, '').toLowerCase();
    return p === '/admin' ? 'admin' : p === '/viewer' ? 'viewer' : '';
  }
  function selectLoginTab(role, focusInput) {
    const tab = $(`#loginRoleTabs [data-role="${role}"]`);
    if (!tab) return;
    $$('#loginRoleTabs [data-role]').forEach((x) => x.classList.toggle('on', x === tab));
    const u = $('#loginUser');
    if (u) {
      u.value = '';
      u.placeholder = role === 'admin' ? 'e.g. admin1 or admin2' : 'e.g. viewer1 – viewer4';
      if (focusInput) u.focus();
    }
    $('#loginErr').classList.add('hidden');
  }
  function updateAuthChrome() {
    const loggedIn = !!state.user;
    const isAdmin = loggedIn && state.user.role === 'admin';
    $('#nav').classList.toggle('hidden', !loggedIn);
    $('#userBar').classList.toggle('hidden', !loggedIn);
    if ($('#brandLogo')) $('#brandLogo').classList.toggle('hidden', !loggedIn);
    if ($('#brandDiv')) $('#brandDiv').classList.toggle('hidden', !loggedIn);
    if (loggedIn) {
      $('#userBadge').textContent = `${state.user.label} · ${state.user.username}`;
      $('#userBadge').title = state.user.displayName || state.user.username;
      $('#userBadge').classList.toggle('viewer', !isAdmin);
      const dataBtn = $('#nav [data-page="data"]');
      if (dataBtn) dataBtn.classList.toggle('hidden', !isAdmin);
      const chkBtn = $('#nav [data-page="check"]');
      if (chkBtn) chkBtn.classList.toggle('hidden', isAdmin && !ADMIN_CAN_ASSIGN);
    }
  }
  async function go(page) {
    updateAuthChrome();
    if (!state.user || page === 'login') {
      state.page = 'login';
      ['login', 'check', 'data'].forEach((p) => $('#p-' + p).classList.toggle('hidden', p !== 'login'));
      syncUrl('login');
      window.scrollTo({ top: 0 });
      return;
    }
    if (state.user.role !== 'admin' && page === 'data') page = 'check';
    if (state.user.role === 'admin' && !ADMIN_CAN_ASSIGN && page === 'check') page = 'data';
    state.page = page;
    ['login', 'check', 'data'].forEach((p) => $('#p-' + p).classList.toggle('hidden', p !== page));
    $$('#nav [data-page]').forEach((b) => b.classList.toggle('on', b.dataset.page === page));
    syncUrl(page);
    if (page === 'check') {
      if (!state.meta) await loadMeta();
      renderCheck();
    } else if (page === 'data') {
      await loadAdminOverview();
    }
    window.scrollTo({ top: 0 });
  }

  $$('#nav [data-page]').forEach((b) => (b.onclick = () => go(b.dataset.page)));
  $$('#loginRoleTabs [data-role]').forEach((b) => (b.onclick = () => selectLoginTab(b.dataset.role, true)));

  const EYE_OPEN_SVG = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M2 12s3.5-7 10-7 10 7 10 7-3.5 7-10 7-10-7-10-7Z"/><circle cx="12" cy="12" r="3"/></svg>';
  const EYE_OFF_SVG = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M9.88 9.88a3 3 0 1 0 4.24 4.24"/><path d="M10.73 5.08A10.43 10.43 0 0 1 12 5c6.5 0 10 7 10 7a13.16 13.16 0 0 1-1.67 2.68"/><path d="M6.61 6.61A13.53 13.53 0 0 0 2 12s3.5 7 10 7a9.74 9.74 0 0 0 5.39-1.61"/><line x1="2" y1="2" x2="22" y2="22"/></svg>';

  function resetPasswordField(id) {
    const inp = document.getElementById(id);
    const btn = document.querySelector(`[data-pw-toggle="${id}"]`);
    if (inp) inp.type = 'password';
    if (btn) {
      btn.innerHTML = EYE_OPEN_SVG;
      btn.setAttribute('aria-pressed', 'false');
      btn.setAttribute('aria-label', 'Show password');
      btn.title = 'Show password';
    }
  }
  $$('[data-pw-toggle]').forEach((btn) => {
    btn.onclick = () => {
      const inp = document.getElementById(btn.dataset.pwToggle);
      if (!inp) return;
      const showing = inp.type === 'text';
      inp.type = showing ? 'password' : 'text';
      btn.innerHTML = showing ? EYE_OPEN_SVG : EYE_OFF_SVG;
      btn.setAttribute('aria-pressed', showing ? 'false' : 'true');
      btn.setAttribute('aria-label', showing ? 'Show password' : 'Hide password');
      btn.title = showing ? 'Show password' : 'Hide password';
      inp.focus();
    };
  });

  // ---- Idle inactivity timeout + live session heartbeat
  let idleTimer = null;
  let pingInterval = null;
  let lastActivityAt = 0;

  function stopSessionWatchers() {
    clearTimeout(idleTimer);
    idleTimer = null;
    clearInterval(pingInterval);
    pingInterval = null;
  }

  function clearClientSessionState() {
    stopSessionWatchers();
    state.user = null;
    state.meta = null;
    state.selKey = null;
    state.profile = null;
    state.rows = [];
    state.assessed = null;
    state.rcRows = [];
    state.rcAssessed = null;
    state.ledger = [];
    state.admin = null;
    state.riPending = null;
    state.checkTab = 'user';
    state.rcMode = 'single';
    state.conflictView = 'risk';
    state.approval = { decision: 'auto', note: '' };
    if ($('#loginUser')) $('#loginUser').value = '';
    if ($('#loginPass')) $('#loginPass').value = '';
    resetPasswordField('loginPass');
    resetPasswordField('accPass');
    if ($('#pwModal')) $('#pwModal').classList.remove('on');
  }

  function forceToLogin(reasonMessage) {
    const wasLoggedIn = !!state.user;
    clearClientSessionState();
    go('login');
    const errEl = $('#loginErr');
    if (reasonMessage && errEl) {
      errEl.textContent = reasonMessage;
      errEl.classList.remove('hidden');
    } else if (errEl) {
      errEl.classList.add('hidden');
    }
    if (wasLoggedIn && reasonMessage) toast(reasonMessage, 'warn');
  }

  function scheduleIdleTimer() {
    clearTimeout(idleTimer);
    if (!state.user) return;
    const mins = Math.max(2, Number(state.idleTimeoutMinutes || 15));
    idleTimer = setTimeout(async () => {
      if (!state.user) return;
      try { await api('/api/auth/logout', { method: 'POST', allow401: true }); } catch (_) {}
      forceToLogin(`You were signed out after ${mins} minutes of inactivity. Please sign in again.`);
    }, mins * 60 * 1000);
  }

  function onUserActivity() {
    if (!state.user) return;
    const now = Date.now();
    if (now - lastActivityAt < 10000) return;
    lastActivityAt = now;
    scheduleIdleTimer();
  }
  ['mousemove', 'mousedown', 'keydown', 'scroll', 'touchstart', 'click'].forEach((evt) => {
    window.addEventListener(evt, onUserActivity, { passive: true });
  });

  function startSessionWatchers() {
    stopSessionWatchers();
    lastActivityAt = Date.now();
    scheduleIdleTimer();
    pingInterval = setInterval(async () => {
      if (!state.user) return;
      try {
        const resp = await fetch('/api/auth/ping', { method: 'GET', credentials: 'same-origin' });
        if (resp.status === 401) {
          let data = null;
          try { data = await resp.json(); } catch (_) {}
          forceToLogin((data && data.error) || 'Your session has ended. Please sign in again.');
        }
      } catch (_) {}
    }, 25000);
  }

  // Release server session immediately on tab close or page reload
  window.addEventListener('pagehide', () => {
    if (!state.user) return;
    try {
      if (navigator.sendBeacon) navigator.sendBeacon('/api/auth/logout');
      else fetch('/api/auth/logout', { method: 'POST', credentials: 'same-origin', keepalive: true });
    } catch (_) {}
  });

  $('#loginForm').onsubmit = async (e) => {
    e.preventDefault();
    const username = lc($('#loginUser').value);
    const password = $('#loginPass').value;
    const errEl = $('#loginErr');
    if (!username || !password) {
      errEl.textContent = 'Enter both username and password.';
      errEl.classList.remove('hidden');
      return;
    }
    errEl.classList.add('hidden');
    $('#loginBtn').disabled = true;
    $('#loginBtn').textContent = 'Signing in…';
    try {
      const res = await api('/api/auth/login', { method: 'POST', body: { username, password }, allow401: true });
      state.user = res.user;
      if (res.idleTimeoutMinutes) state.idleTimeoutMinutes = Number(res.idleTimeoutMinutes);
      $('#loginPass').value = '';
      resetPasswordField('loginPass');
      state.meta = null;
      state.selKey = null;
      state.profile = null;
      state.rows = [];
      state.assessed = null;
      state.rcRows = [];
      state.rcAssessed = null;
      startSessionWatchers();
      await go(state.user.role === 'admin' ? 'data' : 'check');
    } catch (err) {
      errEl.textContent = err.message || 'Invalid username or password.';
      errEl.classList.remove('hidden');
    } finally {
      $('#loginBtn').disabled = false;
      $('#loginBtn').textContent = 'Sign in →';
    }
  };

  $('#logoutBtn').onclick = async () => {
    try { await api('/api/auth/logout', { method: 'POST', allow401: true }); } catch (_) {}
    forceToLogin('');
  };

  async function loadMeta() {
    overlay(true, 'Loading catalog', 'Fetching applications, roles, and rules from server…');
    try {
      state.meta = await api('/api/meta');
      updateLogTabBadge(state.meta.ledgerCount);
    } catch (err) {
      toast(err.message, 'warn');
    } finally {
      overlay(false);
    }
  }

  // ============================================================ Shared Tables & Conflict Grouping
  const pill = (v) => {
    const s = String(v || 'Not rated');
    const cls = /^(high|critical)/i.test(s) ? 'bad' : /^medium/i.test(s) ? 'warn' : /^low/i.test(s) ? 'good' : 'n';
    return `<span class="pill ${cls}">${esc(s)}</span>`;
  };

  function dataTable(el, cols, rows, opts) {
    opts = opts || {};
    const st = { q: '', sort: null, dir: 1, page: 0, size: opts.pageSize || 50 };
    const id = 't' + Math.random().toString(36).slice(2, 8);
    el.innerHTML = `<div class="toolbar tight">${opts.filters || ''}<input type="search" placeholder="Search" id="${id}q"><span class="count" id="${id}n"></span></div><div class="tbl-wrap"><table class="t"><thead><tr>${cols.map((c, i) => `<th data-i="${i}">${esc(c.label)}</th>`).join('')}</tr></thead><tbody id="${id}b"></tbody></table></div><div class="pager" id="${id}p"></div>`;
    const text = (r, c) => { const v = typeof c.value === 'function' ? c.value(r) : r[c.key]; return v === null || v === undefined ? '' : v; };
    function draw() {
      let data = rows;
      if (st.q) { const q = lc(st.q); data = data.filter((r) => cols.some((c) => lc(text(r, c)).includes(q))); }
      if (st.sort !== null) {
        const c = cols[st.sort];
        data = data.slice().sort((a, b) => {
          const x = text(a, c), y = text(b, c);
          return (typeof x === 'number' && typeof y === 'number' ? x - y : String(x).localeCompare(String(y), undefined, { numeric: true })) * st.dir;
        });
      }
      const pages = Math.max(1, Math.ceil(data.length / st.size));
      st.page = Math.min(st.page, pages - 1);
      const slice = data.slice(st.page * st.size, st.page * st.size + st.size);
      $(`#${id}b`, el).innerHTML = slice.length
        ? slice.map((r) => `<tr>${cols.map((c) => `<td class="${c.cls || ''}">${c.render ? c.render(r) : esc(text(r, c))}</td>`).join('')}</tr>`).join('')
        : `<tr><td colspan="${cols.length}" class="empty">${esc(opts.empty || 'Nothing to show.')}</td></tr>`;
      $(`#${id}n`, el).textContent = plural(data.length, 'row');
      $(`#${id}p`, el).innerHTML = pages > 1
        ? `<button class="btn small" data-p="-1" ${st.page ? '' : 'disabled'}>‹ Previous</button><span>Page ${st.page + 1} of ${pages}</span><button class="btn small" data-p="1" ${st.page < pages - 1 ? '' : 'disabled'}>Next ›</button>`
        : '';
      $$(`#${id}p [data-p]`, el).forEach((b) => (b.onclick = () => { st.page += +b.dataset.p; draw(); }));
      $$('th', el).forEach((th) => th.classList.toggle('sorted', +th.dataset.i === st.sort));
    }
    $(`#${id}q`, el).oninput = (e) => { st.q = e.target.value; st.page = 0; draw(); };
    $$('th', el).forEach((th) => (th.onclick = () => { const i = +th.dataset.i; st.dir = st.sort === i ? -st.dir : 1; st.sort = i; draw(); }));
    draw();
    return el;
  }

  const RESULT_COLS = [
    ['app1', 'Application 1'], ['type', 'Type'], ['app2', 'Application 2'], ['riskId', 'Risk ID'], ['desc', 'Description'],
    ['fn1', 'Function 1'], ['fn1Name', 'Function 1 Name'], ['role1', 'Function 1 Role'],
    ['fn2', 'Function 2'], ['fn2Name', 'Function 2 Name'], ['role2', 'Function 2 Role'], ['level', 'Risk Level'],
  ];
  function resultCols() {
    return RESULT_COLS.map(([key, label]) => ({
      key, label,
      cls: key === 'desc' ? 'wrap' : /^role[12]$/.test(key) ? 'role-cell' : /^fn[12]$|riskId/.test(key) ? 'mono' : '',
      render: key === 'level' ? (x) => pill(x.level)
        : key === 'type' ? (x) => `<span class="tag ${x.type === 'Inter' ? 'tag-inter' : ''}">${esc(x.type)}</span>`
        : key === 'riskId' ? (x) => `<b>${esc(x.riskId)}</b>${x.custom ? ' <span class="tag tag-custom">Custom</span>' : ''}`
        : undefined,
      value: key === 'level' ? (x) => levelRank(x.level) + ' ' + x.level : undefined,
    }));
  }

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
        fns1: [...g.fns1Map.keys()],
        fns1Full: [...g.fns1Map.entries()].map(([id, nm]) => (nm && nm !== id ? `${id} (${nm})` : id)).join('; '),
        roles2: [...g.roles2Set].join(', '),
        fns2: [...g.fns2Map.keys()],
        fns2Full: [...g.fns2Map.entries()].map(([id, nm]) => (nm && nm !== id ? `${id} (${nm})` : id)).join('; '),
        pairCount: g.pairCount,
      };
    }).sort((a, b) => (levelRank(a.level) - levelRank(b.level)) || String(a.riskId).localeCompare(String(b.riskId), undefined, { numeric: true }));
  }

  function formatFnPreview(fns, fullTitle) {
    if (!fns || !fns.length) return '';
    const shown = fns.length > 5 ? `${fns.slice(0, 4).join(', ')} +${fns.length - 4} more` : fns.join(', ');
    return `<span class="duty-fns" title="${esc(fullTitle)}">${esc(shown)}</span>`;
  }
  function riskSummaryCols() {
    return [
      { key: 'riskId', label: 'Risk ID', cls: 'mono', render: (x) => `<b>${esc(x.riskId)}</b>${x.custom ? ' <span class="tag tag-custom">Custom</span>' : ''}`, value: (x) => x.riskId },
      { key: 'level', label: 'Risk Level', render: (x) => pill(x.level), value: (x) => levelRank(x.level) + ' ' + x.level },
      { key: 'type', label: 'Type', render: (x) => `<span class="tag ${x.type === 'Inter' ? 'tag-inter' : ''}">${esc(x.type)}</span>`, value: (x) => x.type },
      { key: 'apps', label: 'Application(s)', value: (x) => x.apps },
      { key: 'desc', label: 'Description', cls: 'wrap', value: (x) => x.desc },
      { key: 'roles1', label: 'Duty 1 (Role & Functions)', cls: 'duty-cell', render: (x) => `<span class="duty-roles">${esc(x.roles1 || '—')}</span>${formatFnPreview(x.fns1, x.fns1Full)}`, value: (x) => `${x.roles1} ${x.fns1Full}` },
      { key: 'roles2', label: 'Duty 2 (Role & Functions)', cls: 'duty-cell', render: (x) => `<span class="duty-roles">${esc(x.roles2 || '—')}</span>${formatFnPreview(x.fns2, x.fns2Full)}`, value: (x) => `${x.roles2} ${x.fns2Full}` },
      { key: 'pairCount', label: 'Pairs', cls: 'nowrap', render: (x) => `<span class="tag">${plural(x.pairCount, 'pair')}</span>`, value: (x) => x.pairCount },
    ];
  }
  function renderConflictTable(container, rows, opts) {
    if (!container) return;
    opts = opts || {};
    const grouped = groupConflictsByRisk(rows, { byStatus: !!opts.byStatus, byScope: !!opts.byScope });
    const mode = state.conflictView === 'pairs' ? 'pairs' : 'risk';
    const prefixCols = opts.prefixCols || [];
    const hintTxt = mode === 'risk'
      ? `Showing 1 row per unique Risk ID (${plural(grouped.length, 'risk')}${rows.length > grouped.length ? ` across ${plural(rows.length, 'function pair')}` : ''})`
      : `Showing all ${plural(rows.length, 'conflicting function pair')} across ${plural(grouped.length, 'unique risk')}`;
    container.innerHTML = `
      <div class="cv-bar noprint">
        <div class="cv-tabs" role="tablist" aria-label="Conflict table grouping">
          <button type="button" class="cv-tab ${mode === 'risk' ? 'on' : ''}" data-cv="risk">Summary by Risk (${fmt(grouped.length)})</button>
          <button type="button" class="cv-tab ${mode === 'pairs' ? 'on' : ''}" data-cv="pairs">Detailed Function Pairs (${fmt(rows.length)})</button>
        </div>
        <span class="cv-hint">${esc(hintTxt)}</span>
      </div>
      <div class="cv-body"></div>`;
    const body = $('.cv-body', container);
    if (mode === 'risk') {
      dataTable(body, prefixCols.concat(riskSummaryCols()), grouped, { pageSize: opts.pageSize || 50, empty: opts.empty || 'No conflicts.' });
    } else {
      dataTable(body, prefixCols.concat(resultCols()), rows, { pageSize: opts.pairPageSize || opts.pageSize || 100, empty: opts.empty || 'No conflicts.' });
    }
    $$('[data-cv]', container).forEach((b) => (b.onclick = () => {
      if (state.conflictView === b.dataset.cv) return;
      state.conflictView = b.dataset.cv;
      renderConflictTable(container, rows, opts);
    }));
  }

  // ============================================================ Catalog Helpers
  function appList() {
    return (state.meta && state.meta.allApps) ? state.meta.allApps : [];
  }
  function defaultApp(list) {
    return list.includes('Sauda') ? 'Sauda' : list[0] || '';
  }
  function roleChoices(app) {
    if (!state.meta) return [];
    if (app === SAP_APP) {
      return (state.meta.sapRoles || []).map((r) => ({
        name: r.name, kind: 'sap',
        meta: r.counted ? r.cat : `${r.cat} – not counted`, counted: r.counted,
      }));
    }
    if (app === SAP_TC_APP) {
      return (state.meta.sapTcodes || []).map((t) => ({
        name: t.label, kind: 'saptc',
        meta: `${(t.apps || []).join(', ')} · ${plural(t.ruleCount, 'rule')}`, counted: true,
      }));
    }
    return ((state.meta.picks && state.meta.picks[app]) || []).map((p) => ({
      name: p.name, kind: p.kind,
      meta: `${p.kind === 'module' ? 'Module · ' : ''}${plural(p.fns, 'function')}`, counted: true,
    }));
  }
  function isHeldInProfile(app, role) {
    if (!state.profile || !state.profile.cur) return false;
    const cur = state.profile.cur;
    if (app === SAP_TC_APP) return (cur.sapTcodes || []).includes(role);
    if (app === SAP_APP) return (cur.sapRoles || []).some((r) => lc(r) === lc(role));
    return (cur.picks || []).some((x) => x.app === app && lc(x.name) === lc(role));
  }

  // ============================================================ PAGE 1 – Viewer
  let checkTabsWired = false;
  function wireCheckTabs() {
    if (checkTabsWired) return;
    checkTabsWired = true;
    $$('#checkModeTabs [data-check-mode]').forEach((b) => (b.onclick = () => {
      const m = b.dataset.checkMode;
      if (state.checkTab === m) return;
      state.checkTab = m;
      renderCheck();
    }));
    $$('#rcModeTabs [data-rc-mode]').forEach((b) => (b.onclick = () => setRoleCheckMode(b.dataset.rcMode)));
  }
  function updateLogTabBadge(n) {
    if ($('#logTabCount') && typeof n === 'number') $('#logTabCount').textContent = fmt(n);
  }

  function renderCheck() {
    wireCheckTabs();
    const tab = state.checkTab || 'user';
    const isRole = tab === 'role';
    const isLog = tab === 'log';
    $$('#checkModeTabs [data-check-mode]').forEach((b) => {
      const on = b.dataset.checkMode === tab;
      b.classList.toggle('on', on);
      b.setAttribute('aria-selected', on ? 'true' : 'false');
    });
    if ($('#chkEyebrow')) $('#chkEyebrow').textContent = isLog ? 'Audit trail' : isRole ? 'Role conflict check' : 'Access check';
    if ($('#chkTitle')) $('#chkTitle').textContent = isLog ? 'Access assignment log' : isRole ? 'Check access & conflicts by role' : 'Assign access to a user';
    if ($('#chkLead')) $('#chkLead').textContent = isLog
      ? 'Review, search, export, or revoke every access grant, mitigated approval, and rejection recorded in the system.'
      : isRole
        ? 'Inspect functions inside a single role for inherent conflicts, or combine two or more roles in the same app or across applications (including SAP roles and SAP T-Codes).'
        : 'Find the person, see what they already have, then choose the application and role to add. The check shows only the conflicts this change would create.';
    $('#viewUser').classList.toggle('hidden', tab !== 'user');
    $('#viewRole').classList.toggle('hidden', !isRole);
    $('#viewLog').classList.toggle('hidden', !isLog);

    if (isLog) { loadAndRenderLedger(); return; }
    if (!state.meta) return;
    if (isRole) { renderRoleCheck(); return; }

    wireSearch();
    $('#uCount').textContent = `${fmt(state.meta.peopleCount)} people · ${fmt(state.meta.accountsCount)} user accounts`;
    fillBrowseApps();
    renderProfile();
    $('#stepAssign').classList.toggle('hidden', !state.profile);
    $('#stepResult').classList.toggle('hidden', !state.profile);
    if (!state.profile) { $('#simPicker').innerHTML = ''; $('#simResult').innerHTML = ''; return; }
    renderPicker();
  }

  // ---------- User Search & Browse (Server-Side)
  let searchWired = false, searchHits = [], searchIdx = -1, searchTimer = null, browseLoadedApp = '__none__';

  function fillBrowseApps() {
    const appSel = $('#uBrowseApp');
    if (!appSel || !state.meta) return;
    const apps = state.meta.apps || [];
    const cur = appSel.value || '';
    if (!appSel.options.length || appSel.dataset.ver !== String(state.meta.version)) {
      appSel.dataset.ver = String(state.meta.version);
      appSel.innerHTML = '<option value="">All applications</option>' + apps.map((a) => `<option ${a === cur ? 'selected' : ''}>${esc(a)}</option>`).join('');
      browseLoadedApp = '__none__';
    }
    if (browseLoadedApp !== appSel.value) {
      loadBrowsePeople(appSel.value);
    }
  }
  async function loadBrowsePeople(appFilter) {
    browseLoadedApp = appFilter;
    const list = $('#uBrowse');
    list.innerHTML = '<option value="">Loading users…</option>';
    try {
      const res = await api(`/api/users/browse?app=${encodeURIComponent(appFilter || '')}`);
      const people = res.people || [];
      list.innerHTML = `<option value="">Choose a user… (${fmt(people.length)})</option>` +
        people.map((p) => `<option value="${esc(p.key)}">${esc(p.name)} — ${esc(p.id)}${p.designation ? ' · ' + esc(p.designation) : ''}</option>`).join('');
    } catch (err) {
      list.innerHTML = '<option value="">Could not load users</option>';
    }
  }
  function drawSearch() {
    const box = $('#uResults');
    const q = $('#uSearch').value.trim();
    if (!searchHits.length) {
      box.innerHTML = q ? '<div class="u-none">No user found. Try a name, a user ID or an email.</div>' : '';
      box.classList.toggle('on', !!q);
      $('#uSearch').setAttribute('aria-expanded', q ? 'true' : 'false');
      return;
    }
    box.classList.add('on');
    $('#uSearch').setAttribute('aria-expanded', 'true');
    box.innerHTML = searchHits.map((p, i) => `<div class="u-opt ${i === searchIdx ? 'act' : ''}" role="option" data-i="${i}">
      <b>${esc(p.name)}</b><span class="u-sub">${esc([p.ids[0], p.emails[0]].filter(Boolean).join(' · '))}</span>
      <span class="u-sub">${esc([p.designations[0], p.departments[0]].filter(Boolean).join(' · ') || 'Designation / department not in registers')} — ${esc((p.apps || []).join(', '))}</span></div>`).join('');
    $$('#uResults .u-opt').forEach((el) => (el.onmousedown = (e) => { e.preventDefault(); chooseUser(searchHits[+el.dataset.i].key); }));
  }
  function wireSearch() {
    if (searchWired) return;
    searchWired = true;
    $('#uBrowseApp').addEventListener('change', () => loadBrowsePeople($('#uBrowseApp').value));
    $('#uBrowse').addEventListener('change', (e) => { const k = e.target.value; e.target.value = ''; if (k) chooseUser(k); });
    const inp = $('#uSearch');
    inp.addEventListener('input', () => {
      clearTimeout(searchTimer);
      const q = inp.value.trim();
      if (!q) { searchHits = []; searchIdx = -1; drawSearch(); return; }
      searchTimer = setTimeout(async () => {
        try {
          const res = await api(`/api/users/search?q=${encodeURIComponent(q)}`);
          if (inp.value.trim() !== q) return;
          searchHits = res.results || [];
          searchIdx = searchHits.length ? 0 : -1;
          drawSearch();
        } catch (_) {}
      }, 160);
    });
    inp.addEventListener('keydown', (e) => {
      if (e.key === 'ArrowDown' && searchHits.length) { e.preventDefault(); searchIdx = (searchIdx + 1) % searchHits.length; drawSearch(); }
      else if (e.key === 'ArrowUp' && searchHits.length) { e.preventDefault(); searchIdx = (searchIdx - 1 + searchHits.length) % searchHits.length; drawSearch(); }
      else if (e.key === 'Enter') { e.preventDefault(); if (searchHits[searchIdx]) chooseUser(searchHits[searchIdx].key); }
      else if (e.key === 'Escape') { searchHits = []; inp.value = ''; drawSearch(); }
    });
    inp.addEventListener('blur', () => setTimeout(() => $('#uResults').classList.remove('on'), 120));
    inp.addEventListener('focus', () => { if (inp.value.trim() && searchHits.length) drawSearch(); });
  }

  async function chooseUser(personKey) {
    $('#uSearch').value = '';
    searchHits = [];
    drawSearch();
    overlay(true, 'Loading user profile', 'Checking current access and existing SoD conflicts…');
    try {
      const profile = await api(`/api/users/${encodeURIComponent(personKey)}`);
      state.selKey = personKey;
      state.profile = profile;
      state.rows = [{ app: defaultApp(appList()), role: '' }];
      state.assessed = null;
      state.approval = { decision: 'auto', note: '' };
      renderCheck();
    } catch (err) {
      toast(err.message, 'warn');
    } finally {
      overlay(false);
    }
  }

  function renderProfile() {
    const el = $('#uProfile');
    if (!state.profile) { el.innerHTML = ''; return; }
    const { person: p, cur, activeLedger, baseline: base } = state.profile;
    const lists = (a) => (a.modules && a.modules.length ? a.modules : (a.roles || []));
    const rows = (p.accounts || []).map((a) => `<tr><td><b>${esc(a.app)}</b></td><td class="mono">${esc(a.userId)}</td><td>${lists(a).length ? lists(a).map((r) => `<span class="tag">${esc(r)}</span>`).join(' ') : '<span class="muted">No role listed</span>'}</td><td>${esc(a.active === 'Yes' ? 'Active' : a.active === 'No' ? 'Inactive' : (a.status && !/^(true|false)$/i.test(a.status) ? a.status : '—'))}</td></tr>`).join('');
    const ledRows = (activeLedger || []).flatMap((l) => (l.items || []).map((x) => `<tr><td><b>${esc(x.app)}</b></td><td class="mono muted">via this tool</td><td><span class="tag tag-custom">${esc(x.role)}</span></td><td>${esc(new Date(l.at).toLocaleDateString())}</td></tr>`)).join('');
    const sapAll = (cur.sapRoles || []).length;
    const sapTcAdded = (cur.sapTcodes || []).length;
    const existN = (base.riskIds || []).length;
    const headConflictPill = existN
      ? `<span class="pill ${base.lv.high ? 'bad' : 'warn'}">${plural(existN, 'existing conflict')}</span>`
      : '<span class="pill good">0 existing conflicts</span>';

    let existHtml = '';
    if (existN) {
      const notes = (base.notes || []).slice();
      if (base.existingSapWithoutTcodes) notes.push(`${plural(base.existingSapWithoutTcodes, 'existing SAP role')} of this user could not be checked (no T-codes in the SAP file).`);
      const vCls = base.lv.high ? 'bad' : 'warn';
      const pairSub = base.existingRows.length > existN ? ` · ${plural(base.existingRows.length, 'underlying function pair')}` : '';
      existHtml = `<div class="u-exist" id="uExistBox">
        <div class="verdict ${vCls}"><div class="vd-icon">!</div><div>
          <div class="vd-title">Existing conflicts – ${esc(p.name)} currently has ${plural(existN, 'SoD risk')}</div>
          <div class="vd-sub">${base.lv.high} High · ${base.lv.med} Medium · ${base.lv.low} Low${pairSub} · checked ${plural(base.checkedRules, 'rule')}.</div></div>
          <div class="vd-actions noprint"><button type="button" class="btn small" id="uExistXls">⬇ Download (Excel)</button><button type="button" class="btn small ghost" id="uExistPrint">Print / PDF</button></div></div>
        ${notes.length ? `<div class="banner slim">${notes.map(esc).join('<br>')}</div>` : ''}
        <details class="u-exist-fold" open><summary>Existing SoD risks (${fmt(existN)})</summary><div id="uExistTbl"></div></details>
      </div>`;
    } else {
      const sapNote = base.existingSapWithoutTcodes ? ` (${plural(base.existingSapWithoutTcodes, 'existing SAP role')} had no T-codes in the SAP file.)` : '';
      existHtml = `<div class="u-exist" id="uExistBox"><div class="banner good slim" style="margin:0"><div><b>No existing SoD conflicts</b> on ${esc(p.name)}’s current access (checked ${plural(base.checkedRules, 'rule')}).${esc(sapNote)}</div></div></div>`;
    }

    el.innerHTML = `<div class="u-card">
      <div class="u-head"><div><h3>${esc(p.name)}</h3><div class="u-sub">${esc(uniq(p.ids.concat(p.emails)).join(' · '))}</div></div><div class="u-head-pills">${headConflictPill}<span class="pill ${p.status === 'Active' ? 'good' : p.status === 'Inactive' ? 'bad' : 'n'}">${esc(p.status)}</span></div></div>
      <div class="u-grid">
        <div><span class="k-lbl">Title / designation</span><div>${esc((p.designations || []).join(', ') || '—')}</div></div>
        <div><span class="k-lbl">Department</span><div>${esc((p.departments || []).join(', ') || '—')}</div></div>
        <div><span class="k-lbl">Applications</span><div>${(p.apps || []).map((a) => `<span class="tag">${esc(a)}</span>`).join(' ')}</div></div>
        <div><span class="k-lbl">Current access level</span><div>${plural((cur.picks || []).length, 'role')} in ${plural(uniq((cur.picks || []).map((x) => x.app)).length, 'application')}${sapAll ? ` · ${plural(sapAll, 'SAP role')}` : ''}${sapTcAdded ? ` · ${plural(sapTcAdded, 'SAP T-code')}` : ''}</div></div>
      </div>
      <div class="tbl-wrap" style="margin-top:12px"><table class="t"><thead><tr><th>Application</th><th>User ID</th><th>Current role(s)</th><th>Status</th></tr></thead><tbody>${rows}${ledRows}</tbody></table></div>
      ${sapAll ? `<details class="u-sap"><summary>${plural(sapAll, 'SAP role')} held</summary><div class="u-sapl">${cur.sapRoles.map((r) => `<span class="tag mono">${esc(r)}</span>`).join(' ')}</div></details>` : ''}
      ${existHtml}
    </div>`;

    if (existN) {
      if ($('#uExistPrint')) $('#uExistPrint').onclick = () => window.print();
      if ($('#uExistXls')) $('#uExistXls').onclick = () => downloadExcel(`/api/users/${encodeURIComponent(p.key)}/export`);
      if ($('#uExistTbl')) renderConflictTable($('#uExistTbl'), base.existingRows, { pageSize: 25, empty: 'No existing conflicts.' });
    }
  }

  // ---------- User Assignment Picker & Live Server Assessment
  const additions = () => state.rows.filter((r) => r.role).map((r) => ({ app: r.app, role: r.role }));
  const rowSig = (adds) => JSON.stringify(adds.map((x) => x.app + '|' + x.role).sort());
  let simSeq = 0;

  function renderPicker() {
    const list = appList();
    if (!state.rows.length) state.rows = [{ app: defaultApp(list), role: '' }];
    state.rows.forEach((r) => {
      if (!list.includes(r.app)) { r.app = defaultApp(list); r.role = ''; }
      if (r.role && (!roleChoices(r.app).some((x) => x.name === r.role) || isHeldInProfile(r.app, r.role))) r.role = '';
    });
    const single = state.rows.length === 1, nChosen = additions().length;
    const rowHtml = (r, i) => {
      const taken = new Set(state.rows.filter((x, j) => j !== i && x.app === r.app && x.role).map((x) => x.role));
      const choices = roleChoices(r.app);
      const free = choices.filter((x) => !isHeldInProfile(r.app, x.name) && !taken.has(x.name));
      const sel = choices.find((x) => x.name === r.role);
      const noun = r.app === SAP_APP ? 'SAP role' : r.app === SAP_TC_APP ? 'SAP T-code' : r.app === 'TEG' ? 'module' : 'role';
      const opt = (x) => {
        const held = isHeldInProfile(r.app, x.name), tk = taken.has(x.name);
        return `<option value="${esc(x.name)}" ${x.name === r.role ? 'selected' : ''} ${held || tk ? 'disabled' : ''}>${esc(x.name)}${held ? '  ✓ already assigned' : tk ? '  (added in another row)' : x.counted ? '' : ' (not counted)'}</option>`;
      };
      return `<div class="prow ${r.role ? '' : 'empty'}" data-i="${i}">
        <span class="prow-n" aria-hidden="true">${i + 1}</span>
        <select class="prow-app" data-f="app" aria-label="Application to assign, row ${i + 1}">${list.map((a) => `<option ${a === r.app ? 'selected' : ''}>${esc(a)}</option>`).join('')}</select>
        <select class="prow-role" data-f="role" aria-label="Role to assign, row ${i + 1}"><option value="">${free.length ? `Select a ${noun}…` : `Nothing left to assign in ${esc(r.app)}`}</option>${choices.map(opt).join('')}</select>
        <span class="prow-meta" title="${esc(sel ? sel.meta : '')}">${sel ? esc(sel.meta) : ''}</span>
        <button type="button" class="rowbtn" data-rm="${i}" aria-label="${single ? 'Clear' : 'Remove'} row ${i + 1}" ${single && !r.role ? 'disabled' : ''}>−</button>
      </div>`;
    };
    $('#simPicker').innerHTML = `
      <div class="prows" role="group" aria-label="Access to assign">
        <div class="prow prow-h" aria-hidden="true"><span></span><span>Application</span><span>Role</span><span>Details</span><span></span></div>
        ${state.rows.map(rowHtml).join('')}
      </div>
      <div class="pfoot">
        <button type="button" class="btn" id="simAdd">+ Add row</button>
        ${nChosen || !single ? '<button type="button" class="btn ghost small" id="simClear">Clear all</button>' : ''}
        <button type="button" class="btn ghost small" id="ledgerXls">⬇ Assignment log (Excel)</button>
        <span class="count">${nChosen ? `${plural(nChosen, 'role')} to assign` : 'Nothing selected yet'} · roles already held are greyed out</span>
      </div>`;
    $$('#simPicker .prow[data-i] select').forEach((sel) => (sel.onchange = () => {
      const r = state.rows[+sel.closest('.prow').dataset.i];
      if (sel.dataset.f === 'app') { r.app = sel.value; r.role = ''; state.focus = { i: state.rows.indexOf(r), f: 'role' }; }
      else r.role = sel.value;
      state.assessed = null;
      renderPicker();
    }));
    $$('#simPicker [data-rm]').forEach((b) => (b.onclick = () => {
      const i = +b.dataset.rm;
      if (state.rows.length === 1) state.rows[0].role = ''; else state.rows.splice(i, 1);
      state.focus = { i: Math.min(i, state.rows.length - 1), f: 'role' };
      state.assessed = null;
      renderPicker();
    }));
    $('#simAdd').onclick = () => {
      const last = state.rows[state.rows.length - 1];
      state.rows.push({ app: last ? last.app : defaultApp(list), role: '' });
      state.focus = { i: state.rows.length - 1, f: 'role' };
      renderPicker();
    };
    if ($('#simClear')) $('#simClear').onclick = () => {
      state.rows = []; state.assessed = null; state.approval = { decision: 'auto', note: '' };
      state.focus = { i: 0, f: 'app' }; renderPicker();
    };
    if ($('#ledgerXls')) $('#ledgerXls').onclick = () => downloadExcel('/api/assignments/export');
    if (state.focus) {
      const el = $(`#simPicker .prow[data-i="${state.focus.i}"] [data-f="${state.focus.f}"]`);
      if (el) el.focus();
      state.focus = null;
    }
    triggerUserAssessment();
  }

  function approvalMeta(n) {
    const d = state.approval.decision;
    if (d === 'mitigated') return { label: 'Approved with Mitigation', cls: 'warn' };
    if (d === 'rejected') return { label: 'Rejected', cls: 'bad' };
    if (d === 'approved') return { label: 'Approved', cls: 'good' };
    return n ? { label: 'Approval Blocked', cls: 'bad' } : { label: 'Approved (No Conflict)', cls: 'good' };
  }

  async function triggerUserAssessment() {
    const el = $('#simResult'), adds = additions();
    const totalRisks = state.meta ? state.meta.totalRules : 0;
    if (!adds.length) {
      el.innerHTML = `<div class="sim-empty"><div class="se-icon">?</div><div><b>Choose an application and a role to assign</b><span>The server checks against ${plural(totalRisks, 'risk rule')} as soon as you choose a role.</span></div></div>`;
      return;
    }
    const sig = rowSig(adds);
    if (state.assessed && state.assessed.sig === sig) {
      renderSimResult(state.assessed.a);
      return;
    }
    const seq = ++simSeq;
    el.innerHTML = `<div class="verdict pend"><div class="vd-icon">…</div><div><div class="vd-title">Checking conflicts on server…</div><div class="vd-sub">Evaluating ${plural(adds.length, 'selected role')} against ${esc(state.profile.person.name)}’s current access.</div></div></div>`;
    try {
      const a = await api('/api/check/user', { method: 'POST', body: { personKey: state.selKey, additions: adds } });
      if (seq !== simSeq) return;
      state.assessed = { sig, a };
      renderSimResult(a);
    } catch (err) {
      if (seq !== simSeq) return;
      el.innerHTML = `<div class="banner warn slim"><div>${esc(err.message)}</div></div>`;
    }
  }

  function renderSimResult(a) {
    const el = $('#simResult');
    const totalRisks = state.meta ? state.meta.totalRules : 0;
    const n = a.newRiskIds.length, lv = levelCounts(a.newRows), exist = a.existingRows.length;
    const existRiskN = uniq(a.existingRows.map((r) => r.riskId)).length;
    const apv = approvalMeta(n);
    const apvNameDefault = (state.user && state.user.username) || '';
    const newPairsNote = a.newRows.length > n ? ` · ${plural(a.newRows.length, 'underlying function pair')}` : '';

    let html = `<div class="kpis" id="simKpis">
      <div class="kpi"><div class="k-lbl">Approval status</div><div class="v" id="apvPill"><span class="pill ${apv.cls}">${esc(apv.label)}</span></div><div class="k-sub">${n ? 'Needs a decision before saving' : 'Can be saved'}</div></div>
      <div class="kpi"><div class="k-lbl">Rules checked</div><div class="v">${fmt(a.checkedRules)}</div><div class="k-sub">${fmt(totalRisks)} loaded${a.added.sapRoles.length || a.cur.sapRoles.length ? '' : ' · add SAP roles/T-codes to include SAP rules'}</div></div>
      <div class="kpi"><div class="k-lbl">New SoD risks</div><div class="v">${fmt(n)}</div><div class="k-sub">${n ? `${lv.high} High · ${lv.med} Medium · ${lv.low} Low` : '0 High · 0 Medium · 0 Low'}</div></div>
      <div class="kpi"><div class="k-lbl">Existing SoD risks</div><div class="v">${fmt(existRiskN)}</div><div class="k-sub">Already held before this change</div></div>
    </div>`;
    html += `<div class="verdict ${n ? 'bad' : 'good'}"><div class="vd-icon">${n ? '!' : '✓'}</div><div>
      <div class="vd-title">${n ? `Conflict – this change creates ${plural(n, 'new risk')}` : 'No new conflict – this access can be added'}</div>
      <div class="vd-sub">${n ? `Adding ${a.added.picks.map((x) => x.name).concat(a.added.sapRoles).map(esc).join(', ')} triggers ${plural(n, 'new SoD risk')}${newPairsNote}. Choose a different role, or approve with a mitigating control below.` : `Checked ${plural(a.checkedRules, 'rule')} against everything ${esc(a.person.name)} already holds plus the new role(s).${existRiskN ? ` The user already has ${plural(existRiskN, 'existing risk')} from earlier access (shown below).` : ''}`}</div></div>
      <div class="vd-actions noprint"><button class="btn small" id="simXls">⬇ Download (Excel)</button><button class="btn small ghost" id="simPrint">Print / PDF</button></div></div>`;
    const notes = (a.notes || []).slice();
    if (a.existingSapWithoutTcodes) notes.push(`${plural(a.existingSapWithoutTcodes, 'existing SAP role')} of this user could not be checked (no T-codes in the SAP file).`);
    if (notes.length) html += `<div class="banner slim">${notes.map(esc).join('<br>')}</div>`;

    if (n) {
      html += `<div class="apv-card" id="apvCard">
        <div class="field"><label for="apvDecision">Decision</label><select id="apvDecision">
          <option value="auto" ${state.approval.decision === 'auto' ? 'selected' : ''}>Hold – needs a decision</option>
          <option value="approved" ${state.approval.decision === 'approved' ? 'selected' : ''}>Approved</option>
          <option value="mitigated" ${state.approval.decision === 'mitigated' ? 'selected' : ''}>Approved with Mitigating Control</option>
          <option value="rejected" ${state.approval.decision === 'rejected' ? 'selected' : ''}>Rejected (do not assign)</option></select></div>
        <div class="field"><label for="apvName">Approver (signed-in Viewer)</label><input type="text" id="apvName" value="${esc(apvNameDefault)}" readonly title="Automatically locked to your signed-in account"></div>
        <div class="field"><label for="apvNote">Mitigating control / remarks</label><input type="text" id="apvNote" value="${esc(state.approval.note)}" placeholder="Required to approve; reason if rejected"></div></div>`;
      html += `<div class="card flush"><div class="pad-x top" id="simTbl"></div></div>`;
    }
    if (exist || n) {
      html += `<div class="card flush"><div class="card-head pad"><div><h2>All conflicts on the combined access</h2><p class="card-sub">${plural(uniq(a.existingRows.concat(a.newRows).map((r) => r.riskId)).length, 'unique risk')} in total – ${plural(existRiskN, 'existing risk')} the user already has, ${plural(n, 'new risk')} from this change. Only the <b>new</b> ones need a decision.</p></div></div><div class="pad-x" id="simAll"></div></div>`;
    }
    html += `<div class="save-bar noprint"><button type="button" class="btn primary" id="saveAssign">Save access${n ? ' / record decision' : ''}</button><span class="muted small" id="saveHint"></span></div>`;
    el.innerHTML = html;

    $('#simPrint').onclick = () => window.print();
    $('#simXls').onclick = () => downloadExcel('/api/check/user/export', {
      method: 'POST',
      body: { personKey: state.selKey, additions: additions(), decision: state.approval.decision, note: state.approval.note },
    });
    if (n) {
      $('#apvDecision').onchange = (e) => {
        state.approval.decision = e.target.value;
        const m = approvalMeta(n);
        $('#apvPill').innerHTML = `<span class="pill ${m.cls}">${esc(m.label)}</span>`;
      };
      $('#apvNote').oninput = (e) => (state.approval.note = e.target.value);
      renderConflictTable($('#simTbl'), a.newRows, { pageSize: 50, pairPageSize: 1000, empty: 'No conflicts.' });
    }
    if ($('#simAll')) {
      const all = a.newRows.map((r) => Object.assign({}, r, { status: 'New' })).concat(a.existingRows.map((r) => Object.assign({}, r, { status: 'Existing' })));
      const statusCol = { key: 'status', label: 'Status', render: (x) => `<span class="pill ${x.status === 'New' ? 'bad' : 'warn'}">${x.status}</span>`, value: (x) => (x.status === 'New' ? '0 ' : '1 ') + x.status };
      renderConflictTable($('#simAll'), all, { byStatus: true, prefixCols: [statusCol], pageSize: 50, empty: 'None.' });
    }
    $('#saveAssign').onclick = doSave;
  }

  async function doSave() {
    const adds = additions();
    if (!adds.length) { toast('Choose at least one role to assign first.', 'warn'); return; }
    const a = state.assessed && state.assessed.a;
    const n = a ? a.newRiskIds.length : 0;
    const d = state.approval.decision;
    if (n && !['approved', 'mitigated', 'rejected'].includes(d)) {
      toast('Choose Approved, Approved with Mitigating Control, or Rejected before saving.', 'warn');
      const c = $('#apvCard'); if (c) c.scrollIntoView({ behavior: 'smooth', block: 'center' });
      return;
    }
    if (n && ['approved', 'mitigated'].includes(d) && !state.approval.note.trim()) {
      toast('Enter mitigating control / remarks to approve a conflicting role.', 'warn');
      if ($('#apvNote')) $('#apvNote').focus();
      return;
    }
    overlay(true, 'Saving access decision', 'Recording decision in centralized audit log…');
    try {
      await api('/api/assignments', {
        method: 'POST',
        body: { personKey: state.selKey, additions: adds, decision: d, note: state.approval.note.trim() },
      });
      // Refresh user profile + meta badge from server
      const [profile, meta] = await Promise.all([
        api(`/api/users/${encodeURIComponent(state.selKey)}`),
        api('/api/meta'),
      ]);
      state.profile = profile;
      state.meta = meta;
      updateLogTabBadge(meta.ledgerCount);
      state.rows = [{ app: defaultApp(appList()), role: '' }];
      state.assessed = null;
      state.approval = { decision: 'auto', note: '' };
      renderCheck();
      toast(n && d === 'rejected'
        ? 'Request recorded as rejected – no access added.'
        : `Saved: ${plural(adds.length, 'role')} assigned to ${profile.person.name}.`, 'good');
    } catch (err) {
      toast(err.message, 'warn');
    } finally {
      overlay(false);
    }
  }

  // ============================================================ PAGE 1B – Role Conflict Check
  function rcAdditions() {
    const seen = new Set(), out = [];
    for (const r of state.rcRows) {
      if (!r.role) continue;
      const k = r.app + '|' + lc(r.role);
      if (seen.has(k)) continue;
      seen.add(k);
      out.push({ app: r.app, role: r.role });
    }
    return out;
  }

  function setRoleCheckMode(mode) {
    const list = appList();
    if (!list.length) { state.rcMode = mode; return; }
    const curFirst = state.rcRows[0] && list.includes(state.rcRows[0].app) ? state.rcRows[0] : { app: defaultApp(list), role: '' };
    const curSecond = state.rcRows[1] && list.includes(state.rcRows[1].app) ? state.rcRows[1] : null;
    state.rcMode = mode;
    if (mode === 'single') {
      state.rcRows = [{ app: curFirst.app, role: curFirst.role }];
    } else if (mode === 'same') {
      const a0 = curFirst.app;
      const r1 = (curSecond && curSecond.app === a0 && curSecond.role !== curFirst.role) ? curSecond.role : '';
      state.rcRows = [{ app: a0, role: curFirst.role }, { app: a0, role: r1 }];
    } else {
      const a0 = curFirst.app;
      const altApp = list.find((a) => a !== a0) || a0;
      const r2 = curSecond && curSecond.app !== a0 ? curSecond : { app: altApp, role: '' };
      state.rcRows = [{ app: a0, role: curFirst.role }, { app: r2.app, role: r2.role }];
    }
    state.rcAssessed = null;
    state.rcFilter = 'all';
    renderRoleCheck();
  }

  function renderRoleCheck() {
    const list = appList();
    if (!list.length) {
      $('#rcAccessCard').classList.add('hidden'); $('#rcResultWrap').classList.add('hidden');
      $('#rcPicker').innerHTML = '<div class="banner warn slim"><div>No applications loaded.</div></div>';
      return;
    }
    $$('#rcModeTabs [data-rc-mode]').forEach((b) => b.classList.toggle('on', b.dataset.rcMode === state.rcMode));
    if (!state.rcRows.length) {
      if (state.rcMode === 'single') state.rcRows = [{ app: defaultApp(list), role: '' }];
      else if (state.rcMode === 'same') { const a0 = defaultApp(list); state.rcRows = [{ app: a0, role: '' }, { app: a0, role: '' }]; }
      else { const a0 = defaultApp(list); state.rcRows = [{ app: a0, role: '' }, { app: list.find((a) => a !== a0) || a0, role: '' }]; }
    }
    if (state.rcMode === 'single' && state.rcRows.length > 1) state.rcRows = [state.rcRows[0]];
    if (state.rcMode === 'same') {
      const sharedApp = list.includes(state.rcRows[0].app) ? state.rcRows[0].app : defaultApp(list);
      state.rcRows.forEach((r) => { if (r.app !== sharedApp) { r.app = sharedApp; r.role = ''; } });
      if (state.rcRows.length < 2) state.rcRows.push({ app: sharedApp, role: '' });
    }
    state.rcRows.forEach((r) => {
      if (!list.includes(r.app)) { r.app = defaultApp(list); r.role = ''; }
      if (r.role && !roleChoices(r.app).some((x) => x.name === r.role)) r.role = '';
    });

    const totalApps = (state.meta.apps || []).length + ((state.meta.sapRoles || []).length ? 1 : 0);
    const totalRolesCount = list.filter((a) => a !== SAP_TC_APP).reduce((acc, a) => acc + roleChoices(a).length, 0);
    const sapTcTxt = (state.meta.sapTcodes || []).length ? ` · ${plural(state.meta.sapTcodes.length, 'SAP T-code')}` : '';
    if ($('#rcMetaCount')) $('#rcMetaCount').textContent = `${plural(totalApps, 'application')} · ${plural(totalRolesCount, 'role')}${sapTcTxt}`;

    const isSingle = state.rcMode === 'single';
    const isSame = state.rcMode === 'same';
    const adds = rcAdditions();
    const minRows = isSingle ? 1 : 2;

    const rowHtml = (r, i) => {
      const taken = new Set(state.rcRows.filter((x, j) => j !== i && x.app === r.app && x.role).map((x) => x.role));
      const choices = roleChoices(r.app);
      const sel = choices.find((x) => x.name === r.role);
      const noun = r.app === SAP_APP ? 'SAP role' : r.app === SAP_TC_APP ? 'SAP T-code' : r.app === 'TEG' ? 'module' : 'role';
      const opt = (x) => {
        const tk = taken.has(x.name);
        return `<option value="${esc(x.name)}" ${x.name === r.role ? 'selected' : ''} ${tk ? 'disabled' : ''}>${esc(x.name)}${tk ? '  (selected in another row)' : x.counted ? '' : ' (not counted)'}</option>`;
      };
      const appCell = isSame
        ? `<select class="prow-app" data-f="app" disabled aria-label="Application, row ${i + 1}"><option selected>${esc(r.app)}</option></select>`
        : `<select class="prow-app" data-f="app" aria-label="Application, row ${i + 1}">${list.map((a) => `<option ${a === r.app ? 'selected' : ''}>${esc(a)}</option>`).join('')}</select>`;
      return `<div class="prow ${r.role ? '' : 'empty'}" data-i="${i}">
        <span class="prow-n" aria-hidden="true">${i + 1}</span>
        ${appCell}
        <select class="prow-role" data-f="role" aria-label="Role, row ${i + 1}"><option value="">Select a ${noun}…</option>${choices.map(opt).join('')}</select>
        <span class="prow-meta" title="${esc(sel ? sel.meta : '')}">${sel ? esc(sel.meta) : ''}</span>
        <button type="button" class="rowbtn" data-rc-rm="${i}" aria-label="${state.rcRows.length <= minRows ? 'Clear' : 'Remove'} row ${i + 1}" ${state.rcRows.length <= minRows && !r.role ? 'disabled' : ''}>−</button>
      </div>`;
    };

    let pickerHtml = '';
    if (isSame) {
      const sharedApp = state.rcRows[0].app;
      pickerHtml += `<div class="rc-same-app">
        <label for="rcSharedApp">Application (same app for all roles below)</label>
        <select id="rcSharedApp">${list.map((a) => `<option ${a === sharedApp ? 'selected' : ''}>${esc(a)}</option>`).join('')}</select>
        <span class="muted small">${plural(roleChoices(sharedApp).length, sharedApp === SAP_APP ? 'SAP role' : sharedApp === SAP_TC_APP ? 'SAP T-code' : 'role')} available</span>
      </div>`;
    }
    pickerHtml += `
      <div class="prows" role="group" aria-label="Roles to check">
        <div class="prow prow-h" aria-hidden="true"><span></span><span>Application</span><span>Role</span><span>Details</span><span></span></div>
        ${state.rcRows.map(rowHtml).join('')}
      </div>
      <div class="pfoot">
        ${isSingle ? '' : '<button type="button" class="btn" id="rcAdd">+ Add role</button>'}
        ${adds.length || state.rcRows.length > minRows ? '<button type="button" class="btn ghost small" id="rcClear">Clear</button>' : ''}
        <span class="count">${adds.length ? `${plural(adds.length, 'role')} selected` : (isSingle ? 'Select a role to inspect' : 'Select 2 or more roles to compare')}</span>
      </div>`;
    $('#rcPicker').innerHTML = pickerHtml;

    if ($('#rcSharedApp')) {
      $('#rcSharedApp').onchange = (e) => {
        const newApp = e.target.value;
        state.rcRows = state.rcRows.map(() => ({ app: newApp, role: '' }));
        state.rcAssessed = null; state.rcFilter = 'all'; state.rcFocus = { i: 0, f: 'role' };
        renderRoleCheck();
      };
    }
    $$('#rcPicker .prow[data-i] select').forEach((sel) => (sel.onchange = () => {
      const r = state.rcRows[+sel.closest('.prow').dataset.i];
      if (sel.dataset.f === 'app') { r.app = sel.value; r.role = ''; state.rcFocus = { i: state.rcRows.indexOf(r), f: 'role' }; }
      else r.role = sel.value;
      state.rcAssessed = null; state.rcFilter = 'all';
      renderRoleCheck();
    }));
    $$('#rcPicker [data-rc-rm]').forEach((b) => (b.onclick = () => {
      const i = +b.dataset.rcRm;
      if (state.rcRows.length <= minRows) state.rcRows[i].role = ''; else state.rcRows.splice(i, 1);
      state.rcAssessed = null; state.rcFilter = 'all';
      renderRoleCheck();
    }));
    if ($('#rcAdd')) {
      $('#rcAdd').onclick = () => {
        const last = state.rcRows[state.rcRows.length - 1];
        const nextApp = isSame ? state.rcRows[0].app : (last ? last.app : defaultApp(list));
        state.rcRows.push({ app: nextApp, role: '' });
        state.rcFocus = { i: state.rcRows.length - 1, f: 'role' };
        renderRoleCheck();
      };
    }
    if ($('#rcClear')) {
      $('#rcClear').onclick = () => {
        state.rcAssessed = null; state.rcFilter = 'all';
        if (isSingle) state.rcRows = [{ app: state.rcRows[0].app, role: '' }];
        else if (isSame) state.rcRows = [{ app: state.rcRows[0].app, role: '' }, { app: state.rcRows[0].app, role: '' }];
        else { const a0 = state.rcRows[0].app; state.rcRows = [{ app: a0, role: '' }, { app: list.find((a) => a !== a0) || a0, role: '' }]; }
        renderRoleCheck();
      };
    }
    if (state.rcFocus) {
      const el = $(`#rcPicker .prow[data-i="${state.rcFocus.i}"] [data-f="${state.rcFocus.f}"]`);
      if (el) el.focus();
      state.rcFocus = null;
    }
    triggerRoleAssessment();
  }

  let rcSeq = 0;
  async function triggerRoleAssessment() {
    const adds = rcAdditions();
    const accCard = $('#rcAccessCard'), resWrap = $('#rcResultWrap');
    if (!adds.length) {
      accCard.classList.add('hidden');
      resWrap.classList.remove('hidden');
      const totalRisks = state.meta ? state.meta.totalRules : 0;
      const hint = state.rcMode === 'single'
        ? 'Pick an application and role above to view its functions and check for any conflicts within that role.'
        : state.rcMode === 'same'
          ? 'Pick an application and two (or more) roles above to check conflicts within each role and between them.'
          : 'Pick roles across two (or more) applications (including SAP roles or SAP T-Codes) to check cross-app and Inter-SAP conflicts.';
      $('#rcResult').innerHTML = `<div class="sim-empty"><div class="se-icon">?</div><div><b>Select role(s) above to run the check</b><span>${hint} (${plural(totalRisks, 'risk rule')} loaded.)</span></div></div>`;
      return;
    }
    const sig = rowSig(adds);
    if (state.rcAssessed && state.rcAssessed.sig === sig) {
      renderRoleResults(state.rcAssessed.res);
      return;
    }
    const seq = ++rcSeq;
    accCard.classList.add('hidden');
    resWrap.classList.remove('hidden');
    $('#rcResult').innerHTML = `<div class="verdict pend"><div class="vd-icon">…</div><div><div class="vd-title">Analyzing role conflicts on server…</div><div class="vd-sub">Inspecting functions, access levels, and SoD rules for ${plural(adds.length, 'role')}.</div></div></div>`;
    try {
      const res = await api('/api/check/roles', { method: 'POST', body: { additions: adds } });
      if (seq !== rcSeq) return;
      state.rcAssessed = { sig, res };
      renderRoleResults(res);
    } catch (err) {
      if (seq !== rcSeq) return;
      $('#rcResult').innerHTML = `<div class="banner warn slim"><div>${esc(err.message)}</div></div>`;
    }
  }

  function renderRoleResults(res) {
    const { adds, infos } = res;
    const accCard = $('#rcAccessCard'), resWrap = $('#rcResultWrap');
    accCard.classList.remove('hidden');
    $('#rcAccess').innerHTML = `<div class="rc-access-grid">${infos.map(({ info, usersN, singleStat }, idx) => {
      const conflictBadge = singleStat
        ? (singleStat.risks ? `<span class="pill bad">${plural(singleStat.risks, 'internal conflict')}</span>` : `<span class="pill good">0 internal conflicts</span>`)
        : '';
      const countLbl = info.isSapTc
        ? `${plural(info.matchingSapRoles || 0, 'SAP role')} in extract`
        : info.kind === 'sap'
          ? `${plural(info.totalCount, 'T-code')}${info.inScopeCount ? ` (${info.inScopeCount} in SoD scope)` : ''}`
          : plural(info.totalCount, 'function');
      let bodyHtml = '';
      if (info.items && info.items.length) {
        const openAttr = adds.length === 1 ? 'open' : '';
        if (info.isSapTc) {
          bodyHtml = `<details class="rc-fn-details" ${openAttr}><summary>View ${plural(info.items.length, 'SAP role')} in extract holding ${esc(info.code)}</summary>
            ${info.items.length > 10 ? `<input type="search" class="rc-fn-filter" data-rc-fnq="${idx}" placeholder="Filter SAP roles…">` : ''}
            <div class="rc-fn-list" data-rc-fnlist="${idx}"><div class="rc-tcode-wrap">${info.items.map((f) => `<span class="tag mono" data-rc-item="${esc(lc(f.id + ' ' + f.detail))}" title="${esc(f.detail || 'SAP Role')}">${esc(f.id)}</span>`).join('')}</div></div></details>`;
        } else if (info.kind === 'sap') {
          bodyHtml = `<details class="rc-fn-details" ${openAttr}><summary>View ${plural(info.items.length, 'SAP T-code')}</summary>
            ${info.items.length > 15 ? `<input type="search" class="rc-fn-filter" data-rc-fnq="${idx}" placeholder="Filter T-codes…">` : ''}
            <div class="rc-fn-list" data-rc-fnlist="${idx}"><div class="rc-tcode-wrap">${info.items.map((f) => `<span class="tag mono ${f.detail ? 'tag-req' : ''}" data-rc-item="${esc(lc(f.id))}" title="${esc(f.detail || 'SAP T-code')}">${esc(f.id)}</span>`).join('')}</div></div></details>`;
        } else {
          bodyHtml = `<details class="rc-fn-details" ${openAttr}><summary>View ${plural(info.items.length, 'function')} &amp; access level</summary>
            ${info.items.length > 8 ? `<input type="search" class="rc-fn-filter" data-rc-fnq="${idx}" placeholder="Filter functions or access level…">` : ''}
            <div class="rc-fn-list" data-rc-fnlist="${idx}">${info.items.map((f) => `<div class="rc-fn-row" data-rc-item="${esc(lc(f.id + ' ' + f.name + ' ' + f.detail))}"><span class="rc-fn-id">${esc(f.id)}</span><span class="rc-fn-nm">${esc(f.name || '—')}</span>${f.detail ? `<span class="rc-fn-det">${esc(f.detail)}</span>` : ''}</div>`).join('')}</div></details>`;
        }
      } else {
        bodyHtml = `<div class="muted small">${info.isSapTc ? 'No roles in the S4 single-role extract hold this T-code (likely assigned via derived ZD_ roles).' : info.totalCount ? `${countLbl} mapped in the register.` : 'No functions or T-codes listed for this role.'}</div>`;
      }
      return `<div class="rc-card">
        <div class="rc-card-head"><div><span class="tag">${esc(info.app)}</span> <h3>${esc(info.role)}</h3></div>${conflictBadge}</div>
        <div class="rc-meta-row">
          <span class="tag">${esc(info.badge)}</span>
          <span class="tag">${esc(countLbl)}</span>
          ${info.isSapTc
            ? `<span class="tag">Linked apps: ${esc((info.linkedApps || []).join(', ') || '—')}</span><span class="tag">${plural(info.ruleCount || 0, 'Inter-SAP rule')}</span>`
            : `<span class="tag">${plural(usersN, 'user')} currently hold${usersN === 1 ? 's' : ''} this</span>`}
          ${info.counted === false ? '<span class="pill warn">Not counted in SAP rules</span>' : ''}
        </div>
        ${bodyHtml}
      </div>`;
    }).join('')}</div>`;

    $$('#rcAccess [data-rc-fnq]').forEach((inp) => (inp.oninput = () => {
      const q = lc(inp.value);
      const box = $(`#rcAccess [data-rc-fnlist="${inp.dataset.rcFnq}"]`);
      if (!box) return;
      $$('[data-rc-item]', box).forEach((el) => el.classList.toggle('hidden', !!q && !el.dataset.rcItem.includes(q)));
    }));

    resWrap.classList.remove('hidden');
    const el = $('#rcResult');
    const totalRisksLoaded = state.meta ? state.meta.totalRules : 0;
    const totalN = (res.totalRiskIds || []).length;
    const lvAll = levelCounts(res.enrichedRows);
    const betweenN = (res.betweenRiskIds || []).length;
    const withinN = (res.withinRiskIds || []).length;
    const singleMode = adds.length === 1;
    const sameAppAll = uniq(adds.map((x) => x.app)).length === 1;
    const hasSap = adds.some((x) => x.app === SAP_APP || x.app === SAP_TC_APP);

    let html = '';
    if (singleMode) {
      const r0 = adds[0], uCount = infos[0].usersN;
      const pairNote = res.enrichedRows.length > totalN ? ` (${plural(res.enrichedRows.length, 'underlying function pair')})` : '';
      html += `<div class="kpis">
        <div class="kpi"><div class="k-lbl">Role status</div><div class="v"><span class="pill ${totalN ? 'bad' : 'good'}">${totalN ? 'Inherent Conflict' : 'Clean Role'}</span></div><div class="k-sub">${totalN ? 'Conflicts exist inside this role' : 'No conflicts inside this role'}</div></div>
        <div class="kpi"><div class="k-lbl">Rules checked</div><div class="v">${fmt(res.checkedRules)}</div><div class="k-sub">${fmt(totalRisksLoaded)} loaded${hasSap ? '' : ' · add a SAP role/T-code to include SAP rules'}</div></div>
        <div class="kpi"><div class="k-lbl">Within-role risks</div><div class="v">${fmt(totalN)}</div><div class="k-sub">${totalN ? `${lvAll.high} High · ${lvAll.med} Medium · ${lvAll.low} Low` : '0 High · 0 Medium · 0 Low'}</div></div>
        <div class="kpi"><div class="k-lbl">${r0.app === SAP_TC_APP ? 'SAP roles in extract' : 'Users with this role'}</div><div class="v">${fmt(uCount)}</div><div class="k-sub">${r0.app === SAP_TC_APP ? 'Roles in S4 file holding this T-code' : (uCount ? 'Currently assigned in loaded data' : 'No users currently mapped')}</div></div>
      </div>`;
      html += `<div class="verdict ${totalN ? 'bad' : 'good'}"><div class="vd-icon">${totalN ? '!' : '✓'}</div><div>
        <div class="vd-title">${totalN ? `Conflict within role – ${esc(r0.role)} has ${plural(totalN, 'inherent risk')}` : `Clean role – no SoD conflicts inside ${esc(r0.role)}`}</div>
        <div class="vd-sub">${totalN ? `${plural(totalN, 'SoD risk')}${pairNote} found inside <b>${esc(r0.app)} › ${esc(r0.role)}</b> alone.` : `Checked ${plural(res.checkedRules, 'rule')} against all functions in <b>${esc(r0.app)} › ${esc(r0.role)}</b>.`}${state.rcMode !== 'single' ? ' Select a second role above to also compare conflicts between roles.' : ''}</div></div>
        <div class="vd-actions noprint"><button type="button" class="btn small" id="rcXls">⬇ Download (Excel)</button><button type="button" class="btn small ghost" id="rcPrint">Print / PDF</button></div></div>`;
    } else {
      const betweenCrossN = uniq(res.betweenRows.filter((r) => r.app1 !== r.app2 || r.type === 'Inter').map((r) => r.riskId)).length;
      const betweenSameN = uniq(res.betweenRows.filter((r) => r.app1 === r.app2 && r.type !== 'Inter').map((r) => r.riskId)).length;
      const statusCls = betweenN ? 'bad' : (withinN ? 'warn' : 'good');
      const statusTxt = betweenN ? 'Conflict Between Roles' : (withinN ? 'Internal Conflicts Only' : 'Compatible Roles');
      const statusSub = betweenN ? 'Combining these roles creates SoD conflicts' : (withinN ? 'No new conflict between roles, but internal conflicts exist' : 'Safe to combine – 0 conflicts');
      const scopeDesc = sameAppAll ? `within ${esc(adds[0].app)}` : `across ${uniq(adds.map((x) => x.app)).map(esc).join(' & ')}`;
      html += `<div class="kpis">
        <div class="kpi"><div class="k-lbl">Combination status</div><div class="v"><span class="pill ${statusCls}">${statusTxt}</span></div><div class="k-sub">${statusSub}</div></div>
        <div class="kpi"><div class="k-lbl">Between-roles risks</div><div class="v">${fmt(betweenN)}</div><div class="k-sub">${betweenN ? `${betweenSameN} Same-app · ${betweenCrossN} Cross-app / SAP` : 'None created by combining'}</div></div>
        <div class="kpi"><div class="k-lbl">Within-role risks</div><div class="v">${fmt(withinN)}</div><div class="k-sub">Already inside individual role(s)</div></div>
        <div class="kpi"><div class="k-lbl">Total combined risks</div><div class="v">${fmt(totalN)}</div><div class="k-sub">${totalN ? `${lvAll.high} High · ${lvAll.med} Medium · ${lvAll.low} Low` : '0 High · 0 Medium · 0 Low'}</div></div>
      </div>`;
      html += `<div class="verdict ${statusCls}"><div class="vd-icon">${betweenN || withinN ? '!' : '✓'}</div><div>
        <div class="vd-title">${betweenN ? `Conflict – combining these roles creates ${plural(betweenN, 'between-role risk')}` : withinN ? `No conflict between these roles – ${plural(withinN, 'within-role risk')} exist inside individual role(s)` : `Compatible – no conflicts found ${scopeDesc}`}</div>
        <div class="vd-sub">Checked ${plural(res.checkedRules, 'rule')} across ${adds.map((x) => `<b>${esc(x.app)} › ${esc(x.role)}</b>`).join(' + ')}.</div></div>
        <div class="vd-actions noprint"><button type="button" class="btn small" id="rcXls">⬇ Download (Excel)</button><button type="button" class="btn small ghost" id="rcPrint">Print / PDF</button></div></div>`;
    }
    if (res.notes && res.notes.length) html += `<div class="banner slim">${res.notes.map(esc).join('<br>')}</div>`;

    if (res.enrichedRows.length) {
      if (!singleMode) {
        if (state.rcFilter === 'between' && !res.betweenRows.length) state.rcFilter = 'all';
        if (state.rcFilter === 'within' && !res.withinRows.length) state.rcFilter = 'all';
        html += `<div class="rc-filters noprint">
          <button type="button" class="rc-fbtn ${state.rcFilter === 'all' ? 'on' : ''}" data-rc-flt="all">All (${plural(totalN, 'risk')})</button>
          <button type="button" class="rc-fbtn ${state.rcFilter === 'between' ? 'on' : ''}" data-rc-flt="between">Between roles only (${plural(betweenN, 'risk')})</button>
          <button type="button" class="rc-fbtn ${state.rcFilter === 'within' ? 'on' : ''}" data-rc-flt="within">Within role only (${plural(withinN, 'risk')})</button>
        </div>`;
      }
      html += `<div class="card flush"><div class="pad-x top" id="rcTbl"></div></div>`;
    }
    el.innerHTML = html;

    $('#rcPrint').onclick = () => window.print();
    $('#rcXls').onclick = () => downloadExcel('/api/check/roles/export', { method: 'POST', body: { additions: adds } });
    $$('#rcResult [data-rc-flt]').forEach((b) => (b.onclick = () => { state.rcFilter = b.dataset.rcFlt; renderRoleResults(res); }));

    if (res.enrichedRows.length && $('#rcTbl')) {
      const rowsToShow = singleMode || state.rcFilter === 'all'
        ? res.enrichedRows
        : (state.rcFilter === 'between' ? res.betweenRows : res.withinRows);
      const scopeCol = {
        key: 'scopeLabel', label: 'Scope',
        render: (x) => `<span class="pill ${x.scopeKind === 'between' ? 'bad' : 'warn'}" title="${esc(x.scopeOwners ? 'Inherent in: ' + x.scopeOwners : 'Created by combining selected roles')}">${esc(x.scopeLabel)}</span>`,
        value: (x) => (x.scopeKind === 'between' ? '0 ' : '1 ') + x.scopeLabel,
      };
      renderConflictTable($('#rcTbl'), rowsToShow, {
        byScope: !singleMode,
        prefixCols: singleMode ? [] : [scopeCol],
        pageSize: 50,
        pairPageSize: 100,
        empty: 'No conflicts in this filter.',
      });
    }
  }

  // ============================================================ PAGE 1C – Assignment Log
  function ledgerDecisionMeta(d) {
    if (d === 'no-conflict') return { label: 'Approved (No Conflict)', cls: 'good', group: 'granted' };
    if (d === 'approved') return { label: 'Approved (With Conflict)', cls: 'good', group: 'approved' };
    if (d === 'mitigated') return { label: 'Approved with Mitigation', cls: 'warn', group: 'approved' };
    if (d === 'rejected') return { label: 'Rejected', cls: 'bad', group: 'rejected' };
    return { label: String(d || 'Recorded'), cls: 'n', group: 'granted' };
  }
  function ledgerStatusText(x) {
    return x.revokedAt ? 'Revoked' : x.decision === 'rejected' ? 'Blocked' : 'Active';
  }
  function ledgerTableCols() {
    return [
      { key: 'at', label: 'When', cls: 'nowrap', render: (x) => esc(new Date(x.at).toLocaleString()), value: (x) => x.at },
      { key: 'by', label: 'Saved By', cls: 'mono', value: (x) => x.by || '—' },
      { key: 'name', label: 'User', render: (x) => `<b>${esc(x.name)}</b><span class="log-sub">${esc([].concat(x.ids || [], x.emails || []).slice(0, 2).join(' · ') || '—')}</span>`, value: (x) => `${x.name} ${(x.ids || []).join(' ')} ${(x.emails || []).join(' ')}` },
      { key: 'items', label: 'Access (App › Role)', render: (x) => `<div class="log-tags">${(x.items || []).map((it) => `<span class="tag">${esc(it.app)}: ${esc(it.role)}</span>`).join('')}</div>`, value: (x) => (x.items || []).map((it) => `${it.app} ${it.role}`).join(', ') },
      { key: 'decision', label: 'Decision', render: (x) => { const m = ledgerDecisionMeta(x.decision); return `<span class="pill ${m.cls}">${esc(m.label)}</span>`; }, value: (x) => ledgerDecisionMeta(x.decision).label },
      { key: 'status', label: 'Status', render: (x) => {
        if (x.revokedAt) return `<span class="pill n">Revoked</span><span class="log-sub">${esc(new Date(x.revokedAt).toLocaleString())} by <b>${esc(x.revokedBy || '')}</b>${x.revokeNote ? ' · ' + esc(x.revokeNote) : ''}</span>`;
        if (x.decision === 'rejected') return '<span class="pill bad">Blocked</span>';
        return '<span class="pill good">Active</span>';
      }, value: (x) => `${ledgerStatusText(x)} ${x.revokedBy || ''} ${x.revokeNote || ''}`.trim() },
      { key: 'newConflicts', label: 'Conflicts', cls: 'mono', render: (x) => (x.newConflicts && x.newConflicts.length) ? x.newConflicts.map((c) => `<span class="tag tag-inter">${esc(c)}</span>`).join(' ') : '<span class="muted">None</span>', value: (x) => (x.newConflicts || []).join(', ') || 'None' },
      { key: 'approver', label: 'Approver & Remarks', cls: 'wrap', render: (x) => {
        const apv = x.approver || x.by || '';
        return (apv || x.note) ? `${apv ? `<b class="mono">${esc(apv)}</b>` : ''}${x.note ? `<span class="log-sub">${esc(x.note)}</span>` : ''}` : '<span class="muted">—</span>';
      }, value: (x) => `${x.approver || x.by || ''} ${x.note || ''}`.trim() },
      { key: 'id', label: '', cls: 'nowrap noprint', render: (x) => (!x.revokedAt && x.decision !== 'rejected') ? `<button type="button" class="btn small ghost" data-led-rm="${esc(x.id)}">Revoke</button>` : '<span class="muted small">Logged</span>', value: () => '' },
    ];
  }

  async function revokeLedgerEntry(id) {
    const list = state.page === 'data' && state.admin ? state.admin.ledger : state.ledger;
    const e = (list || []).find((l) => String(l.id) === String(id));
    if (!e || e.decision === 'rejected' || e.revokedAt) return;
    const itemsTxt = (e.items || []).map((x) => `${x.app} › ${x.role}`).join(', ');
    const reason = window.prompt(
      `Revoke this access grant?\n\nUser: ${e.name}\nAccess: ${itemsTxt}\n\nThis removes the role(s) from the user's active access while keeping the full grant and revocation record permanently in the audit log.\n\nReason for revoking (required):`,
      ''
    );
    if (reason === null) return;
    if (!reason.trim()) { toast('Enter a reason to revoke access.', 'warn'); return; }
    overlay(true, 'Revoking access', 'Updating centralized audit log…');
    try {
      await api(`/api/assignments/${encodeURIComponent(id)}/revoke`, { method: 'POST', body: { reason: reason.trim() } });
      if (state.selKey && e.key === state.selKey) {
        state.profile = await api(`/api/users/${encodeURIComponent(state.selKey)}`);
        state.assessed = null;
      }
      if (state.page === 'data') await loadAdminOverview();
      else await loadAndRenderLedger();
      toast(`Access revoked for ${e.name}. Full audit history retained.`, 'good');
    } catch (err) {
      toast(err.message, 'warn');
    } finally {
      overlay(false);
    }
  }

  async function loadAndRenderLedger() {
    try {
      const res = await api('/api/assignments');
      state.ledger = res.entries || [];
      updateLogTabBadge(state.ledger.length);
      renderLedgerView();
    } catch (err) {
      toast(err.message, 'warn');
    }
  }

  function renderLedgerView() {
    const list = state.ledger || [];
    const nTotal = list.length;
    const nActive = list.filter((l) => l.decision !== 'rejected' && !l.revokedAt).length;
    const nNoConf = list.filter((l) => l.decision === 'no-conflict' && !l.revokedAt).length;
    const nApvConf = list.filter((l) => (l.decision === 'approved' || l.decision === 'mitigated') && !l.revokedAt).length;
    const nRevoked = list.filter((l) => !!l.revokedAt).length;
    const nRej = list.filter((l) => l.decision === 'rejected').length;

    $('#ledgerCountTag').textContent = plural(nTotal, 'entry', 'entries');
    $('#ledgerKpis').innerHTML = `<div class="kpis">
      <div class="kpi"><div class="k-lbl">Total audit entries</div><div class="v">${fmt(nTotal)}</div><div class="k-sub">${plural(list.reduce((s, l) => s + (l.items ? l.items.length : 0), 0), 'role')} logged</div></div>
      <div class="kpi"><div class="k-lbl">Active grants</div><div class="v" style="color:var(--good)">${fmt(nActive)}</div><div class="k-sub">${nNoConf} no-conflict · ${nApvConf} approved/mitigated</div></div>
      <div class="kpi"><div class="k-lbl">Revoked</div><div class="v" style="color:var(--warn-text)">${fmt(nRevoked)}</div><div class="k-sub">Removed – audit history kept</div></div>
      <div class="kpi"><div class="k-lbl">Rejected</div><div class="v" style="color:var(--bad)">${fmt(nRej)}</div><div class="k-sub">Blocked – no access granted</div></div>
    </div>`;
    const f = state.ledgerFilter || 'all';
    $('#ledgerBar').innerHTML = `
      <div class="rc-filters">
        <button type="button" class="rc-fbtn ${f === 'all' ? 'on' : ''}" data-lf="all">All (${nTotal})</button>
        <button type="button" class="rc-fbtn ${f === 'active' ? 'on' : ''}" data-lf="active">Active grants (${nActive})</button>
        <button type="button" class="rc-fbtn ${f === 'granted' ? 'on' : ''}" data-lf="granted">No conflict (${nNoConf})</button>
        <button type="button" class="rc-fbtn ${f === 'approved' ? 'on' : ''}" data-lf="approved">Approved / Mitigated (${nApvConf})</button>
        <button type="button" class="rc-fbtn ${f === 'revoked' ? 'on' : ''}" data-lf="revoked">Revoked (${nRevoked})</button>
        <button type="button" class="rc-fbtn ${f === 'rejected' ? 'on' : ''}" data-lf="rejected">Rejected (${nRej})</button>
      </div>
      <div class="log-actions">
        ${nTotal ? '<button type="button" class="btn small" id="ledgerViewXls">⬇ Download (Excel)</button><button type="button" class="btn small ghost" id="ledgerViewPrint">Print / PDF</button>' : ''}
      </div>`;
    $$('#ledgerBar [data-lf]').forEach((b) => (b.onclick = () => { state.ledgerFilter = b.dataset.lf; renderLedgerView(); }));
    if ($('#ledgerViewXls')) $('#ledgerViewXls').onclick = () => downloadExcel('/api/assignments/export');
    if ($('#ledgerViewPrint')) $('#ledgerViewPrint').onclick = () => window.print();

    const tblBox = $('#ledgerTbl');
    if (!nTotal) {
      tblBox.innerHTML = `<div class="sim-empty"><div class="se-icon">✓</div><div><b>No access assignments recorded yet</b><span>Go to <b>User access check</b>, select a user, assign role(s), and click <b>Save access</b>. Every grant, rejection, and revocation is preserved here automatically.</span></div></div>`;
      return;
    }
    const filtered = f === 'all' ? list
      : f === 'active' ? list.filter((l) => l.decision !== 'rejected' && !l.revokedAt)
      : f === 'revoked' ? list.filter((l) => !!l.revokedAt)
      : f === 'rejected' ? list.filter((l) => l.decision === 'rejected')
      : list.filter((l) => !l.revokedAt && ledgerDecisionMeta(l.decision).group === f);
    dataTable(tblBox, ledgerTableCols(), filtered, { pageSize: 50, empty: 'No entries match this filter.' });
    tblBox.onclick = (e) => { const btn = e.target.closest('[data-led-rm]'); if (btn) revokeLedgerEntry(btn.dataset.ledRm); };
  }

  // ============================================================ PAGE 2 – Admin
  function wireDrop(zone, input, handler) {
    if (!zone || !input) return;
    input.onchange = () => { handler([...input.files]); input.value = ''; };
    zone.addEventListener('dragover', (e) => { e.preventDefault(); zone.classList.add('over'); });
    zone.addEventListener('dragleave', () => zone.classList.remove('over'));
    zone.addEventListener('drop', (e) => { e.preventDefault(); zone.classList.remove('over'); handler([...e.dataTransfer.files]); });
  }

  async function loadAdminOverview() {
    overlay(true, 'Loading Admin data', 'Fetching accounts, roles, rules, and audit logs…');
    try {
      state.admin = await api('/api/admin/overview');
      state.meta = state.admin.meta;
      state.draftMode = state.admin.mode;
      state.draftSettings = JSON.parse(JSON.stringify(state.admin.settings));
      renderAdmin();
    } catch (err) {
      toast(err.message, 'warn');
    } finally {
      overlay(false);
    }
  }

  function renderAdmin() {
    if (!state.admin) return;
    const d = state.admin;
    $('#dataInfo').textContent = `Data packed on ${new Date(d.builtAt).toLocaleString()} · ${fmt(d.meta.peopleCount)} people · ${fmt(d.meta.totalRules)} active rules.`;
    renderAccounts();
    renderRoleImport();
    renderAddedUsers();
    renderActivityLog();
    renderAdminLedger();
    renderServerFiles();
    renderCustomRisks();
    renderRules();
  }

  // ---- 1. Manage Login Accounts
  let pwModalTarget = null;
  function openPwModal(id, username) {
    pwModalTarget = { id, username };
    $('#pwModalTitle').textContent = `Reset password · ${username}`;
    $('#pwModalSub').textContent = 'Setting a new password will sign out any active session for this account.';
    $('#pwModalInput').value = '';
    resetPasswordField('pwModalInput');
    $('#pwModalErr').classList.add('hidden');
    $('#pwModal').classList.add('on');
    $('#pwModalInput').focus();
  }
  function closePwModal() {
    pwModalTarget = null;
    $('#pwModalInput').value = '';
    resetPasswordField('pwModalInput');
    $('#pwModalErr').classList.add('hidden');
    $('#pwModal').classList.remove('on');
  }
  if ($('#pwModalCancel')) $('#pwModalCancel').onclick = closePwModal;
  if ($('#pwModal')) {
    $('#pwModal').onclick = (e) => { if (e.target === $('#pwModal')) closePwModal(); };
  }
  if ($('#pwModalForm')) {
    $('#pwModalForm').onsubmit = async (e) => {
      e.preventDefault();
      if (!pwModalTarget) return;
      const pw = $('#pwModalInput').value;
      const errEl = $('#pwModalErr');
      if (pw.length < 8) {
        errEl.textContent = 'Password must be at least 8 characters.';
        errEl.classList.remove('hidden');
        return;
      }
      errEl.classList.add('hidden');
      $('#pwModalSave').disabled = true;
      try {
        const { id, username } = pwModalTarget;
        await api(`/api/admin/accounts/${id}/password`, { method: 'PATCH', body: { password: pw } });
        closePwModal();
        toast(`Password updated for ${username}.`, 'good');
        await loadAdminOverview();
      } catch (err) {
        errEl.textContent = err.message;
        errEl.classList.remove('hidden');
      } finally {
        $('#pwModalSave').disabled = false;
      }
    };
  }

  function renderAccounts() {
    const accs = (state.admin && state.admin.accounts) || [];
    $('#accCountTag').textContent = plural(accs.length, 'account');
    $('#accList').innerHTML = `<table class="t"><thead><tr><th>Username</th><th>Display Name</th><th>Role</th><th>Status</th><th>Session</th><th>Created</th><th>Last Login</th><th></th></tr></thead><tbody>${accs.map((a) => {
      const isSelf = state.user && a.id === state.user.id;
      const sessPill = a.hasActiveSession
        ? `<span class="pill info">${isSelf ? 'Current' : 'Signed in'}</span>`
        : '<span class="muted small">Offline</span>';
      return `<tr>
        <td class="mono"><b>${esc(a.username)}</b>${isSelf ? ' <span class="tag tag-custom">You</span>' : ''}</td>
        <td>${esc(a.displayName || '—')}</td>
        <td><span class="tag ${a.role === 'admin' ? 'tag-req' : ''}">${esc(a.role === 'admin' ? 'Admin' : 'Viewer')}</span></td>
        <td><span class="pill ${a.isActive ? 'good' : 'bad'}">${a.isActive ? 'Active' : 'Disabled'}</span></td>
        <td>${sessPill}</td>
        <td class="small muted">${esc(new Date(a.createdAt).toLocaleDateString())} · ${esc(a.createdBy)}</td>
        <td class="small muted">${a.lastLoginAt ? esc(new Date(a.lastLoginAt).toLocaleString()) : 'Never'}</td>
        <td class="nowrap">
          <button type="button" class="btn small ghost" data-acc-pw="${a.id}" data-acc-u="${esc(a.username)}">Reset password</button>
          ${!isSelf && a.hasActiveSession ? `<button type="button" class="btn small ghost" data-acc-end="${a.id}" data-acc-u="${esc(a.username)}">End session</button>` : ''}
          ${isSelf ? '' : `<button type="button" class="btn small ghost ${a.isActive ? 'btn-danger-txt' : ''}" data-acc-tog="${a.id}" data-acc-next="${a.isActive ? '0' : '1'}" data-acc-u="${esc(a.username)}">${a.isActive ? 'Disable' : 'Enable'}</button>`}
        </td>
      </tr>`;
    }).join('')}</tbody></table>`;

    $$('#accList [data-acc-pw]').forEach((b) => (b.onclick = () => openPwModal(b.dataset.accPw, b.dataset.accU)));

    $$('#accList [data-acc-end]').forEach((b) => (b.onclick = async () => {
      if (!window.confirm(`End the active session for "${b.dataset.accU}"?\n\nThey will be signed out immediately.`)) return;
      try {
        await api(`/api/admin/accounts/${b.dataset.accEnd}/end-session`, { method: 'POST' });
        toast(`Active session ended for ${b.dataset.accU}.`, 'good');
        await loadAdminOverview();
      } catch (err) { toast(err.message, 'warn'); }
    }));

    $$('#accList [data-acc-tog]').forEach((b) => (b.onclick = async () => {
      const next = b.dataset.accNext === '1';
      if (!window.confirm(`${next ? 'Enable' : 'Disable'} account "${b.dataset.accU}"?${next ? '' : '\n\nAny active sessions for this user will be signed out immediately.'}`)) return;
      try {
        await api(`/api/admin/accounts/${b.dataset.accTog}/status`, { method: 'PATCH', body: { isActive: next } });
        toast(`Account ${b.dataset.accU} ${next ? 'enabled' : 'disabled'}.`, 'good');
        await loadAdminOverview();
      } catch (err) { toast(err.message, 'warn'); }
    }));
  }

  $('#accForm').onsubmit = async (e) => {
    e.preventDefault();
    const username = lc($('#accUsername').value);
    const displayName = $('#accDisplay').value.trim();
    const role = $('#accRole').value;
    const password = $('#accPass').value;
    if (!username || !password) { toast('Enter username and password (8+ chars).', 'warn'); return; }
    try {
      await api('/api/admin/accounts', { method: 'POST', body: { username, displayName, role, password } });
      $('#accUsername').value = ''; $('#accDisplay').value = ''; $('#accPass').value = '';
      resetPasswordField('accPass');
      toast(`Created ${role} account "${username}".`, 'good');
      await loadAdminOverview();
    } catch (err) { toast(err.message, 'warn'); }
  };

  // ---- 2. Upload Roles & Functions
  function fileReportHtml(report) {
    return `<div class="ri-files">${(report || []).map((f) => f.problem
      ? `<div class="ri-file bad"><span class="ri-ic">✗</span><div><b>${esc(f.name)}</b> – nothing was read.<br><span class="muted">${esc(f.problem)}</span></div></div>`
      : `<div class="ri-file ok"><span class="ri-ic">✓</span><div><b>${esc(f.name)}</b> – read ${plural(f.roles, 'role')} for ${esc((f.apps || []).join(', '))} (${plural(f.rows, 'function line')})${f.skipped ? `<br><span class="muted">${plural(f.skipped, 'blank or note row')} ignored.</span>` : ''}</div></div>`).join('')}</div>`;
  }
  const fnTxt = (f) => `${f.id}${f.name ? ' – ' + f.name : ''}${f.detail ? ' (' + f.detail + ')' : ''}`;

  async function handleRoleUpload(files) {
    if (!files || !files.length) return;
    const fd = new FormData();
    fd.append('defaultApp', $('#riDefApp').value || '');
    files.forEach((f) => fd.append('files', f));
    overlay(true, 'Parsing upload on server', 'Comparing against loaded roles and risk rules…');
    try {
      state.riPending = await api('/api/admin/roles/preview', { method: 'POST', body: fd });
      renderRoleImport();
    } catch (err) {
      toast(err.message, 'warn');
    } finally {
      overlay(false);
    }
  }

  function renderRoleImport() {
    const defs = (state.admin && state.admin.roleOverlayDefs) || [];
    const apps = (state.meta && state.meta.apps) || [];
    $('#riCountTag').textContent = plural(uniq(defs.map((d) => d.app + '|' + lc(d.role))).length, 'imported role');
    $('#riClear').classList.toggle('hidden', !defs.length);
    const keep = $('#riDefApp').value;
    $('#riDefApp').innerHTML = '<option value="">(file must have an Application column)</option>' + apps.map((a) => `<option ${a === keep ? 'selected' : ''}>${esc(a)}</option>`).join('');
    $('#riList').innerHTML = defs.length
      ? `<p class="muted small">${plural(uniq(defs.map((d) => d.app + '|' + lc(d.role))).length, 'imported role')} from ${plural(uniq(defs.map((d) => d.batch || d.file)).length, 'upload')} – open <b>4. Admin activity log</b> below to inspect rows or revert an upload.</p>`
      : '<p class="muted small">Nothing imported yet.</p>';

    // Suggested rules
    const sgBox = $('#riSuggest');
    const sgList = (state.admin && state.admin.suggestedRules) || [];
    if (!sgList.length) {
      sgBox.innerHTML = '';
    } else {
      sgBox.innerHTML = `<div class="card flush"><div class="card-head pad"><div><h2>Suggested risk rules</h2><p class="card-sub">Guessed from imported function names – review and tick the combinations that represent a real risk.</p></div></div>
        <div class="pad-x"><table class="t"><thead><tr><th></th><th>Application</th><th>Type</th><th>Level</th><th>One person should not hold both</th><th>Why</th></tr></thead><tbody>${sgList.map((x, i) => `<tr><td><input type="checkbox" data-sg="${i}" ${/possible/.test(x.kind) ? '' : 'checked'}></td><td>${esc(x.app)}</td><td>${esc(x.kind)}</td><td>${pill(x.level)}</td><td>${esc(x.fnNames[0])} <b>+</b> ${esc(x.fnNames[1])}</td><td class="muted small">${esc(x.reason)}</td></tr>`).join('')}</tbody></table>
        <div class="cr-bar"><button type="button" class="btn primary small" id="sgAdd">Add ticked rules</button></div></div></div>`;
      $('#sgAdd').onclick = async () => {
        const pick = $$('#riSuggest [data-sg]').filter((c) => c.checked).map((c) => sgList[+c.dataset.sg]);
        if (!pick.length) { toast('Tick at least one rule to add.', 'warn'); return; }
        try {
          await api('/api/admin/roles/suggestions/apply', { method: 'POST', body: { rules: pick } });
          toast(`Added ${plural(pick.length, 'suggested rule')}.`, 'good');
          await loadAdminOverview();
        } catch (err) { toast(err.message, 'warn'); }
      };
    }

    // Pending import preview
    const pv = $('#riPreview');
    if (!state.riPending) { pv.innerHTML = ''; return; }
    const p = state.riPending, d = p.diff, c = d.counts, stLbl = { new: 'New role', changed: 'Differs', same: 'Identical' };
    if (!d.entries.length && !(p.rules && p.rules.length)) {
      pv.innerHTML = fileReportHtml(p.report);
      return;
    }
    let h = fileReportHtml(p.report) + `<div class="ri-sum"><b>${esc(p.file)}</b>: ${plural(c.roles, 'role')} – <span class="pill good">${c.new} new</span> <span class="pill warn">${c.changed} differ</span> <span class="pill n">${c.same} identical</span>${d.duplicates ? ` · ${plural(d.duplicates, 'duplicate row')} ignored` : ''}</div>`;
    const w = (p.warnings || []).concat(d.conflictsInFile || []);
    if (w.length) h += `<div class="banner warn slim"><div>${w.slice(0, 8).map(esc).join('<br>')}</div></div>`;
    h += `<div class="ri-sum">Conflict rules in file: <span class="pill ${p.rules.length ? 'good' : 'n'}">${p.rules.length} new</span> <span class="pill n">${p.rulesAlready} already loaded</span></div>`;
    if (p.rules.length) {
      h += `<details class="card flush fold" open><summary class="card-head pad"><div><h2>New conflict rules that will be added</h2></div><span class="more">Show</span></summary><div class="pad-x"><table class="t"><thead><tr><th>Risk ID</th><th>Level</th><th>Description</th><th>Sides</th></tr></thead><tbody>${p.rules.map((x) => `<tr><td class="mono"><b>${esc(x.riskId)}</b></td><td>${pill(x.level)}</td><td>${esc(x.desc)}</td><td class="mono">${x.sides.map((sd) => esc(sd.join(' + '))).join('  ⟷  ')}</td></tr>`).join('')}</tbody></table></div></details>`;
    }
    h += `<div class="tbl-wrap"><table class="t ri-t"><thead><tr><th>Application</th><th>Role</th><th>Status</th><th>Existing</th><th>In new file</th><th>Difference</th><th>Action</th></tr></thead><tbody>`;
    d.entries.forEach((e, i) => {
      const diff = [];
      if (e.added.length) diff.push(`<span class="ri-add">+ ${e.added.length} added: ${esc(e.added.join(', '))}</span>`);
      if (e.removed.length) diff.push(`<span class="ri-rem">− ${e.removed.length} not in file: ${esc(e.removed.join(', '))}</span>`);
      if (e.levelChanged.length) diff.push(`<span class="ri-chg">~ access changed: ${esc(e.levelChanged.map((x) => `${x.id} ${x.from || '—'} → ${x.to}`).join('; '))}</span>`);
      if (e.newApp) diff.push('<span class="ri-add">new application</span>');
      if (e.unknownFns.length) diff.push(`<span class="ri-chg">unknown function(s): ${esc(e.unknownFns.join(', '))}</span>`);
      if (e.status === 'same') diff.push('<span class="muted">no difference</span>');
      h += `<tr class="ri-${e.status}"><td><b>${esc(e.app)}</b></td><td>${esc(e.role)}</td><td><span class="pill ${e.status === 'new' ? 'good' : e.status === 'changed' ? 'warn' : 'n'}">${stLbl[e.status]}</span></td>
        <td class="ri-fn"><div class="ri-scroll">${e.existing.length ? e.existing.map((f) => `<div>${esc(fnTxt(f))}</div>`).join('') : '<span class="muted">—</span>'}</div></td>
        <td class="ri-fn"><div class="ri-scroll">${e.incoming.map((f) => `<div class="${e.added.includes(f.id) ? 'ri-add' : ''}">${esc(fnTxt(f))}</div>`).join('')}</div></td>
        <td><div class="ri-scroll">${diff.join('<br>')}</div></td>
        <td><select data-riact="${i}"><option value="append" ${e.action === 'append' ? 'selected' : ''}>Append</option>${e.moduleApp ? '' : `<option value="replace" ${e.action === 'replace' ? 'selected' : ''}>Replace</option>`}<option value="skip" ${e.action === 'skip' ? 'selected' : ''}>Skip</option></select></td></tr>`;
    });
    h += `</tbody></table></div><div class="cr-bar"><button type="button" class="btn primary small" id="riApply">Apply import to server</button><button type="button" class="btn small ghost" id="riCancel">Cancel</button></div>`;
    pv.innerHTML = h;

    $$('#riPreview [data-riact]').forEach((s) => (s.onchange = () => { d.entries[+s.dataset.riact].action = s.value; }));
    $('#riCancel').onclick = () => { state.riPending = null; renderRoleImport(); };
    $('#riApply').onclick = async () => {
      overlay(true, 'Saving import', 'Updating roles, rules, and refreshing analysis model…');
      try {
        await api('/api/admin/roles/apply', { method: 'POST', body: { entries: d.entries, rules: p.rules, file: p.file } });
        state.riPending = null;
        toast('Roles and rules imported – active for all Viewers now.', 'good');
        await loadAdminOverview();
      } catch (err) {
        toast(err.message, 'warn');
      } finally {
        overlay(false);
      }
    };
  }

  // ---- 3. Add Users (Employees)
  function syncUsRoles() {
    const app = $('#usApp').value;
    const roles = (state.meta && state.meta.picks && state.meta.picks[app]) || [];
    $('#usRole').innerHTML = '<option value="">(no role yet – assign later)</option>' + roles.map((r) => `<option>${esc(r.name)}</option>`).join('');
  }
  function renderAddedUsers() {
    const us = (state.admin && state.admin.addedUsers) || [];
    const apps = (state.meta && state.meta.apps) || [];
    $('#usCountTag').textContent = plural(uniq(us.map((u) => lc(u.userId))).length, 'added user');
    $('#usClear').classList.toggle('hidden', !us.length);
    const keep = $('#usApp').value;
    $('#usApp').innerHTML = apps.map((a) => `<option ${a === (keep || defaultApp(apps)) ? 'selected' : ''}>${esc(a)}</option>`).join('');
    syncUsRoles();
    $('#usList').innerHTML = us.length
      ? `<table class="t"><thead><tr><th>User ID</th><th>Name</th><th>Email</th><th>Designation</th><th>Department</th><th>Application</th><th>Role</th><th></th></tr></thead><tbody>${us.map((u) => `<tr><td class="mono">${esc(u.userId)}</td><td>${esc(u.name)}</td><td>${esc(u.email)}</td><td>${esc(u.designation)}</td><td>${esc(u.department)}</td><td>${esc(u.app)}</td><td>${esc(u.role)}</td><td><button type="button" class="btn small ghost" data-usdel="${u.id}">Remove</button></td></tr>`).join('')}</tbody></table>`
      : '<p class="muted small">No users added yet.</p>';
    if (state.admin && state.admin.userWarnings && state.admin.userWarnings.length) {
      $('#usList').insertAdjacentHTML('afterbegin', `<div class="banner warn slim"><div><b>Ignored:</b> ${state.admin.userWarnings.map(esc).join('<br>')}</div></div>`);
    }
    $$('#usList [data-usdel]').forEach((b) => (b.onclick = async () => {
      try {
        await api(`/api/admin/users/${b.dataset.usdel}`, { method: 'DELETE' });
        toast('User entry removed.', 'good');
        await loadAdminOverview();
      } catch (err) { toast(err.message, 'warn'); }
    }));
  }

  // ---- 4. Admin Activity Log
  function renderActivityLog() {
    const box = $('#logList');
    const d = state.admin;
    const log = (d && d.activityLog) || [];
    $('#logCountTag').textContent = plural(log.length, 'entry', 'entries');
    if (!log.length) { box.innerHTML = '<p class="muted small">No Admin activity recorded yet.</p>'; return; }
    const KIND = { account: 'Login account', roles: 'Roles & rules uploaded', rules: 'Rules added', users: 'Users added', removed: 'Removed', settings: 'Settings updated' };
    const tbl = (head, rows) => `<table class="t"><thead><tr>${head.map((h) => `<th>${h}</th>`).join('')}<th></th></tr></thead><tbody>${rows.join('')}</tbody></table>`;
    const panel = (e) => {
      if (e.removedAt || e.kind === 'removed' || !e.batch) {
        return (e.detail || []).length ? `<div class="ri-scroll">${e.detail.map((x) => `<div>${esc(x)}</div>`).join('')}</div>` : '<p class="muted small">No details recorded.</p>';
      }
      const defs = (d.roleOverlayDefs || []).filter((x) => x.batch === e.batch);
      const risks = (d.customRisks || []).filter((x) => x.batch === e.batch);
      const users = (d.addedUsers || []).filter((x) => x.batch === e.batch);
      let h = '';
      if (defs.length) h += `<h4>Roles and functions (${defs.length})</h4>` + tbl(['Application', 'Role', 'Mode', 'Functions'], defs.map((x) => `<tr><td>${esc(x.app)}</td><td>${esc(x.role)}</td><td>${esc(x.mode)}</td><td><b>${x.fns.length}</b> <span class="muted small">${esc(x.fns.map((f) => f.id + (f.name ? ' – ' + f.name : '')).join('; '))}</span></td><td><button type="button" class="btn small ghost" data-rmdef="${x.id}">Remove row</button></td></tr>`));
      if (risks.length) h += `<h4>Conflict rules (${risks.length})</h4>` + tbl(['Risk ID', 'Level', 'Description', 'Sides'], risks.map((x) => `<tr><td class="mono"><b>${esc(x.riskId)}</b></td><td>${pill(x.level)}</td><td>${esc(x.desc)}</td><td class="mono">${(x.sides || []).map((sd) => esc(sd.join(' + '))).join('  ⟷  ')}</td><td><button type="button" class="btn small ghost" data-rmrisk="${x.dbId}">Remove row</button></td></tr>`));
      if (users.length) h += `<h4>Users (${users.length})</h4>` + tbl(['User ID', 'Name', 'Application', 'Role'], users.map((x) => `<tr><td class="mono">${esc(x.userId)}</td><td>${esc(x.name || '')}</td><td>${esc(x.app)}</td><td>${esc(x.role || '')}</td><td><button type="button" class="btn small ghost" data-rmuser="${x.id}">Remove row</button></td></tr>`));
      return h || ((e.detail || []).length ? `<div class="ri-scroll">${e.detail.map((x) => `<div>${esc(x)}</div>`).join('')}</div>` : '<p class="muted small">Every row of this upload has been removed.</p>');
    };

    box.innerHTML = `<table class="t"><thead><tr><th>When</th><th>By</th><th>What</th><th>Source</th><th>Result</th><th>Status</th><th></th></tr></thead><tbody>${log.map((e) => {
      const live = e.batch && !e.removedAt && e.kind !== 'removed';
      const open = state.logOpen.has(e.id);
      const hasBody = live || (e.detail || []).length;
      return `<tr><td class="nowrap">${esc(new Date(e.at).toLocaleString())}</td><td class="mono">${esc(e.by)}</td><td>${esc(KIND[e.kind] || e.kind)}</td><td>${esc(e.file || '')}</td><td>${esc(e.summary || '')}</td>
        <td>${e.removedAt ? `<span class="pill n">Reverted</span><div class="muted small">${esc(new Date(e.removedAt).toLocaleString())} by ${esc(e.removedBy || '')}</div>` : e.kind === 'removed' ? '' : '<span class="pill good">In use</span>'}</td>
        <td class="nowrap">${hasBody ? `<button type="button" class="btn small ghost" data-logopen="${e.id}">${open ? '▾ Hide' : '▸ View table'}</button>` : ''} ${live ? `<button type="button" class="btn small ghost" data-logrm="${e.id}">Revert upload</button>` : ''}</td></tr>${open && hasBody ? `<tr><td colspan="7" class="logdet">${panel(e)}</td></tr>` : ''}`;
    }).join('')}</tbody></table>`;

    $$('#logList [data-logopen]').forEach((b) => (b.onclick = () => {
      const id = Number(b.dataset.logopen);
      state.logOpen.has(id) ? state.logOpen.delete(id) : state.logOpen.add(id);
      renderActivityLog();
    }));
    $$('#logList [data-logrm]').forEach((b) => (b.onclick = async () => {
      if (!window.confirm('Revert this upload batch?')) return;
      try {
        await api(`/api/admin/activity/${b.dataset.logrm}/revert`, { method: 'POST' });
        toast('Upload reverted.', 'good');
        await loadAdminOverview();
      } catch (err) { toast(err.message, 'warn'); }
    }));
    const bindRowRm = (attr, kind) => $$(`#logList [${attr}]`).forEach((b) => (b.onclick = async () => {
      if (!window.confirm('Remove this row?')) return;
      try {
        await api(`/api/admin/activity/row/${kind}/${b.getAttribute(attr)}`, { method: 'DELETE' });
        toast('Row removed.', 'good');
        await loadAdminOverview();
      } catch (err) { toast(err.message, 'warn'); }
    }));
    bindRowRm('data-rmdef', 'def');
    bindRowRm('data-rmrisk', 'risk');
    bindRowRm('data-rmuser', 'user');
  }

  // ---- 5. Viewer Assignment Log on Admin Page
  function renderAdminLedger() {
    const box = $('#adminLedgerList');
    const list = (state.admin && state.admin.ledger) || [];
    $('#adminLedgerTag').textContent = plural(list.length, 'entry', 'entries');
    $('#adminLedgerXls').classList.toggle('hidden', !list.length);
    $('#adminLedgerXls').onclick = () => downloadExcel('/api/assignments/export');
    if (!list.length) {
      box.innerHTML = '<p class="muted small">No Viewer access grants, rejections, or revocations recorded yet.</p>';
      return;
    }
    dataTable(box, ledgerTableCols(), list, { pageSize: 25, empty: 'No entries.' });
    box.onclick = (e) => { const btn = e.target.closest('[data-led-rm]'); if (btn) revokeLedgerEntry(btn.dataset.ledRm); };
  }

  // ---- Collapsible A: Loaded Server Data Files
  function renderServerFiles() {
    const d = state.admin;
    $('#regList').innerHTML = (d.regsMeta || []).map((r) => `<div class="file"><div><div class="nm">${esc(r.label)} <span class="tag">Server-side</span></div><div class="meta">${esc(r.fileName)}</div></div></div>`).join('');
    $('#sapList').innerHTML = d.sapMeta
      ? `<div class="file"><div><div class="nm">${esc(d.sapMeta.fileName)} <span class="tag">Server-side</span></div><div class="meta">${fmt(d.sapMeta.rows)} rows · ${fmt(d.sapMeta.roles)} SAP roles</div></div></div>`
      : '<p class="muted small">No SAP file loaded.</p>';
  }

  // ---- Collapsible B: Custom Risks & Functions
  function syncCrKind() {
    const inter = $('#crKind').value === 'inter';
    $('#crSide2Wrap').classList.toggle('hidden', inter);
    $('#crSapFnWrap').classList.toggle('hidden', !inter);
    $('#crTcodesWrap').classList.toggle('hidden', !inter);
    $('label[for="crSide1"]').textContent = inter ? 'Application Function ID(s) (comma-separated)' : 'Side 1 Function ID(s) (comma-separated)';
  }
  function openAddMissingFunction(fnId) {
    $('#cfBox').open = true;
    $('#cfId').value = fnId || '';
    const apps = (state.meta && state.meta.apps) || [];
    if (!$('#cfApp').value && apps.length) $('#cfApp').value = defaultApp(apps);
    syncCfRoleOptions();
    ($('#cfApp').value ? $('#cfName') : $('#cfApp')).focus();
  }
  function syncCfRoleOptions() {
    if (!state.meta || !$('#roleOptions')) return;
    const picks = (state.meta.picks && state.meta.picks[$('#cfApp').value.trim()]) || [];
    $('#roleOptions').innerHTML = picks.map((p) => `<option value="${esc(p.name)}">`).join('');
  }
  function renderCustomRisks() {
    syncCrKind();
    const d = state.admin;
    const list = (d.customRisks || []).filter((r) => r.sourceKind === 'custom');
    const fnList = d.customFunctions || [];
    $('#crCountTag').textContent = plural(list.length, 'custom risk');
    $('#cfCountTag').textContent = plural(fnList.length, 'custom function');
    $('#expCustomRisks').classList.toggle('hidden', !list.length && !fnList.length);
    $('#clrCustomRisks').classList.toggle('hidden', !list.length && !fnList.length);

    $('#fnOptions').innerHTML = (d.fnOptions || []).map((f) => `<option value="${esc(f.id)}">${esc(f.app + ' – ' + f.name)}</option>`).join('');
    $('#appOptions').innerHTML = ((d.meta && d.meta.apps) || []).map((a) => `<option value="${esc(a)}">`).join('');
    syncCfRoleOptions();

    const fnMap = {};
    (d.fnOptions || []).forEach((f) => (fnMap[f.id] = f));
    const sapScope = new Set(d.sapScope || []);
    const issues = (state.crUploadWarns || []).map(esc);
    const missingSet = new Set();
    list.forEach((r) => {
      const fns = r.kind === 'inter' ? (r.fnIds || []) : (r.sides || []).flat();
      const missingFn = fns.filter((f) => Object.keys(fnMap).length && !fnMap[f]);
      if (missingFn.length) {
        missingFn.forEach((f) => missingSet.add(f));
        issues.push(esc(`${r.riskId}: Function ID(s) not found (${missingFn.join(', ')}) – add below.`));
      }
      if (r.kind === 'inter' && sapScope.size) {
        const out = (r.tcodes || []).filter((t) => !sapScope.has(t));
        if (out.length) issues.push(esc(`${r.riskId}: SAP T-code(s) ${out.join(', ')} are not in the bundled SAP scope.`));
      }
    });
    const addBtns = [...missingSet].map((f) => `<button type="button" class="btn small warn-act" data-add-fn="${esc(f)}">+ Add function ${esc(f)}</button>`).join('');
    $('#crWarn').innerHTML = issues.length ? `<div class="banner warn slim"><div>${issues.join('<br>')}${addBtns ? `<div>${addBtns}</div>` : ''}</div></div>` : '';
    $$('#crWarn [data-add-fn]').forEach((b) => (b.onclick = () => openAddMissingFunction(b.dataset.addFn)));
    if (fnList.length || missingSet.size) $('#cfBox').open = true;

    $('#crList').innerHTML = list.map((r) => {
      const kindTag = r.kind === 'inter' ? '<span class="tag tag-inter">Inter-SAP</span>' : '<span class="tag">Intra / Cross-app</span>';
      const def = r.kind === 'inter'
        ? `${(r.fnIds || []).join(', ')}  ↔  SAP: ${(r.tcodes || []).join(', ')}${r.sapFunction ? ' (' + r.sapFunction + ')' : ''}`
        : (r.sides || []).map((s) => s.join(', ')).join('  ↔  ');
      return `<div class="cr-item"><div><div class="cr-top"><b>${esc(r.riskId)}</b>${kindTag}${pill(r.level)}</div><div>${esc(r.desc)}</div><div class="cr-def">${esc(def)}</div></div><button type="button" class="x" data-cr-rm="${r.dbId}" title="Remove">✕</button></div>`;
    }).join('');
    $$('#crList [data-cr-rm]').forEach((b) => (b.onclick = async () => {
      try { await api(`/api/admin/custom-risks/${b.dataset.crRm}`, { method: 'DELETE' }); toast('Custom risk removed.', 'good'); await loadAdminOverview(); }
      catch (err) { toast(err.message, 'warn'); }
    }));

    $('#cfList').innerHTML = fnList.map((f) => `<div class="cr-item"><div><div class="cr-top"><b>${esc(f.id)}</b><span class="tag">${esc(f.app)}</span>${f.module ? `<span class="muted small">${esc(f.module)}</span>` : ''}</div><div>${esc(f.name)}</div><div class="cr-def">${f.givenTo ? `Roles: ${esc(f.givenTo)}` : 'No roles assigned'}</div></div><button type="button" class="x" data-cf-rm="${f.dbId}" title="Remove">✕</button></div>`).join('');
    $$('#cfList [data-cf-rm]').forEach((b) => (b.onclick = async () => {
      try { await api(`/api/admin/custom-functions/${b.dataset.cfRm}`, { method: 'DELETE' }); toast('Custom function removed.', 'good'); await loadAdminOverview(); }
      catch (err) { toast(err.message, 'warn'); }
    }));
  }

  // ---- Collapsible C: Rules & Scope
  function renderRules() {
    const d = state.admin, s = state.draftSettings, r = d.recSettings;
    $$('#modes .mode').forEach((m) => m.classList.toggle('on', m.dataset.mode === state.draftMode));
    const rec = (txt) => `<span class="recbadge"><span class="star">★</span> Recommended: ${esc(txt)}</span>`;
    let html = `<div class="opt first"><div class="lbl"><b>Access levels to ignore</b><small>Ticked levels only let a person <i>look</i>, so they can't cause a conflict.</small>${rec((r.nonHolding || []).join(', ') || 'none')}
      <div class="checks">${(d.accessDetails || []).map((x) => `<label><input type="checkbox" data-nonhold="${esc(x.detail)}" ${(s.nonHolding || []).includes(x.detail) ? 'checked' : ''}>${esc(x.detail)}</label>`).join('')}</div></div></div>`;
    if (state.draftMode === 'inter') {
      html += `<div class="opt"><div class="lbl"><b>SAP role types to include</b><small>Every SAP role with T-codes is checked unless unticked here.</small>${rec('All role types')}
        <div class="checks">${(d.sapCategories || []).map((c) => `<label><input type="checkbox" data-sapcat="${esc(c)}" ${(s.sapCountCategories || []).includes(c) ? 'checked' : ''}>${esc(c)}</label>`).join('')}</div></div></div>`;
    }
    html += `<div class="opt"><div class="lbl"><b>Parts of one risk a role may hold</b><small>Each risk has two parts. Keep at 1.</small>${rec('1')}</div><input type="number" min="1" max="3" id="optSides" value="${s.maxSides || 1}"></div>
      <div class="opt"><div class="lbl"><b>Risks written on three or more rows</b><small>Row 1 is one duty; later rows are alternatives of the counter-duty.</small>${rec('Row 1 + any other row')}</div>
        <select id="optMulti"><option value="firstVsRest" ${s.multiRow !== 'anyTwo' ? 'selected' : ''}>★ Row 1 + any other row</option><option value="anyTwo" ${s.multiRow === 'anyTwo' ? 'selected' : ''}>Any two rows</option></select></div>`;
    $('#rulesCard').innerHTML = html;

    $$('#rulesCard input[data-nonhold]').forEach((cb) => (cb.onchange = () => {
      s.nonHolding = $$('#rulesCard input[data-nonhold]').filter((x) => x.checked).map((x) => x.dataset.nonhold);
    }));
    $$('#rulesCard input[data-sapcat]').forEach((cb) => (cb.onchange = () => {
      s.sapCountCategories = $$('#rulesCard input[data-sapcat]').filter((x) => x.checked).map((x) => x.dataset.sapcat);
    }));
    $('#optSides').onchange = (e) => (s.maxSides = Math.max(1, +e.target.value || 1));
    $('#optMulti').onchange = (e) => (s.multiRow = e.target.value);
  }

  // ---- Wire static Admin event handlers once
  wireDrop($('#dropRoleImport'), $('#fileRoleImport'), handleRoleUpload);
  $('#riTemplate').onclick = () => downloadExcel('/api/admin/templates/roles');
  $('#riClear').onclick = async () => {
    if (!window.confirm('Clear all imported roles and imported register rules?')) return;
    try { await api('/api/admin/roles', { method: 'DELETE' }); state.riPending = null; toast('Imported roles cleared.', 'good'); await loadAdminOverview(); }
    catch (err) { toast(err.message, 'warn'); }
  };

  wireDrop($('#dropUsers'), $('#fileUsers'), async (files) => {
    if (!files.length) return;
    const fd = new FormData();
    files.forEach((f) => fd.append('files', f));
    overlay(true, 'Uploading users', 'Saving employee records…');
    try {
      const res = await api('/api/admin/users/upload', { method: 'POST', body: fd });
      toast(`${plural(res.added, 'user row')} added${res.skipped ? ` (${res.skipped} already there)` : ''}.`, 'good');
      await loadAdminOverview();
    } catch (err) { toast(err.message, 'warn'); }
    finally { overlay(false); }
  });
  $('#usApp').onchange = syncUsRoles;
  $('#usTemplate').onclick = () => downloadExcel('/api/admin/templates/users');
  $('#usClear').onclick = async () => {
    if (!window.confirm('Remove all Admin-added employees?')) return;
    try { await api('/api/admin/users', { method: 'DELETE' }); toast('Added users cleared.', 'good'); await loadAdminOverview(); }
    catch (err) { toast(err.message, 'warn'); }
  };
  $('#usAdd').onclick = async () => {
    const g = (id) => $('#' + id).value.trim();
    try {
      await api('/api/admin/users', {
        method: 'POST',
        body: { userId: g('usId'), name: g('usName'), email: g('usEmail'), designation: g('usDes'), department: g('usDept'), app: $('#usApp').value, role: $('#usRole').value },
      });
      ['usId', 'usName', 'usEmail', 'usDes', 'usDept'].forEach((id) => ($('#' + id).value = ''));
      toast('Employee added – searchable immediately on Viewer page.', 'good');
      await loadAdminOverview();
    } catch (err) { toast(err.message, 'warn'); }
  };

  wireDrop($('#dropCustomRisk'), $('#fileCustomRisk'), async (files) => {
    if (!files.length) return;
    const fd = new FormData();
    files.forEach((f) => fd.append('files', f));
    overlay(true, 'Uploading custom risks', 'Parsing and saving custom risk rules…');
    try {
      const res = await api('/api/admin/custom-risks/upload', { method: 'POST', body: fd });
      state.crUploadWarns = res.warnings || [];
      toast(`Loaded ${plural(res.addedRisks, 'custom risk')} and ${plural(res.addedFunctions, 'custom function')}.`, 'good');
      await loadAdminOverview();
    } catch (err) { toast(err.message, 'warn'); }
    finally { overlay(false); }
  });
  $('#crKind').onchange = syncCrKind;
  $('#cfApp').oninput = syncCfRoleOptions;
  $('#dlRiskTemplate').onclick = () => downloadExcel('/api/admin/templates/custom-risks');
  $('#expCustomRisks').onclick = () => downloadExcel('/api/admin/templates/custom-risks-export');
  $('#clrCustomRisks').onclick = async () => {
    if (!window.confirm('Clear all custom risks and custom functions?')) return;
    try { await api('/api/admin/custom-risks', { method: 'DELETE' }); state.crUploadWarns = []; toast('Custom risks cleared.', 'good'); await loadAdminOverview(); }
    catch (err) { toast(err.message, 'warn'); }
  };
  $('#crAddBtn').onclick = async () => {
    try {
      const res = await api('/api/admin/custom-risks', {
        method: 'POST',
        body: {
          kind: $('#crKind').value, riskId: $('#crId').value, level: $('#crLevel').value,
          desc: $('#crDesc').value, side1: $('#crSide1').value, side2: $('#crSide2').value,
          sapFunction: $('#crSapFn').value, tcodes: $('#crTcodes').value,
        },
      });
      ['crId', 'crDesc', 'crSide1', 'crSide2', 'crSapFn', 'crTcodes'].forEach((id) => ($('#' + id).value = ''));
      await loadAdminOverview();
      if (res.firstMissing) {
        toast(`Risk ${res.riskId} saved. Function ${res.firstMissing} was not found – add it below.`, 'warn');
        openAddMissingFunction(res.firstMissing);
      } else {
        toast(`Custom risk ${res.riskId} saved.`, 'good');
      }
    } catch (err) { toast(err.message, 'warn'); }
  };
  $('#cfAddBtn').onclick = async () => {
    try {
      await api('/api/admin/custom-functions', {
        method: 'POST',
        body: { id: $('#cfId').value, app: $('#cfApp').value, name: $('#cfName').value, givenTo: $('#cfRoles').value, module: $('#cfMod').value },
      });
      ['cfId', 'cfName', 'cfRoles', 'cfMod'].forEach((id) => ($('#' + id).value = ''));
      toast('Custom function saved.', 'good');
      await loadAdminOverview();
    } catch (err) { toast(err.message, 'warn'); }
  };

  $$('#modes .mode').forEach((el) => (el.onclick = () => {
    if (el.dataset.mode === 'inter' && state.admin && !state.admin.sapMeta) {
      toast('No SAP file is loaded on the server.', 'warn'); return;
    }
    state.draftMode = el.dataset.mode;
    renderRules();
  }));
  $('#resetRulesBtn').onclick = () => {
    if (!state.admin) return;
    state.draftMode = state.admin.sapMeta ? 'inter' : 'intra';
    state.draftSettings = JSON.parse(JSON.stringify(state.admin.recSettings));
    renderRules();
  };
  $('#saveRulesBtn').onclick = async () => {
    overlay(true, 'Saving settings', 'Updating configuration and refreshing SoD model…');
    try {
      await api('/api/admin/settings', { method: 'PUT', body: Object.assign({ mode: state.draftMode }, state.draftSettings) });
      toast('Settings saved.', 'good');
      await loadAdminOverview();
    } catch (err) { toast(err.message, 'warn'); }
    finally { overlay(false); }
  };

  // ============================================================ Start-Up
  // Always require fresh credentials on page load / reload and terminate any prior browser session
  (async function start() {
    const initRole = routeRoleFromUrl();
    try { await fetch('/api/auth/logout', { method: 'POST', credentials: 'same-origin' }); } catch (_) {}
    clearClientSessionState();
    if (initRole) selectLoginTab(initRole, false);
    go('login');
  })();
})();
