import { createClient } from 'https://cdn.jsdelivr.net/npm/@supabase/supabase-js@2.45.4/+esm';
import { SUPABASE_URL, SUPABASE_ANON_KEY } from './config.js';
import { t, getLang, setLang, LANGS, LANG_NAMES, locale, hasKey } from './i18n.js';

const configured = Boolean(SUPABASE_URL && SUPABASE_ANON_KEY);
const sb = configured ? createClient(SUPABASE_URL, SUPABASE_ANON_KEY, { auth: { persistSession: true, autoRefreshToken: true } }) : null;
const $app = document.getElementById('app');

const state = {
  session: null, profile: null, settings: null,
  projects: [], memberships: [], people: {},
  projectFilter: null,
};

// ───────── Icons: two-tone line icons, 24px grid (design-system §9) ─────────
const ICONS = {
  dashboard: '<rect class="tone" x="3" y="3" width="8" height="10" rx="2"/><rect x="3" y="3" width="8" height="10" rx="2"/><rect x="13" y="3" width="8" height="6" rx="2"/><rect x="13" y="11" width="8" height="10" rx="2"/><rect class="tone" x="3" y="15" width="8" height="6" rx="2"/><rect x="3" y="15" width="8" height="6" rx="2"/>',
  calendar: '<rect class="tone" x="3" y="5" width="18" height="16" rx="3"/><rect x="3" y="5" width="18" height="16" rx="3"/><path d="M3 10h18M8 3v4M16 3v4M8 14h2M14 14h2M8 17.5h2"/>',
  actions: '<rect class="tone" x="4.5" y="4" width="15" height="17" rx="3"/><rect x="4.5" y="4" width="15" height="17" rx="3"/><path d="M9 3h6v3H9zM8.5 11.5l1.5 1.5 3-3M8.5 16.5h7"/>',
  me: '<circle class="tone" cx="12" cy="8" r="4"/><circle cx="12" cy="8" r="4"/><path d="M4.5 20.5c.8-4 3.8-6.5 7.5-6.5s6.7 2.5 7.5 6.5"/>',
  shield: '<path class="tone" d="M12 3 5 6v5.5c0 4.5 3 7.8 7 9.5 4-1.7 7-5 7-9.5V6z"/><path d="M12 3 5 6v5.5c0 4.5 3 7.8 7 9.5 4-1.7 7-5 7-9.5V6z"/><path d="m9 12 2.2 2.2L15.5 10"/>',
  layers: '<path class="tone" d="m12 3 9 5-9 5-9-5z"/><path d="m12 3 9 5-9 5-9-5z"/><path d="m3 12.5 9 5 9-5M3 16.5l9 5 9-5"/>',
  users: '<circle class="tone" cx="9" cy="8" r="3.5"/><circle cx="9" cy="8" r="3.5"/><path d="M3 20c.6-3.4 3-5.5 6-5.5s5.4 2.1 6 5.5"/><path d="M16 4.6a3.5 3.5 0 0 1 0 6.8M18 14.8c1.6.8 2.7 2.6 3 5.2"/>',
  sliders: '<path d="M4 7h9M17 7h3M4 17h3M11 17h9"/><circle class="tone" cx="15" cy="7" r="2.3"/><circle cx="15" cy="7" r="2.3"/><circle class="tone" cx="9" cy="17" r="2.3"/><circle cx="9" cy="17" r="2.3"/>',
  logout: '<path d="M14 4h3a3 3 0 0 1 3 3v10a3 3 0 0 1-3 3h-3"/><path d="M10 8l-4 4 4 4M6 12h9"/>',
  plus: '<path d="M12 5v14M5 12h14"/>',
  more: '<circle class="tone" cx="12" cy="12" r="9"/><circle cx="7.5" cy="12" r="1.1"/><circle cx="12" cy="12" r="1.1"/><circle cx="16.5" cy="12" r="1.1"/>',
  close: '<path d="M6 6l12 12M18 6 6 18"/>',
  open: '<circle class="tone" cx="12" cy="12" r="8.5"/><circle cx="12" cy="12" r="8.5"/>',
  late: '<circle class="tone" cx="12" cy="13" r="8"/><circle cx="12" cy="13" r="8"/><path d="M12 9v4l2.5 2M9 2.5h6"/>',
  soon: '<rect class="tone" x="3" y="5" width="18" height="16" rx="3"/><rect x="3" y="5" width="18" height="16" rx="3"/><path d="M3 10h18M8 3v4M16 3v4M12 13v3l2 1"/>',
  done: '<circle class="tone" cx="12" cy="12" r="8.5"/><circle cx="12" cy="12" r="8.5"/><path d="m8.5 12.2 2.4 2.4 4.6-4.8"/>',
  sap: '<rect class="tone" x="3" y="6" width="18" height="12" rx="3"/><rect x="3" y="6" width="18" height="12" rx="3"/><path d="M7 15h10M7 9h5"/><path d="m15 8 2 2-2 2"/>',
  info: '<circle class="tone" cx="12" cy="12" r="9"/><circle cx="12" cy="12" r="9"/><path d="M12 11v5M12 8h.01"/>',
  key: '<circle class="tone" cx="8" cy="15" r="4"/><circle cx="8" cy="15" r="4"/><path d="m11 12 8-8M16 7l2 2M14 9l1.5 1.5"/>',
  lang: '<circle class="tone" cx="12" cy="12" r="9"/><circle cx="12" cy="12" r="9"/><path d="M3 12h18M12 3c2.5 2.6 3.8 5.6 3.8 9s-1.3 6.4-3.8 9c-2.5-2.6-3.8-5.6-3.8-9S9.5 5.6 12 3z"/>',
};
const icon = (n) => `<svg class="icon" viewBox="0 0 24 24" aria-hidden="true">${ICONS[n] || ''}</svg>`;
const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const spinner = '<span class="spinner" aria-hidden="true"></span>';
const initials = (p) => (p?.full_name || p?.username || '?').split(/\s+/).map((w) => w[0]).slice(0, 2).join('').toUpperCase();
const pad = (n) => String(n).padStart(2, '0');
const isoDate = (d) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
const EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

// ───────── Feedback ─────────
function toast(msg, isErr = false) {
  const el = document.createElement('div');
  el.className = 'toast' + (isErr ? ' err' : '');
  el.textContent = msg;
  document.getElementById('toast').appendChild(el);
  setTimeout(() => el.remove(), isErr ? 6000 : 3000);
}
function errText(e) {
  const m = String(e?.message || e || '');
  const code = m.match(/^[A-Z_]+$/) ? m : null;
  if (code && hasKey(code)) return t(code);
  if (e?.code === '23505') return t('DUPLICATE');
  return t('error', { m });
}
function fail(e) { console.error(e); toast(errText(e), true); }
async function busy(btn, fn) {
  const html = btn.innerHTML; btn.disabled = true; btn.innerHTML = spinner + ' ' + esc(t('saving'));
  try { return await fn(); } catch (e) { fail(e); return undefined; } finally { btn.disabled = false; btn.innerHTML = html; }
}
// Show an error under a field (design-system §6) and focus it.
function fieldError(input, msg) {
  const box = input.closest('.field'); if (!box) return;
  let err = box.querySelector('.err');
  if (!msg) { input.removeAttribute('aria-invalid'); err?.remove(); return; }
  if (!err) { err = document.createElement('span'); err.className = 'err'; err.id = `${input.name || 'f'}-err-${Math.random().toString(36).slice(2, 7)}`; box.appendChild(err); }
  err.textContent = msg; input.setAttribute('aria-invalid', 'true'); input.setAttribute('aria-describedby', err.id);
}
function validate(form, rules) {
  let first = null;
  for (const [name, check] of Object.entries(rules)) {
    const el = form.elements[name]; if (!el) continue;
    const msg = check(el.value.trim());
    fieldError(el, msg || null);
    if (msg && !first) first = el;
  }
  first?.focus();
  return !first;
}

// ───────── Session & context ─────────
const isAdmin = () => state.profile?.role === 'admin';
const myRole = (projectId) => (isAdmin() ? 'admin' : state.memberships.find((m) => m.project_id === projectId)?.role || null);
const person = (id) => state.people[id];
const usernameEmail = (u) => `${u.trim().toLowerCase()}@jph-meetings.local`;

async function loadContext() {
  const uid = state.session.user.id;
  const [profileRes, settingsRes, projectsRes, memRes, peopleRes] = await Promise.all([
    sb.from('profiles').select('*').eq('id', uid).single(),
    sb.from('settings').select('*').eq('id', 1).single(),
    sb.from('projects').select('*').order('code'),
    sb.from('project_members').select('*').eq('user_id', uid),
    sb.from('profiles').select('id, username, full_name, role, active'),
  ]);
  const firstErr = [profileRes, settingsRes, projectsRes, memRes, peopleRes].find((r) => r.error)?.error;
  if (firstErr) throw new Error(firstErr.message);
  if (!profileRes.data) throw new Error('No profile found for this login.');
  if (!profileRes.data.active) throw new Error('This account is disabled.');
  state.profile = profileRes.data;
  state.settings = settingsRes.data;
  state.projects = projectsRes.data || [];
  state.memberships = memRes.data || [];
  state.people = Object.fromEntries((peopleRes.data || []).map((p) => [p.id, p]));
  if (state.profile.language && state.profile.language !== getLang()) setLang(state.profile.language);
}

// ───────── Router ─────────
async function route() {
  if (!configured) return renderNotConfigured();
  if (!state.session) return renderLogin();
  if (!state.profile) {
    try { await loadContext(); }
    catch (e) {
      console.error(e);
      state.loginError = errText(e);
      state.session = null; state.profile = null;
      await sb.auth.signOut().catch(() => {});
      return renderLogin();
    }
  }
  const [, page, sub] = (location.hash || '#/').split('/');
  try {
    if (page === 'meetings') return renderComing('meetings');
    if (page === 'actions') return renderComing('actions');
    if (page === 'me') return renderMe();
    if (page === 'admin' && isAdmin()) return renderAdmin(sub || 'projects');
    return await renderDashboard();
  } catch (e) { fail(e); }
}
window.addEventListener('hashchange', () => route());

// ───────── Shell: sidebar (desktop), top bar + bottom nav (phone) ─────────
function navItems() {
  return [
    ['dashboard', '#/', 'dashboard', t('dashboard')],
    ['meetings', '#/meetings', 'calendar', t('meetings')],
    ['actions', '#/actions', 'actions', t('actions')],
    ...(isAdmin() ? [['admin', '#/admin', 'shield', t('admin')]] : []),
  ];
}
function userMenu(id) {
  const p = state.profile;
  return `<div class="menu" id="${id}" hidden>
    <div class="menu-who"><strong>${esc(p.full_name || p.username)}</strong><div class="small muted">${esc(p.username)}</div></div>
    <div class="lang-row" role="group" aria-label="${esc(t('language'))}">${LANGS.map((l) => `<button class="btn ghost" type="button" data-lang="${l}" lang="${l}" aria-pressed="${l === getLang()}">${LANG_NAMES[l]}</button>`).join('')}</div>
    <a class="btn ghost" href="#/me">${icon('me')}${esc(t('myAccount'))}</a>
    <button class="btn ghost" type="button" data-act="logout">${icon('logout')}${esc(t('signOut'))}</button>
  </div>`;
}
function shell(active, content) {
  const items = navItems();
  const p = state.profile;
  return `<a class="skip" href="#main">Skip to content</a><div class="shell">
    <aside class="sidebar" aria-label="${esc(t('mainNav'))}">
      <a class="brand" href="#/"><img class="brand-logo" src="brand/jesa-logo.png" alt="JESA" width="379" height="88"><span class="brand-sep" aria-hidden="true"></span><span class="brand-name">${esc(t('appName'))}</span></a>
      <nav>${items.map(([k, href, ic, lbl]) => `<a class="side-link" href="${href}"${k === active ? ' aria-current="page"' : ''}>${icon(ic)}${esc(lbl)}</a>`).join('')}</nav>
      <div class="side-foot" style="position:relative">
        <button class="btn ghost user-btn" type="button" data-menu="m1" aria-haspopup="true" aria-expanded="false">
          <span class="avatar" aria-hidden="true">${esc(initials(p))}</span><span class="grow"><span style="display:block">${esc(p.full_name || p.username)}</span><span class="small muted">${esc(isAdmin() ? t('roleAdmin') : t('roleUser'))}</span></span>
        </button>${userMenu('m1')}
      </div>
    </aside>
    <div>
      <header class="topbar">
        <a class="brand grow" href="#/"><img class="brand-logo" src="brand/jesa-logo.png" alt="JESA" width="379" height="88"><span class="brand-sep" aria-hidden="true"></span><span class="brand-name">${esc(t('appName'))}</span></a>
        <div style="position:relative"><button class="btn ghost icon-btn" type="button" data-menu="m2" aria-haspopup="true" aria-expanded="false" aria-label="${esc(t('menu'))}"><span class="avatar" aria-hidden="true">${esc(initials(p))}</span></button>${userMenu('m2')}</div>
      </header>
      ${navigator.onLine ? '' : `<div class="banner" role="status">${esc(t('offline'))}</div>`}
      <main id="main" class="page">${content}</main>
    </div>
  </div>
  <nav class="bottom-nav" aria-label="${esc(t('mainNav'))}">${items.map(([k, href, ic, lbl]) =>
    `<a href="${href}" class="nav-item"${k === active ? ' aria-current="page"' : ''}><span class="nav-ic">${icon(ic)}</span><span class="nav-lbl">${esc(lbl)}</span></a>`).join('')}</nav>`;
}
function bindShell() {
  $app.querySelectorAll('[data-menu]').forEach((btn) => {
    const menu = document.getElementById(btn.dataset.menu);
    btn.onclick = (e) => {
      e.stopPropagation();
      const open = menu.hidden; closeMenus(); menu.hidden = !open; btn.setAttribute('aria-expanded', String(open));
      if (open) document.addEventListener('click', closeMenus, { once: true });
    };
    menu.onclick = (e) => e.stopPropagation();
  });
  $app.querySelectorAll('[data-lang]').forEach((b) => (b.onclick = async () => {
    setLang(b.dataset.lang);
    if (state.profile) {
      state.profile.language = b.dataset.lang;
      sb.rpc('update_my_prefs', { p_language: b.dataset.lang, p_email: state.profile.email, p_reminders: state.profile.reminders }).then(({ error }) => error && console.warn(error));
    }
    route();
  }));
  $app.querySelectorAll('[data-act=logout]').forEach((b) => (b.onclick = () => sb.auth.signOut()));
}
function closeMenus() {
  $app.querySelectorAll('.menu').forEach((m) => (m.hidden = true));
  $app.querySelectorAll('[data-menu]').forEach((b) => b.setAttribute('aria-expanded', 'false'));
}
function langRow() {
  return `<div class="lang-row" role="group" aria-label="${esc(t('language'))}">${LANGS.map((l) => `<button class="btn ghost" type="button" data-lang="${l}" lang="${l}" aria-pressed="${l === getLang()}">${LANG_NAMES[l]}</button>`).join('')}</div>`;
}

// ───────── Not configured / Login ─────────
function renderNotConfigured() {
  $app.innerHTML = `<main id="main" class="login"><div class="card stack">
    <div class="login-brand"><img src="brand/jesa-logo.png" alt="JESA" width="379" height="88"><h1>${esc(t('appName'))}</h1><p class="small muted">${esc(t('tagline'))}</p></div>
    <div class="info">${icon('info')}<div><strong>${esc(t('notConfigured'))}</strong><p class="small muted" style="margin-top:4px">${esc(t('notConfiguredHelp'))}</p></div></div>
    ${langRow()}</div></main>`;
  $app.querySelectorAll('[data-lang]').forEach((b) => (b.onclick = () => { setLang(b.dataset.lang); renderNotConfigured(); }));
}

function renderLogin() {
  $app.innerHTML = `<main id="main" class="login"><form class="card stack" id="loginForm" novalidate>
    <div class="login-brand"><img src="brand/jesa-logo.png" alt="JESA" width="379" height="88"><h1>${esc(t('appName'))}</h1><p class="small muted">${esc(t('tagline'))}</p></div>
    <p class="muted small">${esc(t('signInHelp'))}</p>
    <label class="field"><span class="lbl">${esc(t('username'))}</span>
      <input class="input" name="username" autocomplete="username" autocapitalize="none" spellcheck="false" required></label>
    <label class="field"><span class="lbl">${esc(t('password'))}</span>
      <input class="input" name="password" type="password" autocomplete="current-password" required></label>
    <p class="small" id="loginErr" role="alert" style="color:var(--danger)"></p>
    <button class="btn primary block" type="submit">${esc(t('signIn'))}</button>
    ${langRow()}
  </form></main>`;
  $app.querySelectorAll('[data-lang]').forEach((b) => (b.onclick = () => { setLang(b.dataset.lang); renderLogin(); }));
  const form = document.getElementById('loginForm'), err = document.getElementById('loginErr');
  if (state.loginError) err.textContent = state.loginError;
  form.onsubmit = async (e) => {
    e.preventDefault();
    err.textContent = ''; state.loginError = '';
    if (!validate(form, { username: (v) => (v ? '' : t('required')), password: (v) => (v ? '' : t('required')) })) return;
    const btn = form.querySelector('[type=submit]');
    await busy(btn, async () => {
      const { data, error } = await sb.auth.signInWithPassword({ email: usernameEmail(form.elements.username.value), password: form.elements.password.value });
      if (error) { err.textContent = /invalid login credentials/i.test(error.message) ? t('badLogin') : t('error', { m: error.message }); return; }
      state.session = data.session; state.profile = null;
      if (location.hash && location.hash !== '#/') history.replaceState(null, '', '#/');
      await route();
    });
  };
}

// ───────── Dashboard ─────────
async function renderDashboard() {
  const projects = state.projects.filter((p) => p.active);
  const sel = projects.find((p) => p.id === state.projectFilter) ? state.projectFilter : null;
  const p = state.profile;
  const head = `<div class="page-head"><div><h1>${esc(t('hello', { n: (p.full_name || p.username).split(' ')[0] }))}</h1><p class="muted">${esc(new Date().toLocaleDateString(locale(), { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' }))}</p></div>
    ${projects.length > 1 ? `<label class="field" style="min-width:220px"><span class="lbl">${esc(t('project'))}</span><select class="input" id="projSel"><option value="">${esc(t('allProjects'))}</option>${projects.map((x) => `<option value="${x.id}" ${x.id === sel ? 'selected' : ''}>${esc(x.code)} · ${esc(x.name)}</option>`).join('')}</select></label>` : ''}</div>`;
  if (!projects.length) {
    $app.innerHTML = shell('dashboard', head + `<div class="card empty">${icon('layers')}<p>${esc(t('noProjects'))}</p></div>`);
    return bindShell();
  }
  const tiles = [
    ['open', 'open', t('openActions')], ['late', 'late', t('overdue')], ['soon', 'soon', t('dueThisWeek')],
    ['done', 'done', t('closedThisMonth')], ['sap', 'sap', t('sapQueue')],
  ];
  $app.innerHTML = shell('dashboard', head + `
    <section class="kpis" aria-label="KPI">${tiles.map(([k, ic, lbl]) => `<div class="kpi${k === 'late' ? ' late' : ''}"><div class="kpi-top">${icon(ic)}<span>${esc(lbl)}</span></div><div class="kpi-val" id="kpi-${k}">…</div></div>`).join('')}</section>
    <h2 class="section-title">${esc(t('comingNext'))}</h2>
    <div class="form-grid two">
      <div class="card flat row" style="align-items:flex-start">${icon('calendar')}<div><strong>${esc(t('meetings'))}</strong><p class="small muted">${esc(t('comingMeetings'))}</p></div></div>
      <div class="card flat row" style="align-items:flex-start">${icon('actions')}<div><strong>${esc(t('actions'))}</strong><p class="small muted">${esc(t('comingActions'))}</p></div></div>
    </div>`);
  bindShell();
  const ps = document.getElementById('projSel');
  if (ps) ps.onchange = () => { state.projectFilter = ps.value ? Number(ps.value) : null; renderDashboard(); };

  const today = new Date(); const in7 = new Date(); in7.setDate(today.getDate() + 7);
  const monthStart = new Date(today.getFullYear(), today.getMonth(), 1);
  const base = () => { let q = sb.from('actions_view').select('id', { count: 'exact', head: true }); if (sel) q = q.eq('project_id', sel); return q; };
  const openSt = ['open', 'in_progress'];
  const queries = {
    open: base().in('status', openSt),
    late: base().eq('overdue', true),
    soon: base().in('status', openSt).gte('due_date', isoDate(today)).lte('due_date', isoDate(in7)),
    done: base().eq('status', 'done').gte('closed_at', monthStart.toISOString()),
    sap: base().eq('type', 'sap').eq('sap_state', 'pending'),
  };
  await Promise.all(Object.entries(queries).map(async ([k, q]) => {
    const { count, error } = await q;
    const el = document.getElementById(`kpi-${k}`);
    if (el) el.textContent = error ? '—' : (count ?? 0).toLocaleString(locale());
    if (error) console.warn(error);
  }));
}

function renderComing(which) {
  $app.innerHTML = shell(which, `<div class="page-head"><h1>${esc(t(which))}</h1></div>
    <div class="card empty">${icon(which === 'meetings' ? 'calendar' : 'actions')}<p><strong>${esc(t('comingNext'))}</strong></p><p class="small">${esc(t(which === 'meetings' ? 'comingMeetings' : 'comingActions'))}</p></div>`);
  bindShell();
}

// ───────── My account ─────────
function renderMe() {
  const p = state.profile;
  $app.innerHTML = shell('', `<div class="page-head"><h1>${esc(t('myAccount'))}</h1></div>
    <div class="form-grid two" style="align-items:start">
      <form class="card stack" id="prefs" novalidate>
        <h2>${esc(p.full_name || p.username)}</h2><p class="small muted" style="margin-top:2px">${esc(p.username)}</p>
        <label class="field"><span class="lbl">${esc(t('email'))} <span class="opt">(${esc(t('optional'))})</span></span><input class="input" type="email" name="email" autocomplete="email" value="${esc(p.email)}"><span class="hint">${esc(t('emailHint'))}</span></label>
        <label class="field"><span class="lbl">${esc(t('language'))}</span><select class="input" name="language">${LANGS.map((l) => `<option value="${l}" ${l === p.language ? 'selected' : ''}>${LANG_NAMES[l]}</option>`).join('')}</select></label>
        <label class="check"><input type="checkbox" name="reminders" ${p.reminders ? 'checked' : ''}><span>${esc(t('remindersMe'))}</span></label>
        <button class="btn primary" type="submit">${esc(t('save'))}</button>
      </form>
      <form class="card stack" id="pw" novalidate>
        <h2>${esc(t('password'))}</h2>
        <label class="field"><span class="lbl">${esc(t('newPassword'))}</span><input class="input" type="password" name="password" autocomplete="new-password"><span class="hint">${esc(t('passwordHint'))}</span></label>
        <button class="btn" type="submit">${icon('key')}${esc(t('setPassword'))}</button>
      </form>
    </div>`);
  bindShell();
  const f = document.getElementById('prefs');
  f.onsubmit = (e) => {
    e.preventDefault();
    if (!validate(f, { email: (v) => (v && !EMAIL_RE.test(v) ? t('badEmail') : '') })) return;
    busy(f.querySelector('[type=submit]'), async () => {
      const prefs = { p_language: f.elements.language.value, p_email: f.elements.email.value.trim(), p_reminders: f.elements.reminders.checked };
      const { error } = await sb.rpc('update_my_prefs', prefs); if (error) throw error;
      Object.assign(state.profile, { language: prefs.p_language, email: prefs.p_email.toLowerCase(), reminders: prefs.p_reminders });
      setLang(prefs.p_language); toast(t('prefsSaved')); renderMe();
    });
  };
  const pw = document.getElementById('pw');
  pw.onsubmit = (e) => {
    e.preventDefault();
    if (!validate(pw, { password: (v) => (v.length < 8 ? t('SHORT_PASSWORD') : '') })) return;
    busy(pw.querySelector('[type=submit]'), async () => {
      const { error } = await sb.rpc('admin_set_password', { p_user: p.id, p_password: pw.elements.password.value }); if (error) throw error;
      pw.reset(); toast(t('passwordSet'));
    });
  };
}

// ───────── Admin ─────────
async function renderAdmin(tab) {
  const tabs = [['projects', 'layers'], ['users', 'users'], ['settings', 'sliders']];
  if (!tabs.some(([k]) => k === tab)) tab = 'projects';
  $app.innerHTML = shell('admin', `<div class="page-head"><h1>${esc(t('admin'))}</h1></div>
    <nav class="tabs">${tabs.map(([k, ic]) => `<a href="#/admin/${k}"${k === tab ? ' aria-current="page"' : ''}>${icon(ic)}${esc(t(k))}</a>`).join('')}</nav>
    <section id="pane"><p class="muted">…</p></section>`);
  bindShell();
  const pane = document.getElementById('pane');
  await ({ projects: adminProjects, users: adminUsers, settings: adminSettings })[tab](pane);
}

function openDialog(html, onReady) {
  const d = document.createElement('dialog');
  d.className = 'dialog'; d.innerHTML = html;
  document.body.appendChild(d);
  d.addEventListener('close', () => d.remove());
  d.querySelectorAll('[data-close]').forEach((b) => (b.onclick = () => d.close()));
  d.showModal();
  onReady?.(d);
  return d;
}
const dialogHead = (title) => `<div class="dialog-head"><h2>${esc(title)}</h2><button class="btn ghost icon-btn" type="button" data-close aria-label="${esc(t('cancel'))}">${icon('close')}</button></div>`;

async function refreshProjects() {
  const { data, error } = await sb.from('projects').select('*').order('code'); if (error) throw error;
  state.projects = data || [];
}

async function adminProjects(pane) {
  const [, { data: members, error }] = await Promise.all([refreshProjects(), sb.from('project_members').select('project_id, role')]);
  if (error) throw error;
  const count = (pid, role) => (members || []).filter((m) => m.project_id === pid && (!role || m.role === role)).length;
  pane.innerHTML = `<div class="row" style="justify-content:flex-end;margin-bottom:var(--s3)"><button class="btn primary" id="addProj">${icon('plus')}${esc(t('newProject'))}</button></div>
    ${state.projects.length ? `<div class="table-wrap"><table class="table"><thead><tr><th>${esc(t('code'))}</th><th>${esc(t('name'))}</th><th>${esc(t('members'))}</th><th>${esc(t('active'))}</th><th><span class="sr">${esc(t('edit'))}</span></th></tr></thead><tbody>
      ${state.projects.map((p) => `<tr><td class="num"><strong>${esc(p.code)}</strong></td><td>${esc(p.name)}</td>
        <td class="small">${count(p.id)} <span class="muted">· ${esc(t('roleChair'))} ${count(p.id, 'chair')} · ${esc(t('rolePlanner'))} ${count(p.id, 'planner')}</span></td>
        <td>${p.active ? `<span class="badge">${icon('done')}${esc(t('active'))}</span>` : `<span class="badge off">${esc(t('inactive'))}</span>`}</td>
        <td style="text-align:end"><button class="btn sm" data-edit="${p.id}">${esc(t('edit'))}</button></td></tr>`).join('')}
    </tbody></table></div>` : `<div class="card empty">${icon('layers')}<p>${esc(t('noResults'))}</p></div>`}`;
  pane.querySelector('#addProj').onclick = () => projectDialog(null, pane);
  pane.querySelectorAll('[data-edit]').forEach((b) => (b.onclick = () => projectDialog(state.projects.find((p) => p.id === Number(b.dataset.edit)), pane)));
}

function projectDialog(p, pane) {
  openDialog(`<form method="dialog" novalidate>${dialogHead(p ? `${t('edit')} · ${p.code}` : t('newProject'))}
    <div class="form-grid two">
      <label class="field"><span class="lbl">${esc(t('code'))}</span><input class="input" name="code" value="${esc(p?.code || '')}" ${p ? 'readonly' : ''} autocapitalize="characters" maxlength="12"><span class="hint">${esc(t('codeHint', { c: p?.code || 'PRJ1' }))}</span></label>
      <label class="field"><span class="lbl">${esc(t('name'))}</span><input class="input" name="name" value="${esc(p?.name || '')}"></label>
    </div>
    <label class="check" style="margin-top:var(--s4)"><input type="checkbox" name="active" ${!p || p.active ? 'checked' : ''}><span>${esc(t('active'))}</span></label>
    <div class="dialog-foot"><button class="btn" type="button" data-close>${esc(t('cancel'))}</button><button class="btn primary" type="submit" value="save">${esc(t('save'))}</button></div></form>`, (d) => {
    const f = d.querySelector('form');
    f.elements.code.addEventListener('input', () => { f.elements.code.value = f.elements.code.value.toUpperCase(); });
    f.onsubmit = (e) => {
      e.preventDefault();
      if (!validate(f, { code: (v) => (/^[A-Z0-9][A-Z0-9-]{1,11}$/.test(v) ? '' : t('badCode')), name: (v) => (v ? '' : t('required')) })) return;
      busy(f.querySelector('[type=submit]'), async () => {
        const row = { name: f.elements.name.value.trim(), active: f.elements.active.checked };
        const { error } = p ? await sb.from('projects').update(row).eq('id', p.id) : await sb.from('projects').insert({ ...row, code: f.elements.code.value.trim() });
        if (error) throw error;
        d.close(); toast(p ? t('saved') : t('projectCreated')); adminProjects(pane);
      });
    };
  });
}

async function adminUsers(pane) {
  const [{ data: users, error: e1 }, { data: members, error: e2 }] = await Promise.all([
    sb.from('profiles').select('*').order('full_name'), sb.from('project_members').select('*'), refreshProjects(),
  ]);
  if (e1 || e2) throw e1 || e2;
  state.people = Object.fromEntries((users || []).map((u) => [u.id, u]));
  const rolesOf = (uid) => (members || []).filter((m) => m.user_id === uid);
  const code = (pid) => state.projects.find((p) => p.id === pid)?.code || '?';
  const roleName = { chair: t('roleChair'), planner: t('rolePlanner'), member: t('roleMember') };
  const render = (q = '') => {
    const list = (users || []).filter((u) => !q || `${u.username} ${u.full_name} ${u.email}`.toLowerCase().includes(q.toLowerCase()));
    pane.querySelector('#userList').innerHTML = list.length ? list.map((u) => `<button class="user-row" type="button" data-user="${u.id}">
      <span class="avatar" aria-hidden="true">${esc(initials(u))}</span>
      <span class="grow"><strong>${esc(u.full_name || u.username)}</strong> <span class="small muted">${esc(u.username)}</span>
        <span class="row wrap small" style="margin-top:4px">${u.role === 'admin' ? `<span class="badge admin">${icon('shield')}${esc(t('roleAdmin'))}</span>` : ''}
        ${rolesOf(u.id).map((m) => `<span class="badge">${esc(code(m.project_id))} · ${esc(roleName[m.role])}</span>`).join('')}
        ${u.active ? '' : `<span class="badge off">${esc(t('inactive'))}</span>`}</span></span>
      <span class="small muted" style="white-space:nowrap">${esc(t('edit'))}</span></button>`).join('') : `<p class="muted">${esc(t('noResults'))}</p>`;
    pane.querySelectorAll('[data-user]').forEach((b) => (b.onclick = () => userDialog(users.find((u) => u.id === b.dataset.user), rolesOf(b.dataset.user), pane)));
  };
  pane.innerHTML = `<div class="row wrap" style="margin-bottom:var(--s3)">
      <label class="field grow" style="min-width:200px"><span class="sr">${esc(t('search'))}</span><input class="input" type="search" id="userSearch" placeholder="${esc(t('search'))}"></label>
      <button class="btn primary" id="addUser">${icon('plus')}${esc(t('newUser'))}</button></div>
    <div class="user-list" id="userList"></div>`;
  render();
  pane.querySelector('#userSearch').oninput = (e) => render(e.target.value);
  pane.querySelector('#addUser').onclick = () => userDialog(null, [], pane);
}

function userDialog(u, roles, pane) {
  const roleOf = (pid) => roles.find((r) => r.project_id === pid)?.role || '';
  const opts = (pid) => [['', t('notMember')], ['member', t('roleMember')], ['chair', t('roleChair')], ['planner', t('rolePlanner')]]
    .map(([v, l]) => `<option value="${v}" ${roleOf(pid) === v ? 'selected' : ''}>${esc(l)}</option>`).join('');
  const self = u && u.id === state.profile.id;
  openDialog(`<form method="dialog" novalidate>${dialogHead(u ? (u.full_name || u.username) : t('newUser'))}
    <div class="form-grid two">
      <label class="field"><span class="lbl">${esc(t('username'))}</span><input class="input" name="username" value="${esc(u?.username || '')}" ${u ? 'readonly' : ''} autocapitalize="none" spellcheck="false" autocomplete="off"></label>
      <label class="field"><span class="lbl">${esc(t('fullName'))}</span><input class="input" name="full_name" value="${esc(u?.full_name || '')}" autocomplete="off"></label>
      <label class="field"><span class="lbl">${esc(t('email'))} <span class="opt">(${esc(t('optional'))})</span></span><input class="input" type="email" name="email" value="${esc(u?.email || '')}" autocomplete="off"><span class="hint">${esc(t('emailHint'))}</span></label>
      <label class="field"><span class="lbl">${esc(t('language'))}</span><select class="input" name="language">${LANGS.map((l) => `<option value="${l}" ${l === (u?.language || 'fr') ? 'selected' : ''}>${LANG_NAMES[l]}</option>`).join('')}</select></label>
      <label class="field"><span class="lbl">${esc(t('globalRole'))}</span><select class="input" name="role" ${self ? 'disabled' : ''}><option value="user">${esc(t('roleUser'))}</option><option value="admin" ${u?.role === 'admin' ? 'selected' : ''}>${esc(t('roleAdmin'))}</option></select></label>
      <label class="field"><span class="lbl">${esc(u ? t('newPassword') : t('password'))}${u ? ` <span class="opt">(${esc(t('optional'))})</span>` : ''}</span><input class="input" type="password" name="password" autocomplete="new-password"><span class="hint">${esc(t('passwordHint'))}</span></label>
    </div>
    ${u ? `<label class="check" style="margin-top:var(--s4)"><input type="checkbox" name="active" ${u.active ? 'checked' : ''} ${self ? 'disabled' : ''}><span>${esc(t('active'))}</span></label>` : ''}
    <fieldset style="margin-top:var(--s5)"><legend>${esc(t('projectMembership'))}</legend>
      <p class="small muted" style="margin-bottom:var(--s3)">${esc(t('roleHelp'))}</p>
      <div class="member-grid">${state.projects.map((p) => `<div class="row"><span><strong>${esc(p.code)}</strong> <span class="muted small">${esc(p.name)}</span></span>
        <label class="sr" for="pr-${p.id}">${esc(t('role'))} ${esc(p.code)}</label><select class="input" id="pr-${p.id}" data-project="${p.id}">${opts(p.id)}</select></div>`).join('') || `<p class="muted small">${esc(t('noResults'))}</p>`}</div>
    </fieldset>
    <div class="dialog-foot"><button class="btn" type="button" data-close>${esc(t('cancel'))}</button><button class="btn primary" type="submit">${esc(t('save'))}</button></div></form>`, (d) => {
    const f = d.querySelector('form');
    f.onsubmit = (e) => {
      e.preventDefault();
      const ok = validate(f, {
        username: (v) => (u || /^[a-zA-Z0-9._-]{3,30}$/.test(v) ? '' : t('BAD_USERNAME')),
        full_name: (v) => (v ? '' : t('required')),
        email: (v) => (v && !EMAIL_RE.test(v) ? t('badEmail') : ''),
        password: (v) => ((!u || v) && v.length < 8 ? t('SHORT_PASSWORD') : ''),
      });
      if (!ok) return;
      busy(f.querySelector('[type=submit]'), async () => {
        const el = f.elements;
        let uid = u?.id;
        if (u) {
          const { error } = await sb.rpc('admin_update_user', {
            p_user: uid, p_full_name: el.full_name.value.trim(), p_role: self ? 'admin' : el.role.value,
            p_active: self ? true : el.active.checked, p_email: el.email.value.trim(), p_language: el.language.value,
          });
          if (error) throw error;
          if (el.password.value) { const r = await sb.rpc('admin_set_password', { p_user: uid, p_password: el.password.value }); if (r.error) throw r.error; }
        } else {
          const { data, error } = await sb.rpc('admin_create_user', {
            p_username: el.username.value.trim(), p_full_name: el.full_name.value.trim(), p_password: el.password.value,
            p_role: el.role.value, p_email: el.email.value.trim(), p_language: el.language.value,
          });
          if (error) throw error;
          uid = data;
        }
        // Project roles: only write what changed.
        const wanted = [...f.querySelectorAll('[data-project]')].map((s) => ({ project_id: Number(s.dataset.project), role: s.value }));
        const removed = wanted.filter((w) => !w.role && roleOf(w.project_id)).map((w) => w.project_id);
        const upserts = wanted.filter((w) => w.role && w.role !== roleOf(w.project_id)).map((w) => ({ ...w, user_id: uid }));
        if (removed.length) { const r = await sb.from('project_members').delete().eq('user_id', uid).in('project_id', removed); if (r.error) throw r.error; }
        if (upserts.length) { const r = await sb.from('project_members').upsert(upserts, { onConflict: 'project_id,user_id' }); if (r.error) throw r.error; }
        d.close(); toast(u ? t('saved') : t('userCreated'));
        if (uid === state.profile.id) state.profile = null; // reload own context (language, memberships)
        if (!state.profile) await loadContext();
        adminUsers(pane);
      });
    };
  });
}

async function adminSettings(pane) {
  const { data: s, error } = await sb.from('settings').select('*').eq('id', 1).single(); if (error) throw error;
  const days = t('days');
  pane.innerHTML = `<form class="card stack" id="setForm" novalidate style="max-width:760px">
    <h2>${esc(t('emailSection'))}</h2>
    <div class="form-grid two">
      <label class="field"><span class="lbl">${esc(t('senderName'))}</span><input class="input" name="sender_name" value="${esc(s.sender_name)}"></label>
      <label class="field"><span class="lbl">${esc(t('timezone'))}</span><input class="input" name="timezone" value="${esc(s.timezone)}"></label>
    </div>
    <label class="check"><input type="checkbox" name="email_minutes" ${s.email_minutes ? 'checked' : ''}><span>${esc(t('emailMinutes'))}</span></label>
    <fieldset class="stack-sm" style="border-top:1px solid var(--border);padding-top:var(--s4)">
      <label class="check"><input type="checkbox" name="email_reminders" ${s.email_reminders ? 'checked' : ''}><span>${esc(t('emailReminders'))}</span></label>
      <div class="form-grid two">
        <label class="field"><span class="lbl">${esc(t('reminderTime'))}</span><input class="input" type="time" name="reminder_time" value="${esc(s.reminder_time)}"></label>
        <label class="field"><span class="lbl">${esc(t('reminderDays'))}</span><input class="input" type="number" min="0" max="14" name="reminder_days_ahead" value="${s.reminder_days_ahead}"></label>
      </div>
    </fieldset>
    <fieldset class="stack-sm" style="border-top:1px solid var(--border);padding-top:var(--s4)">
      <label class="check"><input type="checkbox" name="email_weekly" ${s.email_weekly ? 'checked' : ''}><span>${esc(t('emailWeekly'))}</span></label>
      <div class="form-grid two">
        <label class="field"><span class="lbl">${esc(t('weeklyDay'))}</span><select class="input" name="weekly_day">${days.map((d, i) => `<option value="${i + 1}" ${s.weekly_day === i + 1 ? 'selected' : ''}>${esc(d)}</option>`).join('')}</select></label>
        <label class="field"><span class="lbl">${esc(t('weeklyTime'))}</span><input class="input" type="time" name="weekly_time" value="${esc(s.weekly_time)}"></label>
      </div>
      <label class="field"><span class="lbl">${esc(t('weeklyRecipients'))}</span><textarea class="input" name="weekly_recipients" rows="2" style="min-height:72px">${esc((s.weekly_recipients || []).join(', '))}</textarea><span class="hint">${esc(t('commaSeparated'))}</span></label>
    </fieldset>
    <button class="btn primary" type="submit">${esc(t('save'))}</button></form>`;
  const f = pane.querySelector('#setForm');
  const emails = () => f.elements.weekly_recipients.value.split(/[,;\s]+/).map((x) => x.trim().toLowerCase()).filter(Boolean);
  f.onsubmit = (e) => {
    e.preventDefault();
    const ok = validate(f, {
      sender_name: (v) => (v ? '' : t('required')),
      timezone: (v) => (v ? '' : t('required')),
      reminder_time: (v) => (/^\d\d:\d\d$/.test(v) ? '' : t('required')),
      weekly_time: (v) => (/^\d\d:\d\d$/.test(v) ? '' : t('required')),
      reminder_days_ahead: (v) => (/^\d+$/.test(v) && Number(v) <= 14 ? '' : '0–14'),
      weekly_recipients: () => (emails().every((x) => EMAIL_RE.test(x)) ? '' : t('badEmail')),
    });
    if (!ok) return;
    busy(f.querySelector('[type=submit]'), async () => {
      const el = f.elements;
      const row = {
        sender_name: el.sender_name.value.trim(), timezone: el.timezone.value.trim(),
        email_minutes: el.email_minutes.checked, email_reminders: el.email_reminders.checked, email_weekly: el.email_weekly.checked,
        reminder_time: el.reminder_time.value, reminder_days_ahead: Number(el.reminder_days_ahead.value),
        weekly_day: Number(el.weekly_day.value), weekly_time: el.weekly_time.value, weekly_recipients: emails(),
        updated_at: new Date().toISOString(),
      };
      const { error: err } = await sb.from('settings').update(row).eq('id', 1); if (err) throw err;
      state.settings = { ...state.settings, ...row }; toast(t('saved'));
    });
  };
}

// ───────── Boot ─────────
window.addEventListener('online', () => route());
window.addEventListener('offline', () => route());
(async () => {
  document.documentElement.lang = getLang();
  if (sb) {
    sb.auth.onAuthStateChange((event, session) => {
      if (event === 'SIGNED_OUT') { state.session = null; state.profile = null; history.replaceState(null, '', '#/'); renderLogin(); }
      else if (session) state.session = session;
    });
    const { data } = await sb.auth.getSession();
    state.session = data.session;
  }
  await route();
})().catch(fail);
if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => {});
