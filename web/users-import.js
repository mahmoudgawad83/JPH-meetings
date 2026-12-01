// Admin › Users: export the user list to Excel and bulk-import users from the same file.
// Passwords never travel in the file: each new person gets a random temporary password, e-mailed with the
// welcome e-mail when they have an address, otherwise listed on a login sheet downloaded once after the import.
import { t } from './i18n.js';
import { sb, state, icon, esc, toast, busy, q, openDialog, dialogHead, loadScript, saveBlob, fileStamp, EMAIL_RE, errText } from './core.js';

const EXCELJS = 'https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js';
const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const norm = (s) => String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
const cellText = (c) => {
  const v = c?.value;
  if (v === null || v === undefined) return '';
  if (typeof v === 'object') { if (v.richText) return v.richText.map((r) => r.text).join(''); if ('result' in v) return String(v.result ?? ''); if (v.text) return String(v.text); if (v.hyperlink) return String(v.text || v.hyperlink).replace(/^mailto:/, ''); }
  return String(v);
};
// Column headers accepted (English or French); project columns are the project codes.
const COLS = {
  username: ['username', 'user name', 'login', 'nom d utilisateur', 'utilisateur', 'identifiant'],
  full_name: ['full name', 'name', 'nom complet', 'nom', 'nom et prenom'],
  email: ['email', 'e mail', 'mail', 'adresse e mail'],
  language: ['language', 'langue'],
  company: ['company', 'company position', 'position', 'societe', 'entreprise', 'poste'],
  phone: ['phone', 'telephone', 'tel', 'mobile'],
  admin: ['admin', 'administrator', 'administrateur'],
  groups: ['groups', 'group', 'groupes', 'groupe', 'teams', 'team', 'equipes', 'equipe'],
};
// "Planning, HSE" → names (comma or semicolon); "None" removes every group.
const splitGroups = (txt) => String(txt || '').split(/[,;]+/).map((x) => x.trim()).filter(Boolean);
const ROLE = { manager: 'manager', gestionnaire: 'manager', directeur: 'manager', chair: 'chair', animateur: 'chair', president: 'chair', planner: 'planner', planificateur: 'planner', member: 'member', membre: 'member' };
const NONE = ['none', 'aucun', 'no', 'non', '-', '—', 'x'];
// Project columns, then JPH (a JPH role = the same role in every project).
const projectsForRoles = () => state.projects.slice().sort((a, b) => Number(a.is_global) - Number(b.is_global) || a.code.localeCompare(b.code));
export function tempPassword() {
  const L = 'abcdefghijkmnpqrstuvwxyz', r = crypto.getRandomValues(new Uint32Array(8));
  return `Jph-${[...r.slice(0, 4)].map((x) => L[x % L.length]).join('')}-${[...r.slice(4)].map((x) => x % 10).join('')}`;
}
function styleHeader(ws, n) {
  const row = ws.getRow(1); row.height = 22;
  for (let i = 1; i <= n; i++) { const c = row.getCell(i); c.font = { bold: true, color: { argb: 'FFFFFFFF' } }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF253C8D' } }; c.alignment = { vertical: 'middle' }; }
}

// ───────── Export: the current users in the import format (also the template) ─────────
export async function exportUsers() {
  await loadScript(EXCELJS);
  const [users, members, groups, gm] = await Promise.all([q(sb.from('profiles').select('*').order('full_name')), q(sb.from('project_members').select('*')),
    q(sb.from('user_groups').select('*').order('position').order('name')).catch(() => []), q(sb.from('user_group_members').select('*')).catch(() => [])]);
  const projects = projectsForRoles();
  const roleLabel = { manager: 'Manager', chair: 'Chair', planner: 'Planner', member: 'Member' };
  const wb = new window.ExcelJS.Workbook();
  const ws = wb.addWorksheet('Users', { views: [{ state: 'frozen', ySplit: 1 }] });
  ws.columns = [
    { header: 'Username', key: 'username', width: 22 }, { header: 'Full name', key: 'full_name', width: 28 }, { header: 'E-mail', key: 'email', width: 32 },
    { header: 'Language', key: 'language', width: 10 }, { header: 'Company', key: 'company', width: 16 }, { header: 'Phone', key: 'phone', width: 18 },
    { header: 'Admin', key: 'admin', width: 8 }, ...projects.map((p) => ({ header: p.code, key: `p${p.id}`, width: 11 })), { header: 'Groups', key: 'groups', width: 34 },
  ];
  styleHeader(ws, 8 + projects.length);
  for (const u of users) {
    ws.addRow({ username: u.username, full_name: u.full_name, email: u.email, language: u.language, company: u.company, phone: u.phone, admin: u.role === 'admin' ? 'yes' : '', groups: groups.filter((g) => gm.some((m) => m.group_id === g.id && m.user_id === u.id)).map((g) => g.name).join(', '),
      ...Object.fromEntries(projects.map((p) => [`p${p.id}`, roleLabel[members.find((m) => m.user_id === u.id && m.project_id === p.id)?.role] || ''])) });
  }
  const roleList = '"Manager,Chair,Planner,Member,None"';
  for (let r = 2; r <= Math.max(200, users.length + 100); r++) {
    ws.getCell(r, 4).dataValidation = { type: 'list', allowBlank: true, formulae: ['"fr,en"'] };
    ws.getCell(r, 7).dataValidation = { type: 'list', allowBlank: true, formulae: ['"yes,no"'] };
    projects.forEach((p, i) => { ws.getCell(r, 8 + i).dataValidation = { type: 'list', allowBlank: true, formulae: [roleList] }; });
  }
  const g = wb.addWorksheet(t('usersGuideSheet'));
  g.columns = [{ width: 120 }];
  t('usersGuideText').split('\n').forEach((l) => g.addRow([l]));
  saveBlob(new Blob([await wb.xlsx.writeBuffer()], { type: XLSX_TYPE }), `JPH_Meetings_users_${fileStamp()}.xlsx`);
}

// ───────── Reading the file ─────────
function parseUsers(wb, existing) {
  const projects = projectsForRoles();
  let ws = null, header = 0, map = null;
  wb.eachSheet((sheet) => {
    if (ws) return;
    for (let r = 1; r <= Math.min(sheet.rowCount, 10); r++) {
      const m = {};
      sheet.getRow(r).eachCell((c, ci) => {
        const h = norm(cellText(c));
        for (const [k, names] of Object.entries(COLS)) if (!m[k] && names.includes(h)) m[k] = ci;
        const p = projects.find((x) => norm(x.code) === h);
        if (p) (m.projects ||= {})[p.id] = ci;
      });
      if (m.full_name || m.username) { ws = sheet; header = r; map = m; return; }
    }
  });
  if (!ws) return null;
  const byName = new Map(existing.map((u) => [u.username, u]));
  // Review against the current accounts: same username, else same e-mail, else same full name (a second account is never
  // created for someone who already has one under another username).
  const byEmail = new Map(existing.filter((u) => u.email).map((u) => [u.email.toLowerCase(), u]));
  const fullKey = (n) => norm(n).split(' ').filter(Boolean).sort().join(' ');
  const byFull = new Map(existing.filter((u) => u.full_name).map((u) => [fullKey(u.full_name), u]));
  const taken = new Set(existing.map((u) => u.username));
  const rows = [];
  for (let r = header + 1; r <= ws.rowCount; r++) {
    const row = ws.getRow(r);
    const get = (k) => (map[k] ? cellText(row.getCell(map[k])).trim() : '');
    const rec = { line: r, username: get('username').toLowerCase(), full_name: get('full_name'), email: get('email').toLowerCase(), language: norm(get('language')),
      company: get('company'), phone: get('phone'), admin: norm(get('admin')), roles: {}, problems: [] };
    if (!rec.username && !rec.full_name && !rec.email) continue; // empty line
    rec.language = ['en', 'english', 'anglais'].includes(rec.language) ? 'en' : 'fr';
    rec.isAdmin = ['yes', 'oui', 'y', 'true', '1', 'admin', 'x'].includes(rec.admin);
    for (const [pid, ci] of Object.entries(map.projects || {})) {
      const v = norm(cellText(row.getCell(ci)));
      if (!v) continue;
      if (NONE.includes(v)) rec.roles[pid] = '';
      else if (ROLE[v]) rec.roles[pid] = ROLE[v];
      else rec.problems.push(t('impBadRole', { v: cellText(row.getCell(ci)), p: projects.find((x) => x.id === Number(pid))?.code }));
    }
    if (map.groups) {
      const raw = cellText(row.getCell(map.groups)).trim();
      if (raw) rec.groups = NONE.includes(norm(raw)) ? [] : splitGroups(raw);
    }
    if (rec.email && !EMAIL_RE.test(rec.email)) rec.problems.push(t('badEmail'));
    const known = (rec.email && byEmail.get(rec.email)) || (rec.full_name && byFull.get(fullKey(rec.full_name)));
    if (known && (!rec.username || !byName.has(rec.username)) && known.username !== rec.username) {
      rec.matched = rec.email && byEmail.get(rec.email) === known ? 'email' : 'name'; rec.fileUsername = rec.username; rec.username = known.username;
    }
    if (!rec.username) { // derive one: e-mail before @, else first.last
      const base = (rec.email ? rec.email.split('@')[0] : norm(rec.full_name).split(' ').filter(Boolean).slice(0, 2).join('.')).replace(/[^a-z0-9._-]/g, '').slice(0, 26) || 'user';
      let u = base.length >= 3 ? base : `${base}.user`, n = 2;
      while (taken.has(u)) u = `${base}${n++}`;
      rec.username = u; rec.derived = true;
    }
    if (!/^[a-z0-9._-]{3,30}$/.test(rec.username)) rec.problems.push(t('BAD_USERNAME'));
    rec.existing = byName.get(rec.username) || null;
    if (rec.existing && rec.email && rec.existing.email && rec.existing.email.toLowerCase() !== rec.email) rec.emailDiffers = rec.existing.email;
    if (rec.existing && !rec.existing.email && rec.email) rec.emailNew = true;
    if (!rec.existing && !rec.full_name) rec.problems.push(t('impNoName'));
    if (rows.some((x) => x.username === rec.username)) rec.problems.push(t('impDuplicate'));
    taken.add(rec.username);
    rows.push(rec);
  }
  return { rows, sheet: ws.name, projectCols: Object.keys(map.projects || {}).length };
}

// ───────── Dialog: file → preview → import → results ─────────
export function importUsersDialog(onDone) {
  let parsed = null;
  openDialog(`<form method="dialog" novalidate class="stack">${dialogHead(t('impTitle'))}
    <div class="info">${icon('info')}<p class="small">${esc(t('impHelp'))}</p></div>
    <div class="row wrap" style="gap:var(--s3);align-items:flex-end">
      <label class="field grow" style="min-width:260px"><span class="lbl">${esc(t('sapFile'))}</span><input class="input" type="file" name="file" accept=".xlsx"></label>
      <button class="btn" type="button" id="impTpl">${icon('download')}${esc(t('impTemplate'))}</button>
    </div>
    <div id="impPreview"></div>
    <div class="dialog-foot"><button class="btn" type="button" data-close>${esc(t('cancel'))}</button><button class="btn primary" type="submit" disabled>${esc(t('impRun'))}</button></div></form>`, (d) => {
    const f = d.querySelector('form'), box = d.querySelector('#impPreview'), go = f.querySelector('[type=submit]');
    d.querySelector('#impTpl').onclick = (e) => busy(e.currentTarget, exportUsers, t('preparing'));
    const plan = () => {
      const upd = f.elements.update?.checked;
      return parsed.rows.map((r) => ({ ...r, action: r.problems.length ? 'error' : r.existing ? (upd ? 'update' : 'skip') : 'create' }));
    };
    const draw = () => {
      const rows = plan();
      const n = (a) => rows.filter((r) => r.action === a).length;
      const roleTxt = (r) => Object.entries(r.roles).map(([pid, role]) => `${state.projects.find((p) => p.id === Number(pid))?.code} · ${role ? t(`role${role[0].toUpperCase()}${role.slice(1)}`) : '—'}`).join(', ');
      box.innerHTML = `<div class="stack-sm">
        <p class="small">${esc(t('impFound', { n: rows.length, s: parsed.sheet }))} · <b>${n('create')}</b> ${esc(t('impToCreate'))} · <b>${n('update')}</b> ${esc(t('impToUpdate'))} · ${n('skip')} ${esc(t('impToSkip'))}${n('error') ? ` · <b style="color:var(--danger)">${n('error')} ${esc(t('impWithErrors'))}</b>` : ''}</p>
        ${parsed.projectCols ? '' : `<p class="small muted">${esc(t('impNoProjectCols'))}</p>`}
        <label class="check"><input type="checkbox" name="welcome" ${f.elements.welcome?.checked ? 'checked' : ''}><span>${esc(t('impWelcome'))}</span></label>
        <p class="small muted" style="margin:0">${esc(t('impWelcomeLater'))}</p>
        <label class="check"><input type="checkbox" name="update" ${f.elements.update?.checked ? 'checked' : ''}><span>${esc(t('impUpdate'))}</span></label>
        <div class="table-wrap" style="max-height:340px;overflow:auto"><table class="table"><thead><tr><th>#</th><th>${esc(t('username'))}</th><th>${esc(t('fullName'))}</th><th>${esc(t('email'))}</th><th>${esc(t('impRoles'))}</th><th>${esc(t('impAction'))}</th></tr></thead><tbody>
        ${rows.map((r) => `<tr><td class="num small">${r.line}</td><td class="nowrap"><b>${esc(r.username)}</b>${r.derived ? ` <span class="small muted">(${esc(t('impDerived'))})</span>` : ''}</td><td>${esc(r.full_name || r.existing?.full_name || '')}</td><td class="small">${esc(r.email) || `<span class="muted">${esc(t('impNoEmail'))}</span>`}${r.emailDiffers ? `<span class="small" style="display:block;color:var(--late,#c2410c)">${esc(t('impEmailDiffers', { e: r.emailDiffers }))}</span>` : ''}</td>
          <td class="small">${r.isAdmin ? `<span class="badge admin">${esc(t('roleAdmin'))}</span> ` : ''}${esc(roleTxt(r))}${r.groups ? `<span style="display:block">${r.groups.length ? r.groups.map((g) => `<span class="badge grp">${icon('users')}${esc(g)}${state.groups.some((x) => x.name.toLowerCase() === g.toLowerCase()) ? '' : ` · ${esc(t('newGroupMark'))}`}</span>`).join(' ') : `<span class="muted">${esc(t('noGroup'))}</span>`}</span>` : ''}</td>
          <td>${r.action === 'error' ? `<span class="badge late">${esc(r.problems.join(' · '))}</span>` : `<span class="badge${r.action === 'skip' ? ' off' : r.action === 'create' ? ' st-done' : ' st-in_progress'}">${esc(t(`imp_${r.action}`))}</span>`}${r.matched ? `<span class="small muted" style="display:block">${esc(t(r.matched === 'email' ? 'impMatchedEmail' : 'impMatchedName', { u: r.username }))}</span>` : ''}</td></tr>`).join('')}
        </tbody></table></div></div>`;
      f.elements.update.onchange = draw;
      const matchedN = rows.filter((r) => r.matched).length;
      if (matchedN && !f.elements.update.checked) box.querySelector('.stack-sm > p.small').insertAdjacentHTML('afterend', `<p class="small" style="color:var(--late,#c2410c)">${esc(t('impMatchedHint', { n: matchedN }))}</p>`);
      go.disabled = !rows.some((r) => r.action === 'create' || r.action === 'update');
    };
    f.elements.file.onchange = () => busy(go, async () => {
      const file = f.elements.file.files[0]; if (!file) return;
      await loadScript(EXCELJS);
      const wb = new window.ExcelJS.Workbook();
      try { await wb.xlsx.load(await file.arrayBuffer()); } catch { box.innerHTML = `<p class="err-box">${esc(t('sapBadFile'))}</p>`; return; }
      const existing = await q(sb.from('profiles').select('*'));
      parsed = parseUsers(wb, existing);
      if (!parsed || !parsed.rows.length) { box.innerHTML = `<p class="err-box">${esc(t('impNoRows'))}</p>`; go.disabled = true; parsed = null; return; }
      draw();
    }, t('sapReading'));
    f.onsubmit = (e) => {
      e.preventDefault();
      if (!parsed) return;
      const rows = plan().filter((r) => r.action === 'create' || r.action === 'update');
      const welcome = f.elements.welcome.checked;
      busy(go, async () => {
        const members = await q(sb.from('project_members').select('*'));
        const done = [], groupCache = new Map();
        for (const [i, r] of rows.entries()) {
          go.innerHTML = `${esc(t('impProgress', { n: i + 1, total: rows.length }))}`;
          try { done.push(await importOne(r, members, welcome, groupCache)); }
          catch (err) { done.push({ ...r, ok: false, error: errText(err) }); }
        }
        showResults(d, box, done);
        onDone?.();
      }, t('saving'));
    };
  }, 'xwide');
}

// Group names → ids; a name not found is created once (cache shared by the whole import).
async function groupIds(names, cache) {
  const ids = [];
  for (const n of names) {
    const key = n.toLowerCase();
    if (!cache.has(key)) {
      const found = state.groups.find((g) => g.name.toLowerCase() === key);
      if (found) cache.set(key, found.id);
      else { const { data, error } = await sb.from('user_groups').insert({ name: n, position: state.groups.length + cache.size }).select('*').single(); if (error) throw error; state.groups.push(data); cache.set(key, data.id); }
    }
    ids.push(cache.get(key));
  }
  return [...new Set(ids)];
}
async function importOne(r, members, welcome, groupCache = new Map()) {
  const rpc = async (fn, args) => { const { data, error } = await sb.rpc(fn, args); if (error) throw error; return data; };
  let uid, password = null, mailed = false;
  if (r.action === 'create') {
    password = tempPassword();
    uid = await rpc('admin_create_user', { p_username: r.username, p_full_name: r.full_name, p_password: password, p_role: r.isAdmin ? 'admin' : 'user', p_email: r.email, p_language: r.language });
    await rpc('admin_set_password', { p_user: uid, p_password: password }); // marks it temporary: changed at first sign-in
  } else {
    const u = r.existing; uid = u.id;
    const self = uid === state.profile.id;
    await rpc('admin_update_user', { p_user: uid, p_full_name: r.full_name || u.full_name, p_role: self ? 'admin' : (r.admin ? (r.isAdmin ? 'admin' : 'user') : u.role),
      p_active: u.active, p_email: r.email || u.email, p_language: r.language || u.language });
  }
  if (r.company || r.phone || r.action === 'create') await rpc('admin_set_contact', { p_user: uid, p_company: r.company || r.existing?.company || 'JESA', p_phone: r.phone || r.existing?.phone || '' });
  const set = Object.entries(r.roles).filter(([, role]) => role).map(([pid, role]) => ({ project_id: Number(pid), user_id: uid, role,
    can_see_kpis: role === 'manager' || Boolean(members.find((m) => m.user_id === uid && m.project_id === Number(pid))?.can_see_kpis) }));
  const drop = Object.entries(r.roles).filter(([, role]) => !role).map(([pid]) => Number(pid)).filter((pid) => members.some((m) => m.user_id === uid && m.project_id === pid));
  if (set.length) { const { error } = await sb.from('project_members').upsert(set, { onConflict: 'project_id,user_id' }); if (error) throw error; }
  if (drop.length) { const { error } = await sb.from('project_members').delete().eq('user_id', uid).in('project_id', drop); if (error) throw error; }
  if (r.groups) { // the Groups cell lists all the person's groups
    const want = await groupIds(r.groups, groupCache);
    const had = state.groupMembers.filter((m) => m.user_id === uid).map((m) => m.group_id);
    const add = want.filter((g) => !had.includes(g)).map((g) => ({ group_id: g, user_id: uid })), del = had.filter((g) => !want.includes(g));
    if (add.length) { const { error } = await sb.from('user_group_members').insert(add); if (error) throw error; }
    if (del.length) { const { error } = await sb.from('user_group_members').delete().eq('user_id', uid).in('group_id', del); if (error) throw error; }
    state.groupMembers = [...state.groupMembers.filter((m) => !(m.user_id === uid && del.includes(m.group_id))), ...add];
  }
  if (password && welcome && r.email) { await rpc('admin_send_login', { p_user: uid, p_password: password, p_kind: 'welcome' }); mailed = true; }
  return { ...r, ok: true, password, mailed };
}

function showResults(d, box, done) {
  const ok = done.filter((x) => x.ok), bad = done.filter((x) => !x.ok);
  const sheet = ok.filter((x) => x.password);
  box.innerHTML = `<div class="stack-sm">
    <div class="info">${icon('done')}<p class="small">${esc(t('impDone', { c: ok.filter((x) => x.action === 'create').length, u: ok.filter((x) => x.action === 'update').length, m: ok.filter((x) => x.mailed).length }))}</p></div>
    ${bad.length ? `<p class="err-box small">${bad.map((x) => `${esc(x.username)}: ${esc(x.error)}`).join('<br>')}</p>` : ''}
    ${sheet.length ? `<div class="card flat stack-sm"><p class="small"><b>${esc(t('impSheetTitle'))}</b> ${esc(t('impSheetHint'))}</p>
      <button class="btn primary" type="button" id="impSheet">${icon('download')}${esc(t('impSheetBtn', { n: sheet.length }))}</button></div>` : ''}</div>`;
  const foot = d.querySelector('.dialog-foot'); foot.innerHTML = `<button class="btn" type="button" data-close>${esc(t('close'))}</button>`;
  foot.querySelector('[data-close]').onclick = () => d.close();
  d.querySelector('#impSheet')?.addEventListener('click', (e) => busy(e.currentTarget, async () => {
    await loadScript(EXCELJS);
    const wb = new window.ExcelJS.Workbook(); const ws = wb.addWorksheet('Logins');
    ws.columns = [{ header: t('fullName'), key: 'n', width: 28 }, { header: t('username'), key: 'u', width: 22 }, { header: t('mailTempPassword'), key: 'p', width: 18 }, { header: t('email'), key: 'e', width: 30 }, { header: t('impMailed'), key: 'm', width: 12 }];
    styleHeader(ws, 5);
    sheet.forEach((x) => ws.addRow({ n: x.full_name, u: x.username, p: x.password, e: x.email, m: x.mailed ? t('yes') : t('no') }));
    ws.addRow([]); ws.addRow([t('impSheetFoot', { url: state.settings?.app_url || location.origin + location.pathname })]);
    saveBlob(new Blob([await wb.xlsx.writeBuffer()], { type: XLSX_TYPE }), `JPH_Meetings_logins_${fileStamp()}.xlsx`);
    toast(t('impSheetSaved'));
  }, t('preparing')));
}

// ───────── Welcome e-mails after review: people who have not signed in yet (temporary password unchanged) ─────────
// Each ticked person gets a new temporary password by e-mail (the one from the import is replaced).
export async function welcomeDialog(onDone) {
  const users = (await q(sb.from('profiles').select('*').eq('active', true).eq('must_change_password', true).order('full_name'))).filter((u) => u.id !== state.profile.id);
  const sent = await q(sb.from('email_requests').select('user_id, created_at').eq('kind', 'welcome'));
  const lastSent = (uid) => sent.filter((x) => x.user_id === uid).map((x) => x.created_at).sort().pop();
  openDialog(`<form method="dialog" novalidate class="stack">${dialogHead(t('welTitle'))}
    <div class="info">${icon('info')}<p class="small">${esc(t('welHelp'))}</p></div>
    ${users.length ? `<label class="check"><input type="checkbox" id="welAll"><span><b>${esc(t('welAll'))}</b></span></label>
    <div class="table-wrap" style="max-height:380px;overflow:auto"><table class="table"><thead><tr><th></th><th>${esc(t('fullName'))}</th><th>${esc(t('username'))}</th><th>${esc(t('email'))}</th><th>${esc(t('welLast'))}</th></tr></thead><tbody>
      ${users.map((u) => `<tr><td>${u.email ? `<input type="checkbox" name="wel" value="${u.id}" aria-label="${esc(u.full_name || u.username)}">` : ''}</td><td>${esc(u.full_name || '')}</td><td class="nowrap">${esc(u.username)}</td>
        <td class="small">${u.email ? esc(u.email) : `<span class="muted">${esc(t('impNoEmail'))}</span>`}</td><td class="small nowrap">${lastSent(u.id) ? esc(new Date(lastSent(u.id)).toLocaleDateString()) : '—'}</td></tr>`).join('')}
    </tbody></table></div>` : `<p class="muted">${esc(t('welNone'))}</p>`}
    <div class="dialog-foot"><button class="btn" type="button" data-close>${esc(t('cancel'))}</button><button class="btn primary" type="submit" disabled>${esc(t('welSend', { n: 0 }))}</button></div></form>`, (d) => {
    const f = d.querySelector('form'), go = f.querySelector('[type=submit]');
    const picked = () => [...f.querySelectorAll('[name=wel]:checked')].map((x) => x.value);
    const sync = () => { const n = picked().length; go.disabled = !n; go.textContent = t('welSend', { n }); };
    f.querySelectorAll('[name=wel]').forEach((c) => (c.onchange = sync));
    d.querySelector('#welAll')?.addEventListener('change', (e) => { f.querySelectorAll('[name=wel]').forEach((c) => { c.checked = e.target.checked; }); sync(); });
    f.onsubmit = (e) => {
      e.preventDefault();
      const ids = picked(); if (!ids.length) return;
      busy(go, async () => {
        let ok = 0; const bad = [];
        for (const uid of ids) {
          const pw = tempPassword();
          const a = await sb.rpc('admin_set_password', { p_user: uid, p_password: pw });
          const b = a.error ? a : await sb.rpc('admin_send_login', { p_user: uid, p_password: pw, p_kind: 'welcome' });
          if (b.error) bad.push(`${users.find((u) => u.id === uid)?.username}: ${errText(b.error)}`); else ok++;
        }
        d.close(); toast(t('welDone', { n: ok }) + (bad.length ? ` · ${bad.join(' · ')}` : ''), bad.length > 0); onDone?.();
      }, t('saving'));
    };
  }, 'wide');
}
