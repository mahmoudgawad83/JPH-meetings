// Action list (filters in the URL, export of exactly what is shown) and the action dialog.
import { t } from './i18n.js';
import {
  sb, state, icon, esc, today, toast, busy, q, validate, render, openDialog, dialogHead, confirmDialog,
  canManage, isAdmin, activeProjects, managedProjects, projectById, personName, projectMembers,
  fmtDate, fmtDateTime, statusBadge, prioBadge, typeBadge, statusLabel, prioLabel, STATUSES, PRIORITIES,
} from './core.js';
import { exportActions } from './exports.js';
import { live } from './core.js';

const OPEN = ['open', 'in_progress'];
const FILTER_KEYS = ['q', 'project', 'owner', 'status', 'priority', 'type', 'sap_state', 'overdue', 'due_from', 'due_to', 'closed_from', 'meeting'];

// Compact row used on the dashboard and in meeting pages.
export function actionRow(a, { showProject = true } = {}) {
  return `<button type="button" class="list-card action-card" data-action="${a.id}">
    <span class="grow"><span class="row wrap" style="gap:6px"><span class="ref">${esc(a.ref)}</span>${typeBadge(a)}${statusBadge(a)}</span>
      <span class="desc">${esc(a.description)}</span>
      <span class="small muted">${showProject && a.project_code ? `${esc(a.project_code)} · ` : ''}${esc(a.owner_name || personName(a.owner_id))} · ${esc(t('due'))} ${esc(fmtDate(a.due_date))}${a.equipment ? ` · ${esc(a.equipment)}` : ''}</span></span>
    ${prioBadge(a.priority)}</button>`;
}
// Clicking an action card anywhere opens the dialog.
export function bindActionCards(root, onSaved) {
  root.querySelectorAll('[data-action]').forEach((b) => (b.onclick = async () => {
    const a = await q(sb.from('actions_view').select('*').eq('id', b.dataset.action).single());
    actionDialog({ action: a, onSaved });
  }));
}

function readFilters(params) {
  const f = {};
  for (const k of FILTER_KEYS) { const v = params.get(k); if (v) f[k] = v; }
  return f;
}
function writeFilters(f) {
  const p = new URLSearchParams();
  for (const k of FILTER_KEYS) if (f[k]) p.set(k, f[k]);
  const qs = p.toString();
  history.replaceState(null, '', `#/actions${qs ? `?${qs}` : ''}`);
}
function buildQuery(f) {
  let x = sb.from('actions_view').select('*');
  if (f.project) x = x.eq('project_id', Number(f.project));
  if (f.owner) x = f.owner === 'none' ? x.is('owner_id', null) : x.eq('owner_id', f.owner === 'me' ? state.profile.id : f.owner);
  if (f.status) x = x.in('status', f.status.split(','));
  if (f.priority) x = x.in('priority', f.priority.split(','));
  if (f.type) x = x.eq('type', f.type);
  if (f.sap_state) x = x.eq('sap_state', f.sap_state);
  if (f.overdue) x = x.eq('overdue', true);
  if (f.due_from) x = x.gte('due_date', f.due_from);
  if (f.due_to) x = x.lte('due_date', f.due_to);
  if (f.closed_from) x = x.gte('closed_at', `${f.closed_from}T00:00:00`);
  if (f.meeting) x = x.eq('meeting_id', f.meeting);
  if (f.q) {
    const s = f.q.replace(/[%,()*]/g, ' ').trim();
    if (s) x = x.or(`description.ilike.*${s}*,ref.ilike.*${s}*,equipment.ilike.*${s}*,sap_number.ilike.*${s}*`);
  }
  return x.order('due_date', { ascending: true, nullsFirst: false }).order('number', { ascending: true }).limit(2000);
}
// Human-readable summary of the active filters (shown on screen and printed in exports).
export function describeFilters(f) {
  const parts = [];
  if (f.project) parts.push(`${t('project')}: ${projectById(Number(f.project))?.code || '?'}`);
  if (f.owner) parts.push(`${t('owner')}: ${f.owner === 'me' ? personName(state.profile.id) : f.owner === 'none' ? t('unassigned') : personName(f.owner)}`);
  if (f.status) parts.push(`${t('status')}: ${f.status.split(',').map(statusLabel).join(', ')}`);
  if (f.priority) parts.push(`${t('priority')}: ${f.priority.split(',').map(prioLabel).join(', ')}`);
  if (f.type) parts.push(`${t('type')}: ${f.type === 'sap' ? 'SAP' : t('typeInternal')}`);
  if (f.sap_state) parts.push(`SAP: ${t(`sap_${f.sap_state}`)}`);
  if (f.overdue) parts.push(t('overdue'));
  if (f.due_from || f.due_to) parts.push(`${t('due')}: ${f.due_from ? fmtDate(f.due_from) : '…'} → ${f.due_to ? fmtDate(f.due_to) : '…'}`);
  if (f.closed_from) parts.push(`${t('closedSince')} ${fmtDate(f.closed_from)}`);
  if (f.q) parts.push(`« ${f.q} »`);
  return parts;
}

export async function renderActions(params) {
  const f = readFilters(params);
  const projects = activeProjects();
  const owners = Object.values(state.people).filter((p) => p.active !== false).sort((a, b) => (a.full_name || '').localeCompare(b.full_name || ''));
  const canCreate = managedProjects().length > 0;
  const sel = (name, opts, cur) => `<select class="input" name="${name}">${opts.map(([v, l]) => `<option value="${esc(v)}" ${String(cur ?? '') === String(v) ? 'selected' : ''}>${esc(l)}</option>`).join('')}</select>`;
  const statusSet = new Set((f.status || '').split(',').filter(Boolean));
  render('actions', `<div class="page-head"><div><h1>${esc(t('actions'))}</h1><p class="muted" id="count">…</p></div>
      <div class="row wrap">
        <div style="position:relative"><button class="btn" type="button" id="exportBtn" aria-haspopup="true" aria-expanded="false">${icon('download')}${esc(t('export'))}</button>
          <div class="menu" id="exportMenu" hidden>${[['xlsx', 'Excel (.xlsx)'], ['csv', 'CSV'], ['pdf', 'PDF'], ['docx', 'Word (.docx)']].map(([k, l]) => `<button class="btn ghost" type="button" data-fmt="${k}">${icon('file')}${esc(l)}</button>`).join('')}</div></div>
        ${canCreate ? `<button class="btn primary" type="button" id="newAction">${icon('plus')}${esc(t('newAction'))}</button>` : ''}
      </div></div>
    <button class="btn phone-only-flex filter-toggle" type="button" id="toggleF" aria-expanded="false" aria-controls="filters">${icon('filter')}${esc(t('filtersOn'))}<span class="badge" id="fCount" hidden></span></button>
    <form class="filters card flat collapsed" id="filters" role="search">
      <label class="field f-search"><span class="lbl">${esc(t('search'))}</span><input class="input" type="search" name="q" value="${esc(f.q || '')}" placeholder="${esc(t('searchActions'))}"></label>
      ${projects.length > 1 ? `<label class="field"><span class="lbl">${esc(t('project'))}</span>${sel('project', [['', t('all')], ...projects.map((p) => [p.id, p.code])], f.project)}</label>` : ''}
      <label class="field"><span class="lbl">${esc(t('owner'))}</span>${sel('owner', [['', t('all')], ['me', t('me')], ['none', t('unassigned')], ...owners.map((p) => [p.id, p.full_name || p.username])], f.owner)}</label>
      <label class="field"><span class="lbl">${esc(t('priority'))}</span>${sel('priority', [['', t('all')], ...PRIORITIES.map((p) => [p, prioLabel(p)])], f.priority)}</label>
      <label class="field"><span class="lbl">${esc(t('type'))}</span>${sel('type', [['', t('all')], ['internal', t('typeInternal')], ['sap', 'SAP']], f.type)}</label>
      <label class="field"><span class="lbl">${esc(t('dueFrom'))}</span><input class="input" type="date" name="due_from" value="${esc(f.due_from || '')}"></label>
      <label class="field"><span class="lbl">${esc(t('dueTo'))}</span><input class="input" type="date" name="due_to" value="${esc(f.due_to || '')}"></label>
      <fieldset class="f-status"><legend>${esc(t('status'))}</legend><div class="chips">
        ${STATUSES.map((s) => `<button type="button" class="chip" data-status="${s}" aria-pressed="${statusSet.has(s)}">${esc(statusLabel(s))}</button>`).join('')}
        <button type="button" class="chip late-chip" data-overdue aria-pressed="${Boolean(f.overdue)}">${icon('late')}${esc(t('overdue'))}</button></div></fieldset>
      <div class="f-clear"><button class="btn ghost" type="button" id="clearF">${esc(t('clearFilters'))}</button></div>
    </form>
    <p class="small muted" id="activeF" style="margin:var(--s3) 0"></p>
    <div id="list"><p class="muted">…</p></div>`);

  const form = document.getElementById('filters');
  let rows = [];
  const load = async () => {
    writeFilters(f);
    const desc = describeFilters(f);
    document.getElementById('activeF').textContent = desc.length ? `${t('filtersOn')}: ${desc.join(' · ')}` : '';
    const fc = document.getElementById('fCount'); fc.hidden = !desc.length; fc.textContent = desc.length;
    const list = document.getElementById('list');
    try { rows = await q(buildQuery(f)); }
    catch (e) { list.innerHTML = `<div class="card empty">${esc(String(e.message || e))}</div>`; return; }
    document.getElementById('count').textContent = t('nActions', { n: rows.length });
    list.innerHTML = rows.length ? table(rows, projects.length > 1) : `<div class="card empty">${icon('actions')}<p>${esc(t('noActionsMatch'))}</p></div>`;
    bindActionCards(list, load);
  };
  let timer;
  form.addEventListener('input', (e) => {
    const el = e.target; if (!el.name) return;
    f[el.name] = el.value || undefined; if (!el.value) delete f[el.name];
    clearTimeout(timer); timer = setTimeout(load, el.name === 'q' ? 300 : 0);
  });
  form.onsubmit = (e) => e.preventDefault();
  const tf = document.getElementById('toggleF');
  tf.onclick = () => { const open = form.classList.toggle('collapsed') === false; tf.setAttribute('aria-expanded', String(open)); };
  form.querySelectorAll('[data-status]').forEach((b) => (b.onclick = () => {
    const on = b.getAttribute('aria-pressed') !== 'true'; b.setAttribute('aria-pressed', String(on));
    const set = new Set((f.status || '').split(',').filter(Boolean)); on ? set.add(b.dataset.status) : set.delete(b.dataset.status);
    if (set.size) f.status = STATUSES.filter((s) => set.has(s)).join(','); else delete f.status;
    load();
  }));
  form.querySelector('[data-overdue]').onclick = (e) => {
    const on = e.currentTarget.getAttribute('aria-pressed') !== 'true'; e.currentTarget.setAttribute('aria-pressed', String(on));
    if (on) f.overdue = '1'; else delete f.overdue; load();
  };
  document.getElementById('clearF').onclick = () => { history.replaceState(null, '', '#/actions'); renderActions(new URLSearchParams()); };
  document.getElementById('newAction')?.addEventListener('click', () => actionDialog({ projectId: f.project ? Number(f.project) : undefined, onSaved: load }));
  const eb = document.getElementById('exportBtn'), em = document.getElementById('exportMenu');
  eb.onclick = (e) => { e.stopPropagation(); em.hidden = !em.hidden; eb.setAttribute('aria-expanded', String(!em.hidden)); if (!em.hidden) document.addEventListener('click', () => { em.hidden = true; eb.setAttribute('aria-expanded', 'false'); }, { once: true }); };
  em.querySelectorAll('[data-fmt]').forEach((b) => (b.onclick = () => {
    em.hidden = true;
    if (!rows.length) return toast(t('noActionsMatch'), true);
    busy(eb, async () => { await exportActions(rows, b.dataset.fmt, describeFilters(f)); toast(t('exported', { n: rows.length })); }, t('preparing'));
  }));
  live(['actions', 'action_updates'], load);
  await load();
}

function table(rows, showProject) {
  const tr = (a) => `<tr data-action="${a.id}" tabindex="0">
    <td class="num nowrap"><strong>${esc(a.ref)}</strong></td>
    <td><span class="desc">${esc(a.description)}</span>${a.equipment || a.type === 'sap' ? `<span class="row wrap small muted" style="gap:6px;margin-top:2px">${typeBadge(a)}${a.equipment ? esc(a.equipment) : ''}</span>` : ''}</td>
    ${showProject ? `<td class="nowrap">${esc(a.project_code)}</td>` : ''}
    <td>${esc(a.owner_name || '—')}</td>
    <td class="num nowrap">${esc(fmtDate(a.due_date))}</td>
    <td>${prioBadge(a.priority)}</td>
    <td>${statusBadge(a)}</td></tr>`;
  return `<div class="table-wrap desk-only"><table class="table actions-table"><thead><tr>
      <th>${esc(t('ref'))}</th><th>${esc(t('description'))}</th>${showProject ? `<th>${esc(t('project'))}</th>` : ''}<th>${esc(t('owner'))}</th><th>${esc(t('due'))}</th><th>${esc(t('priority'))}</th><th>${esc(t('status'))}</th>
    </tr></thead><tbody>${rows.map(tr).join('')}</tbody></table></div>
    <div class="stack-sm phone-only">${rows.map((a) => actionRow(a, { showProject })).join('')}</div>`;
}

// ───────── Action dialog: create, edit, update status, history ─────────
// opts: { action?, projectId?, meetingId?, agendaItemId?, onSaved? }
export async function actionDialog(opts = {}) {
  const a = opts.action || null;
  const projects = a ? [projectById(a.project_id)].filter(Boolean) : managedProjects();
  if (!a && !projects.length) return toast(t('NOT_ALLOWED'), true);
  let projectId = a?.project_id || opts.projectId || (projects.length === 1 ? projects[0].id : projects[0]?.id);
  if (!a && !projects.some((p) => p.id === projectId)) projectId = projects[0].id;
  const manage = canManage(projectId);
  const isOwner = a && a.owner_id === state.profile.id;
  const editable = !a || manage;
  const members = await projectMembers(projectId);
  const history = a ? await q(sb.from('action_updates_view').select('*').eq('action_id', a.id).order('created_at', { ascending: false })) : [];

  const ownerOpts = (pid, cur) => [['', t('unassigned')], ...members.map((m) => [m.id, m.full_name || m.username])]
    .map(([v, l]) => `<option value="${esc(v)}" ${String(cur || '') === String(v) ? 'selected' : ''}>${esc(l)}</option>`).join('');
  const opt = (list, cur, lbl) => list.map((v) => `<option value="${v}" ${v === cur ? 'selected' : ''}>${esc(lbl(v))}</option>`).join('');
  const pre = opts.prefill || {}; // e.g. a follow-on action from a reviewed one
  const sapOn = (a?.type || pre.type || 'internal') === 'sap';

  const details = editable ? `
    ${!a && projects.length > 1 ? `<label class="field"><span class="lbl">${esc(t('project'))}</span><select class="input" name="project_id">${projects.map((p) => `<option value="${p.id}" ${p.id === projectId ? 'selected' : ''}>${esc(p.code)} · ${esc(p.name)}</option>`).join('')}</select></label>` : ''}
    <label class="field"><span class="lbl">${esc(t('description'))}</span><textarea class="input" name="description" rows="3">${esc(a?.description || pre.description || '')}</textarea></label>
    <div class="form-grid three">
      <label class="field"><span class="lbl">${esc(t('owner'))}</span><select class="input" name="owner_id">${ownerOpts(projectId, a?.owner_id || pre.owner_id)}</select></label>
      <label class="field"><span class="lbl">${esc(t('due'))}</span><input class="input" type="date" name="due_date" value="${esc(a?.due_date || '')}"></label>
      <label class="field"><span class="lbl">${esc(t('priority'))}</span><select class="input" name="priority">${opt(PRIORITIES, a?.priority || pre.priority || 'medium', prioLabel)}</select></label>
    </div>
    <label class="field"><span class="lbl">${esc(t('ownerText'))} <span class="opt">(${esc(t('optional'))})</span></span><input class="input" name="owner_text" value="${esc(a?.owner_text || pre.owner_text || '')}" placeholder="${esc(t('ownerTextPh'))}"><span class="hint">${esc(t('ownerTextHint'))}</span></label>
    <div class="form-grid two">
      <label class="field"><span class="lbl">${esc(t('equipment'))} <span class="opt">(${esc(t('optional'))})</span></span><input class="input" name="equipment" value="${esc(a?.equipment || pre.equipment || '')}" placeholder="${esc(t('equipmentHint'))}"></label>
      <fieldset><legend>${esc(t('type'))}</legend><div class="seg" role="radiogroup">
        <label><input type="radio" name="type" value="internal" ${!sapOn ? 'checked' : ''}><span>${esc(t('typeInternal'))}</span></label>
        <label><input type="radio" name="type" value="sap" ${sapOn ? 'checked' : ''}><span>${icon('sap')}SAP</span></label></div></fieldset>
    </div>
    <fieldset class="sap-box" ${sapOn ? '' : 'hidden'}><legend>${icon('sap')} ${esc(t('sapDetails'))}</legend>
      <div class="form-grid three">
        <label class="field"><span class="lbl">${esc(t('sapObject'))}</span><select class="input" name="sap_object">${[['notification', t('sapNotification')], ['work_order', t('sapWorkOrder')]].map(([v, l]) => `<option value="${v}" ${(a?.sap_object || 'notification') === v ? 'selected' : ''}>${esc(l)}</option>`).join('')}</select></label>
        <label class="field"><span class="lbl">${esc(t('sapNotifType'))}</span><input class="input" name="sap_notif_type" value="${esc(a?.sap_notif_type || '')}" placeholder="M1, M2…" maxlength="4"></label>
        <label class="field"><span class="lbl">${esc(t('sapPriority'))}</span><input class="input" name="sap_priority" value="${esc(a?.sap_priority || '')}" maxlength="4"></label>
      </div>
      <label class="field"><span class="lbl">${esc(t('sapShortText'))} <span class="opt" id="stCount"></span></span><input class="input" name="sap_short_text" maxlength="40" value="${esc(a?.sap_short_text || '')}"></label>
      <label class="field"><span class="lbl">${esc(t('sapLongText'))} <span class="opt">(${esc(t('optional'))})</span></span><textarea class="input" name="sap_long_text" rows="2" style="min-height:64px">${esc(a?.sap_long_text || '')}</textarea></label>
      ${a ? `<div class="form-grid two">
        <label class="field"><span class="lbl">${esc(t('sapState'))}</span><select class="input" name="sap_state">${['pending', 'exported', 'created', 'rejected'].map((s) => `<option value="${s}" ${a.sap_state === s ? 'selected' : ''}>${esc(t(`sap_${s}`))}</option>`).join('')}</select></label>
        <label class="field"><span class="lbl">${esc(t('sapNumber'))}</span><input class="input num" name="sap_number" value="${esc(a.sap_number || '')}" inputmode="numeric"></label></div>` : ''}
    </fieldset>` : `
    <div class="readonly stack-sm">
      <p class="desc-lg">${esc(a.description)}</p>
      <dl class="facts"><div><dt>${esc(t('owner'))}</dt><dd>${esc(a.owner_name || '—')}</dd></div><div><dt>${esc(t('due'))}</dt><dd>${esc(fmtDate(a.due_date))}</dd></div>
        <div><dt>${esc(t('priority'))}</dt><dd>${prioBadge(a.priority)}</dd></div>${a.equipment ? `<div><dt>${esc(t('equipment'))}</dt><dd>${esc(a.equipment)}</dd></div>` : ''}
        ${a.type === 'sap' ? `<div><dt>SAP</dt><dd>${esc(t(`sap_${a.sap_state}`))}${a.sap_number ? ` · ${esc(a.sap_number)}` : ''}</dd></div>` : ''}</dl>
    </div>`;

  const statusPart = a && (manage || isOwner) ? `
    <fieldset class="status-box"><legend>${esc(t('statusUpdate'))}</legend>
      <div class="seg status-seg" role="radiogroup">${STATUSES.map((s) => `<label><input type="radio" name="status" value="${s}" ${a.status === s ? 'checked' : ''}><span>${esc(statusLabel(s))}</span></label>`).join('')}</div>
      <label class="field" style="margin-top:var(--s3)"><span class="lbl">${esc(t('comment'))} <span class="opt">(${esc(t('optional'))})</span></span><textarea class="input" name="comment" rows="2" style="min-height:64px"></textarea></label>
    </fieldset>` : '';

  const historyPart = a ? `<details class="history" ${history.length && !editable ? 'open' : ''}><summary>${icon('history')}${esc(t('history'))} (${history.length})</summary>
    <ol class="timeline">${history.map((h) => `<li><span class="small muted">${esc(fmtDateTime(h.created_at))} · ${esc(h.user_name || '—')}</span>
      <span>${h.new_status && h.new_status !== h.old_status ? `${esc(statusLabel(h.old_status))} → <strong>${esc(statusLabel(h.new_status))}</strong>` : ''}
      ${h.new_due !== h.old_due && (h.new_due || h.old_due) ? `${h.new_status !== h.old_status ? ' · ' : ''}${esc(t('due'))} ${esc(fmtDate(h.old_due))} → <strong>${esc(fmtDate(h.new_due))}</strong>` : ''}
      ${!h.new_status && !h.comment ? esc(t('reviewedNoChange')) : ''}</span>${h.comment ? `<span class="comment">${icon('comment')}${esc(h.comment)}</span>` : ''}</li>`).join('') || `<li class="muted">—</li>`}</ol></details>` : '';

  const title = a ? a.ref : t('newAction');
  const sub = a ? `${esc(projectById(a.project_id)?.code || '')}${a.meeting_title ? ` · ${esc(t('raisedIn'))} ${esc(a.meeting_title)} (${esc(fmtDate(a.meeting_date))})` : ''}` : '';
  const canSave = editable || isOwner;
  openDialog(`<form method="dialog" novalidate class="stack">${dialogHead(title, sub)}
    ${a ? `<div class="row wrap">${statusBadge(a)}${typeBadge(a)}</div>` : ''}
    ${details}${statusPart}${historyPart}
    <div class="dialog-foot">
      ${a && isAdmin() ? `<button class="btn danger" type="button" data-act="delete" style="margin-inline-end:auto">${icon('trash')}${esc(t('delete'))}</button>` : ''}
      <button class="btn" type="button" data-close>${esc(canSave ? t('cancel') : t('close'))}</button>
      ${canSave ? `<button class="btn primary" type="submit">${esc(a ? t('save') : t('createAction'))}</button>` : ''}
    </div></form>`, (d) => {
    const f = d.querySelector('form'), el = f.elements;
    const sapBox = d.querySelector('.sap-box');
    if (!a && el.description) setTimeout(() => { el.description.focus(); el.description.setSelectionRange(el.description.value.length, el.description.value.length); }, 30);
    d.querySelectorAll('[name=type]').forEach((r) => (r.onchange = () => { sapBox.hidden = el.type.value !== 'sap'; if (el.type.value === 'sap' && !el.sap_short_text.value) el.sap_short_text.value = el.description.value.slice(0, 40); count(); }));
    const stc = d.querySelector('#stCount');
    const count = () => { if (stc && el.sap_short_text) stc.textContent = `(${el.sap_short_text.value.length}/40)`; };
    el.sap_short_text?.addEventListener('input', count); count();
    if (el.project_id) el.project_id.onchange = async () => {
      projectId = Number(el.project_id.value);
      const ms = await projectMembers(projectId); members.splice(0, members.length, ...ms);
      el.owner_id.innerHTML = ownerOpts(projectId, '');
    };
    d.querySelector('[data-act=delete]')?.addEventListener('click', async () => {
      if (!(await confirmDialog(t('confirmDeleteAction', { r: a.ref }), t('delete'), true))) return;
      const { error } = await sb.from('actions').delete().eq('id', a.id);
      if (error) return toast(t('error', { m: error.message }), true);
      d.close(); toast(t('deleted')); opts.onSaved?.();
    });
    f.onsubmit = (e) => {
      e.preventDefault();
      if (editable && el.type?.value === 'sap' && !el.sap_short_text.value.trim()) el.sap_short_text.value = el.description.value.trim().slice(0, 40);
      if (editable && !validate(f, {
        description: (v) => (v ? '' : t('required')),
        sap_short_text: (v) => (el.type?.value === 'sap' && !v ? t('required') : ''),
      })) return;
      busy(f.querySelector('[type=submit]'), async () => {
        let saved = a;
        if (editable) {
          const row = {
            description: el.description.value.trim(), owner_id: el.owner_id.value || null, owner_text: el.owner_text.value.trim(), priority: el.priority.value,
            equipment: el.equipment.value.trim(), type: el.type.value,
            sap_object: el.type.value === 'sap' ? el.sap_object.value : null,
            sap_notif_type: el.sap_notif_type.value.trim().toUpperCase(), sap_priority: el.sap_priority.value.trim(),
            sap_short_text: el.sap_short_text.value.trim().slice(0, 40), sap_long_text: el.sap_long_text.value.trim(),
          };
          if (a && el.sap_state) Object.assign(row, { sap_state: el.type.value === 'sap' ? el.sap_state.value : null, sap_number: el.sap_number.value.trim() });
          if (!a) {
            Object.assign(row, { project_id: projectId, due_date: el.due_date.value || null, meeting_id: opts.meetingId || null, agenda_item_id: opts.agendaItemId || null });
            saved = await q(sb.from('actions').insert(row).select('id, ref').single());
          } else {
            await q(sb.from('actions').update(row).eq('id', a.id).select('id'));
          }
        }
        if (a && el.status) {
          const due = editable ? el.due_date.value || null : a.due_date;
          const comment = el.comment.value.trim();
          if (el.status.value !== a.status || due !== a.due_date || comment) {
            const { error } = await sb.rpc('update_action_status', { p_action: a.id, p_status: el.status.value, p_due: due, p_comment: comment, p_meeting: opts.meetingId || null });
            if (error) throw error;
          }
        }
        d.close(); toast(a ? t('saved') : t('actionCreated', { r: saved.ref })); opts.onSaved?.(saved);
      });
    };
  }, 'wide');
}
