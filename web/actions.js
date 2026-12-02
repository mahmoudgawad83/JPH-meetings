// Action list (filters in the URL, export of exactly what is shown) and the action dialog.
import { t } from './i18n.js';
import {
  sb, state, icon, esc, today, pickerSearch, personChecks, bindPickers, toast, busy, q, validate, render, openDialog, dialogHead, confirmDialog,
  canManage, isAdmin, activeProjects, managedProjects, projectById, personName, projectMembers,
  fmtDate, fmtDateTime, statusBadge, prioBadge, typeBadge, statusLabel, prioLabel, STATUSES, PRIORITIES, addDays, daysLate, errText,
  levelHtml, globalProject, isGlobal, blocsOf, blocChecks, readBlocs, blocName, seriesFor, seriesName, seriesLabel,
} from './core.js';
import { exportActions } from './exports.js';
import { importActionsDialog } from './actions-import.js';
import { live } from './core.js';

const OPEN = ['open', 'in_progress', 'waiting'];
const FILTER_KEYS = ['q', 'project', 'series', 'level', 'owner', 'status', 'priority', 'overdue', 'due_from', 'due_to', 'closed_from', 'meeting', 'view', 'group'];
const GROUPS = ['series', 'project', 'owner', 'none'];

// Compact row used on the dashboard and in meeting pages.
export function actionRow(a, { showProject = true } = {}) {
  return `<button type="button" class="list-card action-card" data-action="${a.id}">
    <span class="grow"><span class="row wrap" style="gap:6px"><span class="ref">${esc(a.ref)}</span>${statusBadge(a)}</span>
      <span class="desc">${esc(a.description)}</span>
      <span class="small muted">${a.series_name ? `<span class="series-tag">${icon('series')}${esc(a.series_name)}</span> · ` : ''}${levelHtml(a, { showProject }) ? `${levelHtml(a, { showProject })} · ` : ''}${esc(a.owner_name || personName(a.owner_id))} · ${esc(t('due'))} ${esc(fmtDate(a.due_date))}${a.equipment ? ` · ${esc(a.equipment)}` : ''}</span></span>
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
  // A project shows its own actions plus the JPH-level ones (which concern every project).
  const G = globalProject()?.id;
  if (f.project) x = x.in('project_id', [Number(f.project), G].filter(Boolean));
  if (f.level) {
    const lv = f.level.split(','), ids = lv.filter((v) => /^\d+$/.test(v));
    const jph = lv.includes('jph');
    if (ids.length && jph) x = x.or(`bloc_ids.ov.{${ids.join(',')}},is_global.eq.true`);
    else if (ids.length) x = x.overlaps('bloc_ids', ids.map(Number));
    else if (jph) x = x.eq('is_global', true);
  }
  if (f.series) x = f.series === 'none' ? x.is('series_id', null) : x.eq('series_id', Number(f.series));
  if (f.owner) x = f.owner === 'none' ? x.is('owner_id', null) : x.eq('owner_id', f.owner === 'me' ? state.profile.id : f.owner);
  if (f.status) x = x.in('status', f.status.split(','));
  if (f.priority) x = x.in('priority', f.priority.split(','));
  if (f.overdue) x = x.eq('overdue', true);
  if (f.due_from) x = x.gte('due_date', f.due_from);
  if (f.due_to) x = x.lte('due_date', f.due_to);
  if (f.closed_from) x = x.gte('closed_at', `${f.closed_from}T00:00:00`);
  if (f.meeting) x = x.eq('meeting_id', f.meeting);
  if (f.q) {
    const s = f.q.replace(/[%,()*]/g, ' ').trim();
    if (s) x = x.or(`description.ilike.*${s}*,ref.ilike.*${s}*,equipment.ilike.*${s}*`);
  }
  return x.order('due_date', { ascending: true, nullsFirst: false }).order('number', { ascending: true }).limit(2000);
}
// Human-readable summary of the active filters (shown on screen and printed in exports).
export function describeFilters(f) {
  const parts = [];
  if (f.project) parts.push(`${t('project')}: ${projectById(Number(f.project))?.code || '?'}`);
  if (f.series) parts.push(`${t('seriesOne')}: ${f.series === 'none' ? t('noSeriesAction') : seriesName(Number(f.series)) || '?'}`);
  if (f.level) parts.push(`${t('level')}: ${f.level.split(',').map((v) => (v === 'jph' ? t('jphLevel') : blocName(Number(v)))).join(', ')}`);
  if (f.owner) parts.push(`${t('owner')}: ${f.owner === 'me' ? personName(state.profile.id) : f.owner === 'none' ? t('unassigned') : personName(f.owner)}`);
  if (f.status) parts.push(`${t('status')}: ${f.status.split(',').map(statusLabel).join(', ')}`);
  if (f.priority) parts.push(`${t('priority')}: ${f.priority.split(',').map(prioLabel).join(', ')}`);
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
  const view = ['board', 'due'].includes(f.view) ? f.view : 'list';
  render('actions', `<div class="page-head"><div><h1>${esc(t('actions'))}</h1><p class="muted" id="count">…</p></div>
      <div class="row wrap">
        <div class="seg view-seg" role="radiogroup" aria-label="${esc(t('viewLabel'))}">${[['list', 'actions', t('viewList')], ['board', 'board', t('viewBoard')], ['due', 'calendar', t('viewDue')]].map(([k, ic, l]) => `<label><input type="radio" name="view" value="${k}" ${view === k ? 'checked' : ''}><span>${icon(ic)}${esc(l)}</span></label>`).join('')}</div>
        <div style="position:relative"><button class="btn" type="button" id="exportBtn" aria-haspopup="true" aria-expanded="false">${icon('download')}${esc(t('export'))}</button>
          <div class="menu" id="exportMenu" hidden>${[['xlsx', 'Excel (.xlsx)'], ['csv', 'CSV'], ['pdf', 'PDF'], ['docx', 'Word (.docx)']].map(([k, l]) => `<button class="btn ghost" type="button" data-fmt="${k}">${icon('file')}${esc(l)}</button>`).join('')}</div></div>
        ${canCreate ? `<button class="btn" type="button" id="importActions">${icon('file')}${esc(t('actImpTitle'))}</button>` : ''}
        ${canCreate ? `<button class="btn primary" type="button" id="newAction">${icon('plus')}${esc(t('newAction'))}</button>` : ''}
      </div></div>
    <button class="btn phone-only-flex filter-toggle" type="button" id="toggleF" aria-expanded="false" aria-controls="filters">${icon('filter')}${esc(t('filtersOn'))}<span class="badge" id="fCount" hidden></span></button>
    <form class="filters card flat collapsed" id="filters" role="search">
      <label class="field f-search"><span class="lbl">${esc(t('search'))}</span><input class="input" type="search" name="q" value="${esc(f.q || '')}" placeholder="${esc(t('searchActions'))}"></label>
      ${projects.length > 1 ? `<label class="field"><span class="lbl">${esc(t('project'))}</span>${sel('project', [['', t('all')], ...projects.map((p) => [p.id, p.code]), ...(globalProject() ? [[globalProject().id, t('jphLevel')]] : [])], f.project)}</label>` : ''}
      <label class="field"><span class="lbl">${esc(t('seriesOne'))}</span>${sel('series', [['', t('all')], ['none', t('noSeriesAction')], ...state.series.filter((x) => !f.project || x.project_id === Number(f.project) || isGlobal(x.project_id)).slice().sort((a, b) => seriesLabel(a).localeCompare(seriesLabel(b))).map((x) => [x.id, seriesLabel(x)])], f.series)}</label>
      ${view === 'list' ? `<label class="field"><span class="lbl">${esc(t('groupList'))}</span>${sel('group', GROUPS.map((g) => [g === 'series' ? '' : g, t(`grp_${g}`)]), f.group || '')}</label>` : ''}
      ${levelChips(f, projects)}
      <label class="field"><span class="lbl">${esc(t('owner'))}</span>${sel('owner', [['', t('all')], ['me', t('me')], ['none', t('unassigned')], ...owners.map((p) => [p.id, p.full_name || p.username])], f.owner)}</label>
      <label class="field"><span class="lbl">${esc(t('priority'))}</span>${sel('priority', [['', t('all')], ...PRIORITIES.map((p) => [p, prioLabel(p)])], f.priority)}</label>
      <label class="field"><span class="lbl">${esc(t('dueFrom'))}</span><input class="input" type="date" name="due_from" value="${esc(f.due_from || '')}"></label>
      <label class="field"><span class="lbl">${esc(t('dueTo'))}</span><input class="input" type="date" name="due_to" value="${esc(f.due_to || '')}"></label>
      <fieldset class="f-status${view === 'list' ? '' : ' board-mode'}"><legend>${esc(t('status'))}</legend><div class="chips">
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
    try { rows = view === 'list' ? await q(buildQuery(f)) : await boardRows(f, view); }
    catch (e) { list.innerHTML = `<div class="card empty">${esc(String(e.message || e))}</div>`; return; }
    document.getElementById('count').textContent = t('nActions', { n: rows.length });
    if (view !== 'list') { list.innerHTML = board(rows, view, projects.length > 1); bindBoard(list, rows, view, load); return; }
    list.innerHTML = rows.length ? grouped(rows, projects.length > 1, f.group || 'series') : `<div class="card empty">${icon('actions')}<p>${esc(t('noActionsMatch'))}</p></div>`;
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
  document.querySelectorAll('[name=view]').forEach((r) => (r.onchange = () => { f.view = r.value === 'list' ? undefined : r.value; if (!f.view) delete f.view; writeFilters(f); renderActions(new URLSearchParams(location.hash.split('?')[1] || '')); }));
  form.querySelectorAll('[data-level]').forEach((b) => (b.onclick = () => {
    const on = b.getAttribute('aria-pressed') !== 'true'; b.setAttribute('aria-pressed', String(on));
    const set = new Set((f.level || '').split(',').filter(Boolean)); on ? set.add(b.dataset.level) : set.delete(b.dataset.level);
    if (set.size) f.level = [...set].join(','); else delete f.level;
    load();
  }));
  // Changing the project redraws the bloc chips (blocs of that project).
  form.elements.project?.addEventListener('change', () => { delete f.level; writeFilters(f); renderActions(new URLSearchParams(location.hash.split('?')[1] || '')); });
  form.querySelector('[data-overdue]').onclick = (e) => {
    const on = e.currentTarget.getAttribute('aria-pressed') !== 'true'; e.currentTarget.setAttribute('aria-pressed', String(on));
    if (on) f.overdue = '1'; else delete f.overdue; load();
  };
  document.getElementById('clearF').onclick = () => { history.replaceState(null, '', '#/actions'); renderActions(new URLSearchParams()); };
  document.getElementById('importActions')?.addEventListener('click', () => importActionsDialog(load));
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

// Level filter: JPH level + the blocs of the chosen project (or of every project when there are several).
function levelChips(f, projects) {
  const set = new Set((f.level || '').split(',').filter(Boolean));
  const pids = f.project ? [Number(f.project)] : projects.map((p) => p.id);
  const blocs = pids.flatMap((pid) => blocsOf(pid).map((b) => ({ ...b, label: pids.length > 1 ? `${projectById(pid)?.code} · ${b.name}` : b.name })));
  if (blocs.length <= 1 && !globalProject()) return '';
  return `<fieldset class="f-level"><legend>${esc(t('level'))}</legend><div class="chips">
    ${globalProject() ? `<button type="button" class="chip" data-level="jph" aria-pressed="${set.has('jph')}">${esc(t('jphLevel'))}</button>` : ''}
    ${blocs.map((b) => `<button type="button" class="chip" data-level="${b.id}" aria-pressed="${set.has(String(b.id))}">${esc(b.label)}</button>`).join('')}</div></fieldset>`;
}

// List grouped into collapsible sections (series by default; project, owner or none).
function grouped(rows, showProject, by) {
  if (by === 'none') return table(rows, showProject);
  const keyOf = (a) => (by === 'series' ? a.series_id || 0 : by === 'project' ? a.project_id : a.owner_id || `t:${a.owner_name || ''}`);
  const nameOf = (a) => (by === 'series' ? a.series_name || t('noSeriesAction') : by === 'project' ? (a.is_global ? t('jphLevel') : `${a.project_code} · ${a.project_name}`) : a.owner_name || t('unassigned'));
  const groups = new Map();
  for (const a of rows) { const k = keyOf(a); if (!groups.has(k)) groups.set(k, { name: nameOf(a), rows: [] }); groups.get(k).rows.push(a); }
  const list = [...groups.entries()].sort(([ka, a], [kb, b]) => (ka === 0) - (kb === 0) || a.name.localeCompare(b.name));
  return list.map(([, g]) => {
    const open = g.rows.filter((a) => OPEN.includes(a.status)).length, late = g.rows.filter((a) => a.overdue).length;
    return `<details class="act-group" open><summary><span class="grow"><b>${esc(g.name)}</b></span><span class="small muted">${esc(t('nActions', { n: g.rows.length }))}</span>
      ${open ? `<span class="badge">${esc(t('nOpen', { n: open }))}</span>` : ''}${late ? `<span class="badge late">${icon('late')}${esc(t('nLate', { n: late }))}</span>` : ''}</summary>
      ${table(g.rows, showProject, by === 'series')}</details>`;
  }).join('');
}
function table(rows, showProject, hideSeries = false) {
  const tr = (a) => `<tr data-action="${a.id}" tabindex="0">
    <td class="num nowrap"><strong>${esc(a.ref)}</strong></td>
    <td><span class="desc">${esc(a.description)}</span>${a.equipment || (a.series_name && !hideSeries) ? `<span class="small muted" style="display:block;margin-top:2px">${[a.series_name && !hideSeries ? `${icon('series')}${esc(a.series_name)}` : '', esc(a.equipment || '')].filter(Boolean).join(' · ')}</span>` : ''}</td>
    <td class="small">${levelHtml(a, { showProject }) || '—'}</td>
    <td>${esc(a.owner_name || '—')}</td>
    <td class="num nowrap">${esc(fmtDate(a.due_date))}</td>
    <td>${prioBadge(a.priority)}</td>
    <td>${statusBadge(a)}</td></tr>`;
  return `<div class="table-wrap desk-only"><table class="table actions-table"><thead><tr>
      <th>${esc(t('ref'))}</th><th>${esc(t('description'))}</th><th>${esc(t('level'))}</th><th>${esc(t('owner'))}</th><th>${esc(t('due'))}</th><th>${esc(t('priority'))}</th><th>${esc(t('status'))}</th>
    </tr></thead><tbody>${rows.map(tr).join('')}</tbody></table></div>
    <div class="stack-sm phone-only">${rows.map((a) => actionRow(a, { showProject })).join('')}</div>`;
}

// ───────── Action dialog: create, edit, update status, history ─────────
// opts: { action?, projectId?, meetingId?, agendaItemId?, onSaved? }
export async function actionDialog(opts = {}) {
  const a = opts.action || null;
  // New actions: managed projects, plus the JPH level for whoever manages it (administrators).
  const G = globalProject();
  const projects = a ? [projectById(a.project_id)].filter(Boolean) : [...managedProjects(), ...(G && canManage(G.id) ? [G] : [])];
  // Raised in a meeting by one of its owners: the meeting's project even when they do not manage it.
  if (!a && opts.meetingId && opts.projectId && !projects.some((p) => p.id === opts.projectId) && projectById(opts.projectId)) projects.unshift(projectById(opts.projectId));
  if (!a && !projects.length) return toast(t('NOT_ALLOWED'), true);
  let projectId = a?.project_id || opts.projectId || (projects.length === 1 ? projects[0].id : projects[0]?.id);
  if (!a && !projects.some((p) => p.id === projectId)) projectId = projects[0].id;
  const manage = canManage(projectId);
  const isOwner = a && a.owner_id === state.profile.id;
  const editable = !a || manage;
  // JPH-level actions can go to anyone; project actions to the project's members.
  const ownersFor = async (pid) => (isGlobal(pid) ? Object.values(state.people).filter((p) => p.active !== false).map((p) => ({ ...p, id: p.id })).sort((x, y) => (x.full_name || '').localeCompare(y.full_name || '')) : projectMembers(pid));
  const members = [...await ownersFor(projectId)];
  const startBlocs = a ? a.bloc_ids || [] : (opts.blocIds?.length ? opts.blocIds.filter((id) => blocsOf(projectId).some((b) => b.id === id)) : []);
  const canRemind = a && a.status !== 'done' && a.status !== 'cancelled' && (manage || (await sb.rpc('can_remind_action', { p_action: a.id })).data === true);
  const history = a ? await q(sb.from('action_updates_view').select('*').eq('action_id', a.id).order('created_at', { ascending: false })) : [];

  // Guests of the meeting (no login) can own an action too: their name goes in owner_text.
  const meetingId = opts.meetingId || a?.meeting_id || null;
  const guests = meetingId ? await meetingGuests(meetingId) : [];
  const curGuest = !a?.owner_id && a?.owner_text ? guests.find((g) => guestLabel(g) === a.owner_text) : null;
  const ownerOpts = (pid, cur) => [['', t('unassigned')], ...members.map((m) => [m.id, m.full_name || m.username])]
    .map(([v, l]) => `<option value="${esc(v)}" ${String(cur || '') === String(v) ? 'selected' : ''}>${esc(l)}</option>`).join('')
    + (guests.length ? `<optgroup label="${esc(t('meetingGuests'))}">${guests.map((g) => `<option value="guest:${g.id}" ${cur === `guest:${g.id}` ? 'selected' : ''}>${esc(guestLabel(g))}</option>`).join('')}</optgroup>` : '');
  const opt = (list, cur, lbl) => list.map((v) => `<option value="${v}" ${v === cur ? 'selected' : ''}>${esc(lbl(v))}</option>`).join('');
  const pre = opts.prefill || {}; // e.g. a follow-on action from a reviewed one
  const seriesOpts = (pid, cur) => [['', t('noSeriesAction')], ...seriesFor(pid).map((x) => [x.id, isGlobal(x.project_id) && !isGlobal(pid) ? seriesLabel(x) : x.name]),
    ...(cur && !seriesFor(pid).some((x) => x.id === cur) ? [[cur, seriesName(cur) || '?']] : [])]
    .map(([v, l]) => `<option value="${esc(v)}" ${String(cur || '') === String(v) ? 'selected' : ''}>${esc(l)}</option>`).join('');

  const details = editable ? `
    ${!a && projects.length > 1 ? `<label class="field"><span class="lbl">${esc(t('project'))}</span><select class="input" name="project_id">${projects.map((p) => `<option value="${p.id}" ${p.id === projectId ? 'selected' : ''}>${p.is_global ? esc(t('jphLevelOption')) : `${esc(p.code)} · ${esc(p.name)}`}</option>`).join('')}</select></label>` : ''}
    <div id="blocBox">${isGlobal(projectId) ? `<p class="small muted">${levelHtml({ project_id: projectId })} ${esc(t('jphLevelHint'))}</p>` : blocChecks(projectId, startBlocs)}</div>
    <label class="field"><span class="lbl">${esc(t('seriesOne'))}</span><select class="input" name="series_id">${seriesOpts(projectId, a ? a.series_id : opts.seriesId)}</select><span class="hint">${esc(t('actionSeriesHint'))}</span></label>
    <label class="field"><span class="lbl">${esc(t('description'))}</span><textarea class="input" name="description" rows="3">${esc(a?.description || pre.description || '')}</textarea></label>
    <div class="form-grid three">
      <label class="field"><span class="lbl">${esc(t('owner'))}</span><select class="input" name="owner_id">${ownerOpts(projectId, a?.owner_id || (curGuest ? `guest:${curGuest.id}` : '') || pre.owner_id)}</select></label>
      <label class="field"><span class="lbl">${esc(t('due'))}</span><input class="input" type="date" name="due_date" value="${esc(a?.due_date || '')}"></label>
      <label class="field"><span class="lbl">${esc(t('priority'))}</span><select class="input" name="priority">${opt(PRIORITIES, a?.priority || pre.priority || 'medium', prioLabel)}</select></label>
    </div>
    <label class="field"><span class="lbl">${esc(t('ownerText'))} <span class="opt">(${esc(t('optional'))})</span></span><input class="input" name="owner_text" value="${esc(curGuest ? '' : a?.owner_text || pre.owner_text || '')}" placeholder="${esc(t('ownerTextPh'))}"><span class="hint">${esc(t('ownerTextHint'))}</span></label>
    <label class="field"><span class="lbl">${esc(t('equipment'))} <span class="opt">(${esc(t('optional'))})</span></span><input class="input" name="equipment" value="${esc(a?.equipment || pre.equipment || '')}" placeholder="${esc(t('equipmentHint'))}"></label>` : `
    <div class="readonly stack-sm">
      <p class="desc-lg">${esc(a.description)}</p>
      <dl class="facts"><div><dt>${esc(t('level'))}</dt><dd>${levelHtml(a)}</dd></div>${a.series_name ? `<div><dt>${esc(t('seriesOne'))}</dt><dd>${esc(a.series_name)}</dd></div>` : ''}<div><dt>${esc(t('owner'))}</dt><dd>${esc(a.owner_name || '—')}</dd></div><div><dt>${esc(t('due'))}</dt><dd>${esc(fmtDate(a.due_date))}</dd></div>
        <div><dt>${esc(t('priority'))}</dt><dd>${prioBadge(a.priority)}</dd></div>${a.equipment ? `<div><dt>${esc(t('equipment'))}</dt><dd>${esc(a.equipment)}</dd></div>` : ''}
</dl>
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
      ${!h.new_status && !h.comment ? esc(t('reviewedNoChange')) : ''}</span>${h.comment ? `<span class="comment">${icon(h.comment.startsWith('Reminder: ') ? 'mail' : 'comment')}${esc(h.comment.startsWith('Reminder: ') ? t('remindHistory', { n: h.comment.slice(10) }) : h.comment)}</span>` : ''}</li>`).join('') || `<li class="muted">—</li>`}</ol></details>` : '';

  const title = a ? a.ref : t('newAction');
  const sub = a ? `${esc(projectById(a.project_id)?.code || '')}${a.meeting_title ? ` · ${esc(t('raisedIn'))} ${esc(a.meeting_title)} (${esc(fmtDate(a.meeting_date))})` : ''}` : '';
  const canSave = editable || isOwner;
  openDialog(`<form method="dialog" novalidate class="stack">${dialogHead(title, sub)}
    ${a ? `<div class="row wrap">${statusBadge(a)}</div>` : ''}
    ${details}${statusPart}${historyPart}
    <div class="dialog-foot">
      ${a && isAdmin() ? `<button class="btn danger" type="button" data-act="delete" ${canRemind ? '' : 'style="margin-inline-end:auto"'}>${icon('trash')}${esc(t('delete'))}</button>` : ''}
      ${canRemind ? `<button class="btn" type="button" data-act="remind" style="margin-inline-end:auto">${icon('mail')}${esc(t('sendReminder'))}</button>` : ''}
      <button class="btn" type="button" data-close>${esc(canSave ? t('cancel') : t('close'))}</button>
      ${canSave ? `<button class="btn primary" type="submit">${esc(a ? t('save') : t('createAction'))}</button>` : ''}
    </div></form>`, (d) => {
    const f = d.querySelector('form'), el = f.elements;
    if (!a && el.description) setTimeout(() => { el.description.focus(); el.description.setSelectionRange(el.description.value.length, el.description.value.length); }, 30);
    if (el.project_id) el.project_id.onchange = async () => {
      projectId = Number(el.project_id.value);
      const ms = await ownersFor(projectId); members.splice(0, members.length, ...ms);
      el.owner_id.innerHTML = ownerOpts(projectId, '');
      if (el.series_id) el.series_id.innerHTML = seriesOpts(projectId, seriesFor(projectId).some((x) => x.id === Number(el.series_id.value)) ? Number(el.series_id.value) : null);
      d.querySelector('#blocBox').innerHTML = isGlobal(projectId) ? `<p class="small muted">${levelHtml({ project_id: projectId })} ${esc(t('jphLevelHint'))}</p>` : blocChecks(projectId, opts.blocIds || []);
    };
    d.querySelector('[data-act=remind]')?.addEventListener('click', () => reminderDialog(a, members, () => { d.close(); opts.onSaved?.(); }));
    d.querySelector('[data-act=delete]')?.addEventListener('click', async () => {
      if (!(await confirmDialog(t('confirmDeleteAction', { r: a.ref }), t('delete'), true))) return;
      const { error } = await sb.from('actions').delete().eq('id', a.id);
      if (error) return toast(t('error', { m: error.message }), true);
      d.close(); toast(t('deleted')); opts.onSaved?.();
    });
    f.onsubmit = (e) => {
      e.preventDefault();
      if (editable && !validate(f, {
        description: (v) => (v ? '' : t('required')),
      })) return;
      const blocIds = readBlocs(f);
      if (editable && !isGlobal(projectId) && !blocIds.length) { toast(t('BLOC_REQUIRED'), true); f.querySelector('[name=bloc]')?.focus(); return; }
      busy(f.querySelector('[type=submit]'), async () => {
        let saved = a;
        if (editable) {
          const row = {
            description: el.description.value.trim(), owner_id: el.owner_id.value.startsWith('guest:') ? null : el.owner_id.value || null,
            owner_text: el.owner_id.value.startsWith('guest:') ? guestLabel(guests.find((g) => `guest:${g.id}` === el.owner_id.value)) : el.owner_text.value.trim(), priority: el.priority.value,
            equipment: el.equipment.value.trim(), bloc_ids: isGlobal(projectId) ? [] : blocIds, series_id: el.series_id.value ? Number(el.series_id.value) : null,
          };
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

// Guests of a meeting (people without a login), and the owner text written for one.
const meetingGuests = async (meetingId) => (await sb.from('meeting_guests').select('id, name, company, email').eq('meeting_id', meetingId).order('created_at')).data || [];
const guestLabel = (g) => (g ? `${g.name}${g.company ? ` (${g.company})` : ''}` : '');

// "Send a reminder": e-mail the action to its owner and / or anyone picked (people with an account, or plain
// addresses for owners written as text), with an optional message. Sent by the e-mail job; noted in the history.
const EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
async function reminderDialog(a, members, onSent) {
  const guestMail = !a.owner_id && a.owner_text && a.meeting_id ? (await meetingGuests(a.meeting_id)).find((g) => guestLabel(g) === a.owner_text)?.email || '' : '';
  // Anyone with an account (project members and everyone else, e.g. a contractor's coordinator).
  const everyone = [...new Map([...members, ...Object.values(state.people)].map((p) => [p.id, { ...state.people[p.id], ...p }])).values()];
  const list = everyone.filter((p) => p.active !== false).map((p) => ({ ...p, full_name: `${p.full_name || p.username}${p.email ? '' : ` (${t('remindNoEmail')})`}` }));
  const pre = a.owner_id ? [a.owner_id] : [];
  openDialog(`<form method="dialog" novalidate class="stack">${dialogHead(t('remindTitle', { r: a.ref }), esc(a.description))}
    <fieldset><legend>${esc(t('remindTo'))}</legend>${pickerSearch('rto')}<div class="check-grid picker">${personChecks(list, 'rto', pre)}</div></fieldset>
    <label class="field"><span class="lbl">${esc(t('remindExtra'))} <span class="opt">(${esc(t('optional'))})</span></span><input class="input" name="extra" value="${esc(guestMail)}" placeholder="${esc(t('remindExtraPh'))}"><span class="hint">${esc(t('remindExtraHint'))}${a.owner_text ? ` ${esc(t('owner'))}: ${esc(a.owner_text)}` : ''}</span></label>
    <label class="field"><span class="lbl">${esc(t('remindMsg'))} <span class="opt">(${esc(t('optional'))})</span></span><textarea class="input" name="msg" rows="3" maxlength="1000" placeholder="${esc(t('remindMsgPh'))}"></textarea></label>
    <div class="dialog-foot"><button class="btn" type="button" data-close>${esc(t('cancel'))}</button><button class="btn primary" type="submit">${icon('mail')}${esc(t('remindSend'))}</button></div></form>`, (d) => {
    const f = d.querySelector('form');
    bindPickers(d);
    f.onsubmit = (e) => {
      e.preventDefault();
      const users = [...f.querySelectorAll('[name=rto]:checked')].map((c) => c.value);
      const emails = f.elements.extra.value.split(/[,;\s]+/).map((x) => x.trim()).filter(Boolean);
      const bad = emails.find((x) => !EMAIL_RE.test(x));
      if (bad) { toast(t('remindBadEmail', { e: bad }), true); f.elements.extra.focus(); return; }
      if (!users.length && !emails.length) return toast(t('NO_RECIPIENT'), true);
      busy(f.querySelector('[type=submit]'), async () => {
        const { error } = await sb.rpc('send_action_reminder', { p_action: a.id, p_users: users, p_emails: emails, p_message: f.elements.msg.value.trim() });
        if (error) return toast(errText(error), true);
        d.close(); toast(t('remindSent', { n: users.length + emails.length })); onSent?.();
      });
    };
  }, 'wide');
}

// ───────── Kanban board ─────────
// Status board: New (open, created in the last 7 days) · To do · In progress · Waiting · Done (last 14 days).
// Due board: Overdue · This week · Next week · Later · No date (open actions only).
const NEW_DAYS = 7, DONE_DAYS = 14;
async function boardRows(f, view) {
  const g = { ...f }; delete g.status; delete g.view;
  const open = await q(buildQuery({ ...g, status: OPEN.join(',') }));
  if (view === 'due') return open;
  const done = await q(buildQuery({ ...g, overdue: undefined, status: 'done', closed_from: addDays(today(), -DONE_DAYS) }));
  return [...open, ...(g.overdue ? [] : done)];
}
const endOfWeek = (iso) => { const d = new Date(`${iso}T12:00:00`); const wd = (d.getDay() + 6) % 7; return addDays(iso, 6 - wd); };
function columnsFor(rows, view) {
  const td = today();
  const sorter = (a, b) => (Number(b.overdue) - Number(a.overdue)) || (a.overdue && b.overdue ? daysLate(b.due_date) - daysLate(a.due_date) : 0)
    || String(a.due_date || '9999').localeCompare(String(b.due_date || '9999')) || a.number - b.number;
  let cols;
  if (view === 'due') {
    const eow = endOfWeek(td), eonw = addDays(eow, 7);
    cols = [
      { key: 'overdue', title: t('colOverdue'), tone: 'late', test: (a) => a.due_date && a.due_date < td },
      { key: 'week', title: t('colThisWeek'), tone: 'blue', test: (a) => a.due_date && a.due_date >= td && a.due_date <= eow },
      { key: 'next', title: t('colNextWeek'), tone: 'indigo', test: (a) => a.due_date && a.due_date > eow && a.due_date <= eonw },
      { key: 'later', title: t('colLater'), tone: 'slate', test: (a) => a.due_date && a.due_date > eonw },
      { key: 'nodate', title: t('colNoDate'), tone: 'slate', test: (a) => !a.due_date },
    ];
  } else {
    const recent = addDays(td, -NEW_DAYS);
    cols = [
      { key: 'new', title: t('colNew'), hint: t('colNewHint', { n: NEW_DAYS }), tone: 'blue', drop: 'open', test: (a) => a.status === 'open' && (a.created_at || '').slice(0, 10) >= recent },
      { key: 'todo', title: t('colTodo'), tone: 'slate', drop: 'open', test: (a) => a.status === 'open' && (a.created_at || '').slice(0, 10) < recent },
      { key: 'in_progress', title: t('st_in_progress'), tone: 'indigo', drop: 'in_progress', test: (a) => a.status === 'in_progress' },
      { key: 'waiting', title: t('colWaiting'), tone: 'violet', drop: 'waiting', test: (a) => a.status === 'waiting' },
      { key: 'done', title: t('colDone'), hint: t('colDoneHint', { n: DONE_DAYS }), tone: 'green', drop: 'done', test: (a) => a.status === 'done' },
    ];
  }
  return cols.map((c) => ({ ...c, items: rows.filter(c.test).sort(sorter) }));
}
function boardCard(a, showProject) {
  const mine = canManage(a.project_id) || a.owner_id === state.profile.id;
  const late = a.overdue;
  return `<article class="kb-card${late ? ' is-late' : ''}" data-action="${a.id}" ${mine && a.status !== 'cancelled' ? 'draggable="true"' : ''} tabindex="0" aria-label="${esc(`${a.ref} ${a.description}`)}">
    <div class="kb-top"><span class="ref">${esc(a.ref)}</span>${prioBadge(a.priority)}</div>
    <p class="kb-desc">${esc(a.description)}</p>
    ${a.equipment || a.series_name ? `<p class="kb-eq small muted">${[a.series_name ? `${icon('series')}${esc(a.series_name)}` : '', esc(a.equipment || '')].filter(Boolean).join(' · ')}</p>` : ''}
    <div class="kb-foot small"><span class="kb-owner">${esc(a.owner_name || t('unassigned'))}</span>
      <span class="kb-due${late ? ' late' : ''}">${late ? `${icon('late')}${esc(t('lateBy', { n: daysLate(a.due_date) }))}` : a.due_date ? `${icon('soon')}${esc(fmtDate(a.due_date))}` : ''}</span></div>
    <span class="kb-proj small muted">${levelHtml(a, { showProject })}</span>
  </article>`;
}
function board(rows, view, showProject) {
  const cols = columnsFor(rows, view);
  return `<p class="small muted kb-help">${esc(t(view === 'due' ? 'boardHelpDue' : 'boardHelp'))}</p>
  <div class="kb" role="list">${cols.map((c) => `<section class="kb-col tone-${c.tone}" data-col="${c.key}" ${c.drop ? `data-drop="${c.drop}"` : ''} role="listitem" aria-label="${esc(c.title)}">
    <header class="kb-head"><strong>${esc(c.title)}</strong><span class="kb-count num">${c.items.length}</span></header>
    ${c.hint ? `<p class="kb-hint small muted">${esc(c.hint)}</p>` : ''}
    <div class="kb-list">${c.items.map((a) => boardCard(a, showProject)).join('') || `<p class="kb-empty small muted">—</p>`}</div>
  </section>`).join('')}</div>`;
}
function bindBoard(root, rows, view, reload) {
  root.querySelectorAll('.kb-card').forEach((card) => {
    const open = () => { const a = rows.find((x) => x.id === card.dataset.action); if (a) actionDialog({ action: a, onSaved: reload }); };
    card.addEventListener('click', open);
    card.addEventListener('keydown', (e) => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); open(); } });
    card.addEventListener('dragstart', (e) => { e.dataTransfer.setData('text/plain', card.dataset.action); e.dataTransfer.effectAllowed = 'move'; card.classList.add('dragging'); root.classList.add('kb-dragging'); });
    card.addEventListener('dragend', () => { card.classList.remove('dragging'); root.classList.remove('kb-dragging'); root.querySelectorAll('.kb-col').forEach((c) => c.classList.remove('drop-on')); });
  });
  if (view === 'due') return;
  root.querySelectorAll('.kb-col[data-drop]').forEach((col) => {
    col.addEventListener('dragover', (e) => { e.preventDefault(); e.dataTransfer.dropEffect = 'move'; col.classList.add('drop-on'); });
    col.addEventListener('dragleave', (e) => { if (!col.contains(e.relatedTarget)) col.classList.remove('drop-on'); });
    col.addEventListener('drop', async (e) => {
      e.preventDefault(); col.classList.remove('drop-on');
      const a = rows.find((x) => x.id === e.dataTransfer.getData('text/plain'));
      const to = col.dataset.drop;
      if (!a || a.status === to) return;
      let comment = '';
      if (to === 'waiting') { comment = await reasonDialog(a); if (comment === null) return; }
      const { error } = await sb.rpc('update_action_status', { p_action: a.id, p_status: to, p_due: a.due_date, p_comment: comment, p_meeting: null });
      if (error) return toast(errText(error), true);
      toast(t('movedTo', { r: a.ref, s: statusLabel(to) }));
      reload();
    });
  });
}
// Moving to Waiting asks what the action is waiting for (kept in the history).
function reasonDialog(a) {
  return new Promise((resolve) => {
    let value = null;
    const d = openDialog(`<form method="dialog" class="stack" novalidate>${dialogHead(`${a.ref} · ${t('colWaiting')}`, esc(a.description))}
      <label class="field"><span class="lbl">${esc(t('waitingFor'))} <span class="opt">(${esc(t('optional'))})</span></span><input class="input" name="why" placeholder="${esc(t('waitingForPh'))}"></label>
      <div class="chips">${['waitSpare', 'waitShutdown', 'waitContractor', 'waitPermit'].map((k) => `<button type="button" class="chip" data-why="${esc(t(k))}">${esc(t(k))}</button>`).join('')}</div>
      <div class="dialog-foot"><button class="btn" type="button" data-close>${esc(t('cancel'))}</button><button class="btn primary" type="submit">${esc(t('move'))}</button></div></form>`, (dd) => {
      const f = dd.querySelector('form');
      dd.querySelectorAll('[data-why]').forEach((b) => (b.onclick = () => { f.elements.why.value = b.dataset.why; f.elements.why.focus(); }));
      f.onsubmit = () => { value = f.elements.why.value.trim(); };
      setTimeout(() => f.elements.why.focus(), 30);
    }, 'narrow');
    d.addEventListener('close', () => resolve(value));
  });
}
