// Meeting series, meetings list, meeting page and meeting mode (projector).
import { t, getLang, LANGS, LANG_NAMES, locale } from './i18n.js';
import {
  sb, state, $app, icon, esc, today, isoDate, pad, toast, busy, q, validate, render, openDialog, dialogHead, confirmDialog,
  canManage, isAdmin, activeProjects, managedProjects, meetingProjects, canCreateMeeting, isMeetingOwner, canNoteMeeting, projectLabel, jphBlocChecks, isGlobal, projectById, personName, projectMembers, EMAIL_RE,
  saveBlob, fmtDur, fmtDate, fmtDateLong, fmtTime, fmtDateTime, toLocalInput, statusBadge, prioBadge, typeBadge, statusLabel, daysLate, fail,
  blocsOf, blocChecks, readBlocs, blocNames, globalProject, levelHtml, groupChips, bindGroupChips, refreshSeries, pickerSearch, personChecks, bindPickers,
} from './core.js';
import { sapPanel } from './sap.js';
import { actionRow, actionDialog, bindActionCards } from './actions.js';
import { exportMinutes } from './exports.js';
import { kpiGrids, loadKpis, expandKpisForBlocs } from './kpis.js';
import { live, skeleton, tickOn, doneBurst, ringSvg, motionOk, monthlyLabel, nextMonthly, peopleTable, bindPeopleTable, clearMemberCache } from './core.js';
import { meetingIcs, meetingsIcs, seriesIcs } from './ics.js';
import { parseIcs, parseAddresses, matchPeople } from './outlook-import.js';
import { syncActionsDialog } from './minutes-sync.js';

const MTG_ICON = { planned: 'calendar', in_progress: 'play', closed: 'done' };
const mtgBadge = (m) => `<span class="badge mtg-${m.status}">${icon(MTG_ICON[m.status])}${esc(t(`mtg_${m.status}`))}</span>`;
const RECUR = ['daily', 'weekly', 'monthly', 'adhoc'];
// Blocs a meeting covers: the ones it was given, or every bloc of its project.
// JPH-level meetings: only the ticked blocs (none = JPH-level actions only).
export const meetingBlocs = (m) => (m.bloc_ids?.length || isGlobal(m.project_id) ? m.bloc_ids || [] : blocsOf(m.project_id).map((b) => b.id));
const blocLabel = (m) => (m.bloc_ids?.length && (isGlobal(m.project_id) || blocsOf(m.project_id, true).length > 1) ? blocNames(m.bloc_ids) : '');
// Bloc choice in the meeting / series dialogs; a JPH-level meeting needs none.
const blocBox = (pid, selected) => (isGlobal(pid) ? jphBlocChecks(selected) : blocChecks(pid, selected));
const blocsMissing = (pid, f) => !isGlobal(pid) && !readBlocs(f).length;
const projectsForList = () => [...activeProjects(), ...(globalProject() ? [globalProject()] : [])];
// KPIs a series / meeting shows: daily KPIs (kpi_ids null = all, also future ones) and the SAP figures.
async function kpiPicker(box, projectId, kpiIds, showSap) {
  if (!box) return;
  if (isGlobal(projectId)) { box.innerHTML = ''; return; }
  const kpis = await loadKpis(projectId);
  const sapLinked = blocsOf(projectId).some((b) => b.sap_entity);
  box.innerHTML = `<fieldset class="bloc-box"><legend>${esc(t('meetingKpis'))}</legend><p class="small muted" style="margin:0 0 6px">${esc(t('meetingKpisHint'))}</p>
    <div class="check-grid">${sapLinked ? `<label class="check small"><input type="checkbox" name="show_sap" ${showSap !== false ? 'checked' : ''}><span><strong>${esc(t('showSapFigures'))}</strong></span></label>` : ''}
    ${kpis.map((k) => `<label class="check small"><input type="checkbox" name="kpi_pick" value="${k.id}" ${!kpiIds || kpiIds.includes(k.id) ? 'checked' : ''}><span>${esc(k.name)}</span></label>`).join('')}</div>
    ${kpis.length ? '' : `<p class="small muted">${esc(t('noDailyKpis'))}</p>`}</fieldset>`;
}
function readKpiPick(box) {
  if (!box || !box.querySelector('fieldset')) return {};
  const all = [...box.querySelectorAll('[name=kpi_pick]')], on = all.filter((x) => x.checked).map((x) => x.value);
  const sap = box.querySelector('[name=show_sap]');
  return { kpi_ids: on.length === all.length ? null : on, show_sap: sap ? sap.checked : true };
}
// Letters-aware word match (\b does not treat é as a letter, so "Moment sécurité" was missed).
const isSafetyLine = (title) => /(^|[^\p{L}])(hse|safety|s[ée]curit[ée])(?![\p{L}])/iu.test(title || '');

// ───────── Meetings list ─────────
export async function renderMeetings(params) {
  const tab = ['past', 'calendar'].includes(params.get('tab')) ? params.get('tab') : 'upcoming';
  const projects = projectsForList();
  const pf = Number(params.get('project')) || null;
  const canCreate = meetingProjects().length > 0;
  render('meetings', `<div class="page-head"><div><h1>${esc(t('meetings'))}</h1></div>
      <div class="row wrap">
        <a class="btn" href="#/meetings/series">${icon('series')}${esc(t('series'))}</a>
        ${canCreate ? `<button class="btn primary" type="button" id="newMeeting">${icon('plus')}${esc(t('newMeeting'))}</button>` : ''}
      </div></div>
    <div class="row wrap" style="justify-content:space-between;align-items:flex-end;margin-bottom:var(--s4)">
      <nav class="tabs" style="margin:0;border:0">${['upcoming', 'past', 'calendar'].map((k) => `<a href="#/meetings?tab=${k}${pf ? `&project=${pf}` : ''}"${k === tab ? ' aria-current="page"' : ''}>${k === 'calendar' ? icon('calendar') : ''}${esc(t({ upcoming: 'upcomingTab', past: 'pastTab', calendar: 'calendarTab' }[k]))}</a>`).join('')}</nav>
      ${projects.length > 1 ? `<label class="field" style="min-width:200px"><span class="sr">${esc(t('project'))}</span><select class="input" id="mp"><option value="">${esc(t('allProjects'))}</option>${projects.map((p) => `<option value="${p.id}" ${p.id === pf ? 'selected' : ''}>${esc(projectLabel(p))}</option>`).join('')}</select></label>` : ''}
    </div>
    <div id="mlist" class="stack-sm">${skeleton(4)}</div>`);
  document.getElementById('mp')?.addEventListener('change', (e) => { location.hash = `#/meetings?tab=${tab}${e.target.value ? `&project=${e.target.value}` : ''}`; });
  document.getElementById('newMeeting')?.addEventListener('click', () => newMeetingDialog(pf));
  if (tab === 'calendar') return renderCalendar(params, pf);
  const since = new Date(); since.setHours(0, 0, 0, 0);
  let x = sb.from('meetings').select('*');
  if (pf) x = x.eq('project_id', pf);
  x = tab === 'upcoming'
    ? x.or(`status.eq.in_progress,and(status.eq.planned,starts_at.gte.${since.toISOString()})`).order('starts_at', { ascending: true }).limit(100)
    : x.or(`status.eq.closed,starts_at.lt.${since.toISOString()}`).neq('status', 'in_progress').order('starts_at', { ascending: false }).limit(100);
  live(['meetings'], () => renderMeetings(params));
  const rows = await q(x);
  const list = document.getElementById('mlist');
  if (!list) return; // the user already moved to another page
  if (!rows.length) { list.innerHTML = `<div class="card empty">${icon('calendar')}<p>${esc(t(tab === 'upcoming' ? 'noUpcoming' : 'noPast'))}</p>${canCreate && tab === 'upcoming' ? `<button class="btn primary" type="button" id="newMeeting2" style="margin-top:var(--s3)">${icon('plus')}${esc(t('newMeeting'))}</button>` : ''}</div>`; document.getElementById('newMeeting2')?.addEventListener('click', () => newMeetingDialog(pf)); return; }
  let lastDay = '';
  list.innerHTML = rows.map((m) => {
    const day = isoDate(new Date(m.starts_at));
    const headDay = day !== lastDay ? `<h2 class="day-head">${esc(fmtDateLong(m.starts_at))}</h2>` : ''; lastDay = day;
    return `${headDay}<a class="list-card" href="#/meeting/${m.id}">
      <span class="time-chip num">${esc(fmtTime(m.starts_at))}</span>
      <span class="grow"><strong>${esc(m.title)}</strong><span class="small muted" style="display:block">${esc(projectById(m.project_id)?.code || '')}${blocLabel(m) ? ` · ${esc(blocLabel(m))}` : ''}${m.location ? ` · ${esc(m.location)}` : ''} · ${esc(t('chair'))}: ${esc(personName(m.chair_id))}</span></span>
      ${mtgBadge(m)}</a>`;
  }).join('');
}

// ───────── Calendar: month grid (Monday first) + the chosen day's meetings ─────────
async function renderCalendar(params, pf) {
  const box = document.getElementById('mlist');
  const todayIso = today();
  const month = /^\d{4}-\d{2}$/.test(params.get('month') || '') ? params.get('month') : todayIso.slice(0, 7);
  const [y, mo] = month.split('-').map(Number);
  const first = new Date(y, mo - 1, 1);
  const start = new Date(first); start.setDate(1 - ((first.getDay() + 6) % 7)); // Monday on or before the 1st
  const days = Array.from({ length: 42 }, (_, i) => { const d = new Date(start); d.setDate(start.getDate() + i); return d; });
  const end = new Date(days[41]); end.setDate(end.getDate() + 1);
  let sel = params.get('day') || (todayIso.slice(0, 7) === month ? todayIso : isoDate(first));
  let x = sb.from('meetings').select('*').gte('starts_at', start.toISOString()).lt('starts_at', end.toISOString()).order('starts_at');
  if (pf) x = x.eq('project_id', pf);
  live(['meetings'], () => renderMeetings(params));
  const rows = await q(x);
  if (!document.getElementById('mlist')) return;
  const byDay = new Map();
  for (const m of rows) { const k = isoDate(new Date(m.starts_at)); if (!byDay.has(k)) byDay.set(k, []); byDay.get(k).push(m); }
  const shift = (n) => { const d = new Date(y, mo - 1 + n, 1); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}`; };
  const href = (o) => { const u = new URLSearchParams({ tab: 'calendar', month, ...(pf ? { project: pf } : {}), ...o }); return `#/meetings?${u}`; };
  const monthName = first.toLocaleDateString(getLang() === 'fr' ? 'fr-FR' : 'en-GB', { month: 'long', year: 'numeric' });
  const wd = Array.from({ length: 7 }, (_, i) => new Date(2026, 0, 5 + i).toLocaleDateString(getLang() === 'fr' ? 'fr-FR' : 'en-GB', { weekday: 'short' }));
  const chip = (m) => `<a class="cal-chip st-${m.status}" href="#/meeting/${m.id}" title="${esc(`${fmtTime(m.starts_at)} ${m.title}`)}"><b class="num">${esc(fmtTime(m.starts_at))}</b> ${esc(m.title)}</a>`;
  const dayList = () => {
    const list = byDay.get(sel) || [];
    return `<h2 class="day-head">${esc(fmtDateLong(`${sel}T12:00:00`))}</h2>${list.length ? list.map((m) => `<a class="list-card" href="#/meeting/${m.id}">
      <span class="time-chip num">${esc(fmtTime(m.starts_at))}</span>
      <span class="grow"><strong>${esc(m.title)}</strong><span class="small muted" style="display:block">${esc(projectById(m.project_id)?.code || '')}${blocLabel(m) ? ` · ${esc(blocLabel(m))}` : ''}${m.location ? ` · ${esc(m.location)}` : ''} · ${esc(t('chair'))}: ${esc(personName(m.chair_id))}</span></span>
      ${mtgBadge(m)}</a>`).join('') : `<div class="card flat empty small">${icon('calendar')}<p>${esc(t('calNoMeeting'))}</p></div>`}`;
  };
  box.innerHTML = `<div class="cal-head"><div class="row" style="gap:var(--s2)">
      <a class="btn icon-btn" href="${href({ month: shift(-1), day: '' })}" aria-label="${esc(t('previous'))}">${icon('back')}</a>
      <h2 class="cal-title">${esc(monthName.charAt(0).toUpperCase() + monthName.slice(1))}</h2>
      <a class="btn icon-btn cal-next" href="${href({ month: shift(1), day: '' })}" aria-label="${esc(t('next'))}">${icon('back')}</a></div>
      <div class="row" style="gap:var(--s2)"><button class="btn" type="button" id="calIcs" title="${esc(t('exportMyMeetingsHint'))}">${icon('download')}${esc(t('exportMyMeetings'))}</button>
      <a class="btn" href="${href({ month: todayIso.slice(0, 7), day: todayIso })}">${esc(t('today'))}</a></div></div>
    <div class="cal" role="grid" aria-label="${esc(monthName)}">
      ${wd.map((w) => `<div class="cal-wd" role="columnheader">${esc(w)}</div>`).join('')}
      ${days.map((d) => { const k = isoDate(d), list = byDay.get(k) || [];
        return `<div class="cal-day${d.getMonth() !== mo - 1 ? ' out' : ''}${k === todayIso ? ' today' : ''}${k === sel ? ' sel' : ''}" role="gridcell" data-day="${k}">
          <button type="button" class="cal-num" data-pick="${k}" aria-label="${esc(fmtDateLong(`${k}T12:00:00`))}${list.length ? ` · ${list.length}` : ''}">${d.getDate()}</button>
          <div class="cal-chips">${list.slice(0, 3).map(chip).join('')}${list.length > 3 ? `<button type="button" class="cal-more" data-pick="${k}">+${list.length - 3}</button>` : ''}</div>
          ${list.length ? `<span class="cal-dots" aria-hidden="true">${list.slice(0, 4).map((m) => `<i class="st-${m.status}"></i>`).join('')}</span>` : ''}</div>`; }).join('')}
    </div>
    <div class="cal-legend small muted"><span><i class="st-planned"></i>${esc(t('mtg_planned'))}</span><span><i class="st-in_progress"></i>${esc(t('mtg_in_progress'))}</span><span><i class="st-closed"></i>${esc(t('mtg_closed'))}</span></div>
    <div id="calDay" class="stack-sm" style="margin-top:var(--s4)">${dayList()}</div>`;
  // My upcoming meetings (next 60 days) in one .ics file, each as long as its planned agenda.
  box.querySelector('#calIcs').onclick = (e) => busy(e.currentTarget, async () => {
    const from = new Date(); from.setHours(0, 0, 0, 0); const to = new Date(from); to.setDate(to.getDate() + 60);
    let mq = sb.from('meetings').select('*').neq('status', 'closed').gte('starts_at', from.toISOString()).lt('starts_at', to.toISOString()).order('starts_at');
    if (pf) mq = mq.eq('project_id', pf);
    const list = await q(mq);
    if (!list.length) return toast(t('noUpcoming'), true);
    const items = await q(sb.from('agenda_items').select('meeting_id, duration_min').in('meeting_id', list.map((m) => m.id)));
    meetingsIcs(list, t('myMeetingsFile'), (m) => items.filter((i) => i.meeting_id === m.id).reduce((n, i) => n + (i.duration_min || 0), 0) || 60);
    toast(t('icsDone', { n: list.length }));
  }, t('preparing'));
  box.querySelectorAll('[data-pick]').forEach((b) => (b.onclick = () => {
    sel = b.dataset.pick;
    box.querySelectorAll('.cal-day.sel').forEach((c) => c.classList.remove('sel'));
    box.querySelector(`.cal-day[data-day="${sel}"]`)?.classList.add('sel');
    box.querySelector('#calDay').innerHTML = dayList();
    history.replaceState(null, '', href({ day: sel }));
  }));
}

// ───────── New meeting ─────────
const fmtSize = (n) => (n >= 1048576 ? `${(n / 1048576).toFixed(1)} MB` : `${Math.max(1, Math.round(n / 1024))} KB`);
// People invited to a meeting = its attendance rows (series' usual attendees at creation + people added), by name.
const invitees = (attendance) => [...new Set(attendance.map((a) => a.user_id))].sort((a, b) => (personName(a) || '').localeCompare(personName(b) || ''));
// "Add / remove people": pick from the project's members (everyone for JPH level); new people are marked present.
async function inviteDialog(m, current, onDone) {
  const members = await projectMembers(m.project_id);
  const list = [...new Map([...members.map((p) => [p.id, p]), ...current.filter((x) => !members.some((p) => p.id === x)).map((x) => [x, { id: x, full_name: personName(x) }])]).values()];
  const guests = await q(sb.from('meeting_guests').select('name, email').eq('meeting_id', m.id));
  openDialog(`<form method="dialog" novalidate class="stack">${dialogHead(t('invitePeople'), esc(m.title))}
    <p class="small muted" style="margin:0">${esc(t('invitePeopleHint'))}</p>
    <div class="import-box">
      <div class="row wrap" style="gap:8px"><input type="file" id="icsInput" accept=".ics,text/calendar" hidden>
        <button class="btn sm" type="button" id="icsBtn">${icon('calendar')}${esc(t('importOutlook'))}</button>
        <button class="btn ghost sm" type="button" id="pasteBtn">${icon('users')}${esc(t('pasteAttendees'))}</button></div>
      <div id="pasteBox" hidden class="stack-sm" style="margin-top:8px"><textarea class="input" id="pasteTxt" rows="3" placeholder="${esc(t('pasteAttendeesPh'))}"></textarea>
        <div><button class="btn sm" type="button" id="pasteUse">${esc(t('pasteUse'))}</button></div></div>
      <div id="impPeople"></div>
    </div>
    ${pickerSearch('inv')}${groupChips('inv')}<div class="check-grid picker">${personChecks(list, 'inv', current)}</div>
    <div class="dialog-foot"><button class="btn" type="button" data-close>${esc(t('cancel'))}</button><button class="btn primary" type="submit">${esc(t('save'))}</button></div></form>`, (d) => {
    const f = d.querySelector('form');
    bindGroupChips(d); bindPickers(d);
    // Outlook people: project accounts are ticked in the list below; everyone else is proposed as a guest.
    const inList = new Set(list.map((p) => p.id));
    const known = new Set(guests.map((g) => (g.email || g.name || '').toLowerCase()));
    let impList = [], newGuests = [];
    const take = (people) => {
      impList = [...impList, ...people];
      const rows = matchPeople(impList, Object.values(state.people));
      let ticked = 0;
      rows.filter((x) => x.user && inList.has(x.user.id)).forEach((x) => {
        const c = f.querySelector(`[name=inv][value="${x.user.id}"]`);
        if (c && !c.checked) { c.checked = true; c.dispatchEvent(new Event('change', { bubbles: true })); }
        if (c) { ticked += 1; c.closest('label')?.classList.add('imp-hit'); }
      });
      newGuests = rows.filter((x) => !(x.user && inList.has(x.user.id)))
        .map((x) => ({ name: x.user?.full_name || x.name || x.email, company: x.user?.company || '', email: x.email || x.user?.email || '', phone: x.user?.phone || '', account: Boolean(x.user) }))
        .filter((g) => !known.has((g.email || g.name).toLowerCase()));
      d.querySelector('#impPeople').innerHTML = `<p class="small" style="margin:10px 0 6px"><strong>${esc(t('impInviteSummary', { a: ticked, g: newGuests.length }))}</strong></p>
        ${newGuests.length ? `<div class="check-grid picker imp-people">${newGuests.map((g, i) => `<label class="check small"><input type="checkbox" name="impg" value="${i}" checked><span>${esc(g.name)}
          <span class="badge imp-guest">${esc(t('impGuest'))}</span>${g.account ? ` <span class="muted">${esc(t('impNotMember'))}</span>` : ''}${g.email ? `<br><span class="muted">${esc(g.email)}</span>` : ''}</span></label>`).join('')}</div>` : ''}`;
    };
    d.querySelector('#icsBtn').onclick = () => d.querySelector('#icsInput').click();
    d.querySelector('#icsInput').onchange = async (e) => {
      const file = e.target.files[0]; e.target.value = '';
      if (!file) return;
      const ev = parseIcs(await file.text());
      if (!ev) return toast(t('importOutlookBad'), true);
      take([...(ev.organizer ? [ev.organizer] : []), ...ev.people]);
    };
    d.querySelector('#pasteBtn').onclick = () => { const b = d.querySelector('#pasteBox'); b.hidden = !b.hidden; if (!b.hidden) d.querySelector('#pasteTxt').focus(); };
    d.querySelector('#pasteUse').onclick = () => {
      const add = parseAddresses(d.querySelector('#pasteTxt').value);
      if (!add.length) return;
      take(add); d.querySelector('#pasteBox').hidden = true; d.querySelector('#pasteTxt').value = '';
    };
    f.onsubmit = (e) => {
      e.preventDefault();
      const ticked = [...f.querySelectorAll('[name=inv]:checked')].map((c) => c.value);
      const add = ticked.filter((x) => !current.includes(x)), remove = current.filter((x) => !ticked.includes(x));
      const gs = [...f.querySelectorAll('[name=impg]:checked')].map((c) => newGuests[Number(c.value)]).filter(Boolean)
        .map((g) => ({ meeting_id: m.id, name: g.name, company: g.company, email: g.email, phone: g.phone }));
      busy(f.querySelector('[type=submit]'), async () => {
        if (add.length) await q(sb.from('attendance').insert(add.map((u) => ({ meeting_id: m.id, user_id: u, status: 'present' }))).select('meeting_id'));
        if (remove.length) await q(sb.from('attendance').delete().eq('meeting_id', m.id).in('user_id', remove).select('meeting_id'));
        if (gs.length) await q(sb.from('meeting_guests').insert(gs).select('id'));
        d.close(); toast(t('saved')); onDone?.();
      });
    };
  }, 'wide');
}

// Creates the meeting, its agenda (follow-up first, then the series template), usual attendees and guests.
async function createMeeting({ project_id, series, title, starts_at, location, chair_id, objective, bloc_ids, kpi_ids, show_sap, followup_of = null }) {
  const m = await q(sb.from('meetings').insert({
    project_id, series_id: series?.id || null, followup_of, title, starts_at, location, chair_id, prepared_by: chair_id,
    bloc_ids: bloc_ids ?? series?.bloc_ids ?? [], owner_ids: series?.owner_ids || [],
    kpi_ids: kpi_ids !== undefined ? kpi_ids : series?.kpi_ids ?? null, show_sap: show_sap ?? series?.show_sap ?? true,
    objective: objective ?? series?.default_objective ?? '',
  }).select('*').single());
  const lang = series?.language || getLang();
  // Every row must carry the same fields: in a multi-row insert Supabase sets a missing field to null, not its default.
  // "KPIs of the day" when the project has daily KPIs or its blocs are linked to the SAP KPI file.
  const dailyKpis = (await loadKpis(project_id)).filter((k) => !m.kpi_ids || m.kpi_ids.includes(k.id));
  const withKpis = (series?.include_kpis ?? true) && (dailyKpis.length > 0 || (m.show_sap !== false && blocsOf(project_id).some((b) => b.sap_entity)));
  // Every meeting opens with the HSE & Safety moment (the series' own safety line if it has one), then KPIs of the day
  // (when the project has KPIs), then the follow-up of open actions — only when there is something to follow up: a series
  // or a follow-up meeting (JPH-level meetings too). Then the series agenda.
  const tpl = (series?.agenda_template || []).filter((it) => !isSafetyLine(it.title));
  const safetyTpl = (series?.agenda_template || []).find((it) => isSafetyLine(it.title));
  const withFollowup = Boolean(series || followup_of);
  const head = [
    { title: safetyTpl?.title || t('hseItem', {}, lang), is_followup: false, is_kpi: false, duration_min: safetyTpl?.duration_min ?? 5 },
    ...(withKpis ? [{ title: t('kpiItem', {}, lang), is_followup: false, is_kpi: true, duration_min: 5 }] : []),
    ...(withFollowup ? [{ title: t('followupItem', {}, lang), is_followup: true, is_kpi: false, duration_min: 10 }] : []),
  ];
  const items = [...head, ...tpl.map((it) => ({ title: it.title, is_followup: false, is_kpi: false, duration_min: it.duration_min ?? null }))]
    .map((it, i) => ({ meeting_id: m.id, position: i, ...it }));
  await q(sb.from('agenda_items').insert(items).select('id'));
  const att = [...new Set(series?.default_attendees || [])].map((u) => ({ meeting_id: m.id, user_id: u, status: 'present' }));
  if (att.length) await q(sb.from('attendance').insert(att).select('meeting_id'));
  const guests = (series?.default_guests || []).filter((g) => g.name).map((g) => ({ meeting_id: m.id, name: g.name, company: g.company || '', email: g.email || '', phone: g.phone || '' }));
  if (guests.length) await q(sb.from('meeting_guests').insert(guests).select('id'));
  return m;
}
// "Name; Company; e-mail; phone" per line ⇄ [{name, company, email, phone}]
const guestsToText = (list) => (list || []).map((g) => [g.name, g.company, g.email, g.phone].map((x) => x || '').join('; ').replace(/(; )+$/, '')).join('\n');
const textToGuests = (txt) => txt.split('\n').map((l) => l.split(';').map((x) => x.trim())).filter((x) => x[0]).map(([name, company = '', email = '', phone = '']) => ({ name, company, email, phone }));
// "Plan follow-up meeting" (meetings without a series): a new meeting of the same project / blocs that follows up the
// open actions raised here (and in the meetings this one follows on from). Same invitees and guests.
async function followupMeetingDialog(m, attendance, guests, raised) {
  let members = await projectMembers(m.project_id);
  if (!members.some((x) => x.id === state.profile.id)) members = [{ id: state.profile.id, full_name: state.profile.full_name }, ...members];
  const chair = m.chair_id || state.profile.id;
  const next = new Date(m.starts_at); next.setDate(next.getDate() + 7);
  const local = (d) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}T${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
  const open = raised.filter((a) => ['open', 'in_progress', 'waiting'].includes(a.status)).length;
  openDialog(`<form method="dialog" novalidate class="stack">${dialogHead(t('planFollowup'), esc(m.title))}
    <p class="small muted" style="margin:0">${esc(t('planFollowupIntro', { n: open }))}</p>
    <label class="field"><span class="lbl">${esc(t('title'))}</span><input class="input" name="title" value="${esc(t('followupTitle', { t: m.title }))}"></label>
    <div class="form-grid three">
      <label class="field"><span class="lbl">${esc(t('dateTime'))}</span><input class="input" type="datetime-local" name="starts_at" value="${local(next)}"></label>
      <label class="field"><span class="lbl">${esc(t('location'))} <span class="opt">(${esc(t('optional'))})</span></span><input class="input" name="location" value="${esc(m.location || '')}"></label>
      <label class="field"><span class="lbl">${esc(t('chair'))}</span><select class="input" name="chair_id">${members.map((x) => `<option value="${x.id}" ${x.id === chair ? 'selected' : ''}>${esc(x.full_name || x.username)}</option>`).join('')}</select></label>
    </div>
    <div class="dialog-foot"><button class="btn" type="button" data-close>${esc(t('cancel'))}</button><button class="btn primary" type="submit">${esc(t('createMeeting'))}</button></div></form>`, (d) => {
    const f = d.querySelector('form'), el = f.elements;
    f.onsubmit = (e) => {
      e.preventDefault();
      if (!validate(f, { title: (v) => (v ? '' : t('required')), starts_at: (v) => (v ? '' : t('required')) })) return;
      busy(f.querySelector('[type=submit]'), async () => {
        const nm = await createMeeting({ project_id: m.project_id, series: null, followup_of: m.id, title: el.title.value.trim(),
          starts_at: new Date(el.starts_at.value).toISOString(), location: el.location.value.trim(), chair_id: el.chair_id.value || state.profile.id,
          objective: '', bloc_ids: m.bloc_ids || [], kpi_ids: m.kpi_ids ?? null, show_sap: m.show_sap });
        const att = invitees(attendance).filter(Boolean).map((u) => ({ meeting_id: nm.id, user_id: u, status: 'present' }));
        if (att.length) await q(sb.from('attendance').insert(att).select('meeting_id'));
        const gs = (guests || []).map((g) => ({ meeting_id: nm.id, name: g.name, company: g.company || '', email: g.email || '', phone: g.phone || '' }));
        if (gs.length) await q(sb.from('meeting_guests').insert(gs).select('id'));
        d.close(); toast(t('meetingCreated')); location.hash = `#/meeting/${nm.id}`;
      });
    };
  });
}
async function newMeetingDialog(projectId) {
  const projects = meetingProjects();
  if (!projects.length) return;
  let pid = projects.some((p) => p.id === projectId) ? projectId : projects[0].id;
  const allSeries = await q(sb.from('meeting_series').select('*').eq('active', true).in('project_id', projects.map((p) => p.id)).order('name'));
  const seriesOpts = () => `<option value="">${esc(t('noSeries'))}</option>${allSeries.filter((s) => s.project_id === pid).map((s) => `<option value="${s.id}">${esc(s.name)}</option>`).join('')}`;
  const chairOpts = (ms) => ms.map((m) => `<option value="${m.id}" ${m.id === state.profile.id ? 'selected' : ''}>${esc(m.full_name || m.username)}</option>`).join('');
  let members = await projectMembers(pid);
  if (!members.some((m) => m.id === state.profile.id)) members = [{ id: state.profile.id, full_name: state.profile.full_name }, ...members];
  openDialog(`<form method="dialog" novalidate class="stack">${dialogHead(t('newMeeting'))}
    <div class="import-box">
      <div class="row wrap" style="gap:8px"><input type="file" id="icsInput" accept=".ics,text/calendar" hidden>
        <button class="btn sm" type="button" id="icsBtn">${icon('calendar')}${esc(t('importOutlook'))}</button>
        <button class="btn ghost sm" type="button" id="pasteBtn">${icon('users')}${esc(t('pasteAttendees'))}</button></div>
      <p class="small muted" style="margin:6px 0 0">${esc(t('importOutlookHint'))}</p>
      <div id="pasteBox" hidden class="stack-sm" style="margin-top:8px"><textarea class="input" id="pasteTxt" rows="3" placeholder="${esc(t('pasteAttendeesPh'))}"></textarea>
        <div><button class="btn sm" type="button" id="pasteUse">${esc(t('pasteUse'))}</button></div></div>
      <div id="impPeople"></div>
    </div>
    <div class="form-grid two">
      <label class="field"><span class="lbl">${esc(t('project'))}</span><select class="input" name="project_id">${projects.map((p) => `<option value="${p.id}" ${p.id === pid ? 'selected' : ''}>${esc(projectLabel(p))}</option>`).join('')}</select></label>
      <label class="field"><span class="lbl">${esc(t('seriesOne'))}</span><select class="input" name="series_id">${seriesOpts()}</select><span class="hint">${esc(t('seriesHint'))}</span></label>
    </div>
    <div id="blocBox">${blocBox(pid, blocsOf(pid).map((b) => b.id))}</div>
    <label class="field"><span class="lbl">${esc(t('title'))}</span><input class="input" name="title"></label>
    <div class="form-grid three">
      <label class="field"><span class="lbl">${esc(t('dateTime'))}</span><input class="input" type="datetime-local" name="starts_at" value="${today()}T08:30"></label>
      <label class="field"><span class="lbl">${esc(t('location'))} <span class="opt">(${esc(t('optional'))})</span></span><input class="input" name="location" placeholder="${esc(t('locationHint'))}"></label>
      <label class="field"><span class="lbl">${esc(t('chair'))}</span><select class="input" name="chair_id">${chairOpts(members)}</select></label>
    </div>
    <label class="field"><span class="lbl">${esc(t('objective'))} <span class="opt">(${esc(t('optional'))})</span></span><textarea class="input" name="objective" rows="2" style="min-height:64px"></textarea></label>
    <p class="small muted" id="tplInfo"></p>
    <div class="dialog-foot"><button class="btn" type="button" data-close>${esc(t('cancel'))}</button><button class="btn primary" type="submit">${esc(t('createMeeting'))}</button></div></form>`, (d) => {
    const f = d.querySelector('form'), el = f.elements;
    const applySeries = () => {
      const s = allSeries.find((x) => x.id === Number(el.series_id.value));
      if (s) {
        if (!imported) { // details read from Outlook stay as imported
          el.title.value = s.name; el.location.value = s.default_location || el.location.value; el.objective.value = s.default_objective || '';
          const nx = s.recurrence === 'monthly' ? nextMonthly(s.monthly_rule) : null; // monthly: the next meeting day
          el.starts_at.value = `${nx ? isoDate(nx) : el.starts_at.value.slice(0, 10)}T${s.default_time || '08:30'}`;
        }
        d.querySelector('#tplInfo').textContent = t('tplInfo', { n: (s.agenda_template || []).length, a: (s.default_attendees || []).length + (s.default_guests || []).length });
        if (s.bloc_ids?.length) d.querySelector('#blocBox').innerHTML = blocBox(pid, s.bloc_ids);
      } else d.querySelector('#tplInfo').textContent = '';
    };
    // ── Import from Outlook (.ics) / pasted address line: fills the details and proposes the people ──
    let imported = false, impList = [], impRows = [];
    const localDT = (x) => `${x.getFullYear()}-${String(x.getMonth() + 1).padStart(2, '0')}-${String(x.getDate()).padStart(2, '0')}T${String(x.getHours()).padStart(2, '0')}:${String(x.getMinutes()).padStart(2, '0')}`;
    const drawPeople = () => {
      const box = d.querySelector('#impPeople');
      if (!impList.length) { box.innerHTML = ''; impRows = []; return; }
      const memberIds = new Set(members.map((x) => x.id));
      impRows = matchPeople(impList, Object.values(state.people)).map((x) => ({ ...x, member: Boolean(x.user && memberIds.has(x.user.id)) }));
      const nAcc = impRows.filter((x) => x.member).length;
      box.innerHTML = `<p class="small" style="margin:10px 0 6px"><strong>${esc(t('impPeopleTitle', { n: impRows.length }))}</strong> <span class="muted">${esc(t('impPeopleSummary', { a: nAcc, g: impRows.length - nAcc }))}</span></p>
        <div class="check-grid picker imp-people">${impRows.map((x, i) => `<label class="check small"><input type="checkbox" name="imp" value="${i}" checked><span>${esc(x.member ? (x.user.full_name || x.user.username) : (x.name || x.email))}
          <span class="badge ${x.member ? 'imp-acc' : 'imp-guest'}">${esc(t(x.member ? 'impAccount' : 'impGuest'))}</span>${!x.member && x.user ? ` <span class="muted">${esc(t('impNotMember'))}</span>` : ''}${!x.member && x.email ? `<br><span class="muted">${esc(x.email)}</span>` : ''}</span></label>`).join('')}</div>`;
    };
    const applyIcs = (ev) => {
      imported = true;
      if (ev.title) el.title.value = ev.title;
      if (ev.start && !Number.isNaN(ev.start.getTime())) el.starts_at.value = localDT(ev.start);
      if (ev.location) el.location.value = ev.location;
      if (ev.description) el.objective.value = ev.description;
      impList = [...(ev.organizer ? [ev.organizer] : []), ...ev.people];
      drawPeople();
      const org = ev.organizer && matchPeople([ev.organizer], Object.values(state.people))[0]?.user;
      if (org && members.some((x) => x.id === org.id)) el.chair_id.value = org.id;
      const mins = ev.start && ev.end ? Math.round((ev.end - ev.start) / 60000) : 0;
      toast(t('importedOutlook', { n: impList.length }) + (mins > 0 ? ` · ${mins} min` : ''));
    };
    d.querySelector('#icsBtn').onclick = () => d.querySelector('#icsInput').click();
    d.querySelector('#icsInput').onchange = async (e) => {
      const file = e.target.files[0]; e.target.value = '';
      if (!file) return;
      const ev = parseIcs(await file.text());
      if (!ev) return toast(t('importOutlookBad'), true);
      applyIcs(ev);
    };
    d.querySelector('#pasteBtn').onclick = () => { const b = d.querySelector('#pasteBox'); b.hidden = !b.hidden; if (!b.hidden) d.querySelector('#pasteTxt').focus(); };
    d.querySelector('#pasteUse').onclick = () => {
      const add = parseAddresses(d.querySelector('#pasteTxt').value);
      if (!add.length) return;
      impList = [...impList, ...add]; drawPeople(); d.querySelector('#pasteBox').hidden = true; d.querySelector('#pasteTxt').value = '';
    };
    el.series_id.onchange = applySeries;
    el.project_id.onchange = async () => {
      pid = Number(el.project_id.value); el.series_id.innerHTML = seriesOpts();
      d.querySelector('#blocBox').innerHTML = blocBox(pid, blocsOf(pid).map((b) => b.id));
      members = await projectMembers(pid);
      if (!members.some((m) => m.id === state.profile.id)) members = [{ id: state.profile.id, full_name: state.profile.full_name }, ...members];
      el.chair_id.innerHTML = chairOpts(members);
      const first = allSeries.find((x) => x.project_id === pid); if (first) el.series_id.value = String(first.id);
      applySeries(); drawPeople();
    };
    if (allSeries.some((s) => s.project_id === pid)) { el.series_id.value = String(allSeries.find((s) => s.project_id === pid).id); applySeries(); }
    f.onsubmit = (e) => {
      e.preventDefault();
      if (!validate(f, { title: (v) => (v ? '' : t('required')), starts_at: (v) => (v ? '' : t('required')) })) return;
      const blocIds = readBlocs(f);
      if (blocsMissing(pid, f)) return toast(t('BLOC_REQUIRED'), true);
      busy(f.querySelector('[type=submit]'), async () => {
        const s = allSeries.find((x) => x.id === Number(el.series_id.value));
        const m = await createMeeting({
          project_id: pid, series: s, title: el.title.value.trim(), starts_at: new Date(el.starts_at.value).toISOString(),
          location: el.location.value.trim(), chair_id: el.chair_id.value || state.profile.id, objective: el.objective.value.trim(), bloc_ids: blocIds,
        });
        // People ticked from the Outlook invitation: accounts of the project are invited, everyone else becomes a guest.
        const picked = [...f.querySelectorAll('[name=imp]:checked')].map((x) => impRows[Number(x.value)]).filter(Boolean);
        if (picked.length) {
          const have = new Set(s?.default_attendees || []);
          const att = [...new Set(picked.filter((x) => x.member).map((x) => x.user.id))].filter((u) => !have.has(u)).map((u) => ({ meeting_id: m.id, user_id: u, status: 'present' }));
          if (att.length) await q(sb.from('attendance').insert(att).select('meeting_id'));
          const known = new Set((s?.default_guests || []).map((g) => (g.email || g.name || '').toLowerCase()));
          const gs = picked.filter((x) => !x.member).map((x) => ({ meeting_id: m.id, name: x.user?.full_name || x.name || x.email, company: x.user?.company || '', email: x.email || x.user?.email || '', phone: x.user?.phone || '' }))
            .filter((g) => !known.has((g.email || g.name).toLowerCase()));
          if (gs.length) await q(sb.from('meeting_guests').insert(gs).select('id'));
        }
        d.close(); toast(t('meetingCreated')); location.hash = `#/meeting/${m.id}`;
      });
    };
  });
}

// ───────── Series ─────────
export async function renderSeries() {
  const projects = projectsForList();
  const rows = projects.length ? await q(sb.from('meeting_series').select('*').in('project_id', projects.map((p) => p.id)).order('name')) : [];
  const canCreate = meetingProjects().length > 0;
  render('meetings', `<div class="page-head"><div><a class="small back-link" href="#/meetings">${icon('back')}${esc(t('meetings'))}</a><h1>${esc(t('series'))}</h1><p class="muted small">${esc(t('seriesIntro'))}</p></div>
      ${canCreate ? `<button class="btn primary" type="button" id="newSeries">${icon('plus')}${esc(t('newSeries'))}</button>` : ''}</div>
    ${rows.length ? `<div class="table-wrap"><table class="table"><thead><tr><th>${esc(t('name'))}</th><th>${esc(t('project'))}</th><th>${esc(t('recurrence'))}</th><th>${esc(t('agenda'))}</th><th>${esc(t('attendees'))}</th><th><span class="sr">${esc(t('edit'))}</span></th></tr></thead><tbody>
      ${rows.map((s) => `<tr><td><strong>${esc(s.name)}</strong>${s.active ? '' : ` <span class="badge off">${esc(t('inactive'))}</span>`}<div class="small muted">${esc(s.default_location || '')}</div></td>
        <td>${isGlobal(s.project_id) ? levelHtml({ project_id: s.project_id }) : esc(projectById(s.project_id)?.code || '')}${s.bloc_ids?.length && (isGlobal(s.project_id) || blocsOf(s.project_id, true).length > 1) ? `<div class="small muted">${esc(blocNames(s.bloc_ids))}</div>` : ''}</td><td class="nowrap">${esc(t(`rec_${s.recurrence}`))}${s.recurrence === 'monthly' && s.monthly_rule ? ` · ${esc(monthlyLabel(s.monthly_rule))}` : ''} · <span class="num">${esc(s.default_time)}</span></td>
        <td class="small">${(s.agenda_template || []).length}</td><td class="small">${(s.default_attendees || []).length}</td>
        <td style="text-align:end" class="nowrap">${s.active && s.recurrence !== 'adhoc' ? `<button class="btn sm" type="button" data-ics="${s.id}" title="${esc(t('addSeriesToCalendarHint'))}">${icon('calendar')}${esc(t('addToCalendar'))}</button> ` : ''}${canCreateMeeting(s.project_id) ? `<button class="btn sm" type="button" data-edit="${s.id}">${esc(t('edit'))}</button>` : ''}</td></tr>`).join('')}
    </tbody></table></div>` : `<div class="card empty">${icon('series')}<p>${esc(t('noSeriesYet'))}</p></div>`}`);
  document.getElementById('newSeries')?.addEventListener('click', () => seriesDialog(null));
  $app.querySelectorAll('[data-ics]').forEach((b) => (b.onclick = () => seriesIcs(rows.find((s) => s.id === Number(b.dataset.ics)))));
  $app.querySelectorAll('[data-edit]').forEach((b) => (b.onclick = () => seriesDialog(rows.find((s) => s.id === Number(b.dataset.edit)))));
}

async function seriesDialog(s) {
  const projects = s ? [projectById(s.project_id)] : meetingProjects();
  let pid = s?.project_id || projects[0].id;
  let members = await projectMembers(pid);
  const tplText = (s?.agenda_template || []).map((i) => `${i.title}${i.duration_min ? ` | ${i.duration_min}` : ''}`).join('\n');
  const extText = (s?.external_recipients || []).map((r) => r.email).join(', ');
  const picked = (name, def) => (d0()?.querySelector('#ptSeries') ? [...d0().querySelectorAll(`#ptSeries [name=${name}]:checked`)].map((c) => c.value) : def);
  let dlg = null; const d0 = () => dlg;
  // People table: one row per person, ticks Attends / Owner (project members) and Can see (anyone, any project).
  const everyone = Object.values(state.people).filter((p) => p.active !== false);
  const ptCols = () => {
    const att = picked('att', s?.default_attendees || []), own = picked('own', s?.owner_ids || []);
    const ids = new Set([...members.map((x) => x.id), ...att, ...own]);
    return [
      { key: 'att', label: t('ptAttends'), groupLabel: t('ptAddAtt'), ids, selected: att },
      { key: 'own', label: t('ptOwner'), groupLabel: t('ptAddOwn'), ids, selected: own },
      { key: 'viewer', label: t('ptCanSee'), groupLabel: t('ptAddView'), ids: null, selected: picked('viewer', s?.viewer_ids || []), implied: ['att', 'own'] },
    ];
  };
  const ptPeople = () => [...new Map([...everyone, ...members].map((x) => [x.id, x])).values()];
  let ptCtl = null;
  const drawPt = (fresh = []) => {
    const cols = ptCols();
    d0().querySelector('#ptWrap').innerHTML = peopleTable('ptSeries', ptPeople(), cols);
    ptCtl = bindPeopleTable(d0(), 'ptSeries', cols);
    fresh.forEach((id) => d0().querySelector(`[data-pt-row="${id}"]`)?.classList.add('pt-new'));
  };
  openDialog(`<form method="dialog" novalidate class="stack">${dialogHead(s ? s.name : t('newSeries'))}
    <div class="form-grid two">
      <label class="field"><span class="lbl">${esc(t('name'))}</span><input class="input" name="name" value="${esc(s?.name || '')}" placeholder="${esc(t('seriesNameHint'))}"></label>
      <label class="field"><span class="lbl">${esc(t('project'))}</span><select class="input" name="project_id" ${s ? 'disabled' : ''}>${projects.map((p) => `<option value="${p.id}" ${p.id === pid ? 'selected' : ''}>${esc(projectLabel(p))}</option>`).join('')}</select></label>
    </div>
    <div id="blocBox">${blocBox(pid, s?.bloc_ids?.length || isGlobal(pid) ? s?.bloc_ids || [] : blocsOf(pid).map((b) => b.id))}</div>
    <div class="form-grid three">
      <label class="field"><span class="lbl">${esc(t('recurrence'))}</span><select class="input" name="recurrence">${RECUR.map((r) => `<option value="${r}" ${(s?.recurrence || 'daily') === r ? 'selected' : ''}>${esc(t(`rec_${r}`))}</option>`).join('')}</select></label>
      <label class="field"><span class="lbl">${esc(t('defaultTime'))}</span><input class="input" type="time" name="default_time" value="${esc(s?.default_time || '08:30')}"></label>
      <label class="field"><span class="lbl">${esc(t('minutesLanguage'))}</span><select class="input" name="language">${LANGS.map((l) => `<option value="${l}" ${(s?.language || getLang()) === l ? 'selected' : ''}>${LANG_NAMES[l]}</option>`).join('')}</select></label>
    </div>
    <div id="monthBox" class="form-grid three" ${s?.recurrence === 'monthly' ? '' : 'hidden'}>
      <label class="field"><span class="lbl">${esc(t('monthOn'))}</span><select class="input" name="mkind"><option value="w" ${(s?.monthly_rule || 'w1-1')[0] === 'w' ? 'selected' : ''}>${esc(t('mByWeekday'))}</option><option value="d" ${(s?.monthly_rule || 'w1-1')[0] === 'd' ? 'selected' : ''}>${esc(t('mByDate'))}</option></select></label>
      <label class="field" data-mk="w"><span class="lbl">${esc(t('mWeek'))}</span><select class="input" name="mweek">${['1', '2', '3', '4', 'L'].map((w) => `<option value="${w}" ${(s?.monthly_rule || 'w1-1').startsWith(`w${w}-`) ? 'selected' : ''}>${esc(t(`wk_${w}`))}</option>`).join('')}</select></label>
      <label class="field" data-mk="w"><span class="lbl">${esc(t('mWeekdayLbl'))}</span><select class="input" name="mdow">${[1, 2, 3, 4, 5, 6, 7].map((n) => `<option value="${n}" ${(s?.monthly_rule || 'w1-1')[0] === 'w' && (s?.monthly_rule || 'w1-1').endsWith(`-${n}`) ? 'selected' : ''}>${esc(new Date(2024, 0, n, 12).toLocaleDateString(locale(), { weekday: 'long' }))}</option>`).join('')}</select></label>
      <label class="field" data-mk="d"><span class="lbl">${esc(t('mDateLbl'))}</span><select class="input" name="mday">${[...Array.from({ length: 28 }, (_, i) => String(i + 1)), 'L'].map((n) => `<option value="${n}" ${(s?.monthly_rule || 'w1-1') === `d${n}` ? 'selected' : ''}>${esc(n === 'L' ? t('mLastDay') : n)}</option>`).join('')}</select></label>
      <p class="small muted" id="monthNext" style="grid-column:1/-1;margin:0"></p>
    </div>
    <label class="field"><span class="lbl">${esc(t('location'))} <span class="opt">(${esc(t('optional'))})</span></span><input class="input" name="default_location" value="${esc(s?.default_location || '')}" placeholder="${esc(t('locationHint'))}"></label>
    <label class="field"><span class="lbl">${esc(t('agendaTemplate'))}</span><textarea class="input" name="tpl" rows="5" placeholder="${esc(t('agendaTemplatePh'))}">${esc(tplText)}</textarea><span class="hint">${esc(t('agendaTemplateHint'))}</span></label>
    <fieldset class="pt-field"><legend>${esc(t('ptPeople'))}</legend><p class="small muted" style="margin:0 0 8px">${esc(t('ptHint'))} ${esc(t('ownersHint'))}</p>
      <div class="import-box" style="margin-bottom:10px">
        <div class="row wrap" style="gap:8px"><input type="file" id="icsInput" accept=".ics,text/calendar" hidden>
          <button class="btn sm" type="button" id="icsBtn">${icon('calendar')}${esc(t('ptImportInvite'))}</button>
          <button class="btn ghost sm" type="button" id="pasteBtn">${icon('users')}${esc(t('pasteAttendees'))}</button></div>
        <div id="pasteBox" hidden class="stack-sm" style="margin-top:8px"><textarea class="input" id="pasteTxt" rows="3" placeholder="${esc(t('pasteAttendeesPh'))}"></textarea>
          <div><button class="btn sm" type="button" id="pasteUse">${esc(t('pasteUse'))}</button></div></div>
        <div id="impPeople"></div>
      </div>
      <div id="ptWrap"></div>
      ${state.groups.length ? `<div class="pt-vg"><p class="small muted" style="margin:0 0 6px">${esc(t('ptViewerGroups'))}</p><div class="chips">${state.groups.map((g) => `<label class="chip check-chip"><input type="checkbox" name="vgrp" value="${g.id}" ${(s?.viewer_group_ids || []).includes(g.id) ? 'checked' : ''}><span>${icon('users')}${esc(g.name)}</span></label>`).join('')}</div></div>` : ''}
    </fieldset>
    <label class="field"><span class="lbl">${esc(t('defaultObjective'))} <span class="opt">(${esc(t('optional'))})</span></span><textarea class="input" name="objective" rows="2" style="min-height:64px">${esc(s?.default_objective || '')}</textarea></label>
    <label class="field"><span class="lbl">${esc(t('usualGuests'))} <span class="opt">(${esc(t('optional'))})</span></span><textarea class="input" name="guests" rows="3" placeholder="${esc(t('guestsPh'))}">${esc(guestsToText(s?.default_guests))}</textarea><span class="hint">${esc(t('guestsHint'))}</span></label>
    <label class="field"><span class="lbl">${esc(t('externalRecipients'))} <span class="opt">(${esc(t('optional'))})</span></span><textarea class="input" name="ext" rows="2" style="min-height:64px">${esc(extText)}</textarea><span class="hint">${esc(t('externalHint'))}</span></label>
    <label class="check"><input type="checkbox" name="include_kpis" ${s?.include_kpis ?? true ? 'checked' : ''}><span>${esc(t('includeKpis'))}</span></label>
    <div id="kpiPick"></div>
    <label class="check" id="jphOpt"><input type="checkbox" name="include_jph" ${s?.include_jph ? 'checked' : ''}><span>${esc(t('includeJph'))}<br><span class="small muted">${esc(t('includeJphHint'))}</span></span></label>
    ${s ? `<label class="check"><input type="checkbox" name="active" ${s.active ? 'checked' : ''}><span>${esc(t('active'))}</span></label>` : ''}
    <div class="dialog-foot"><button class="btn" type="button" data-close>${esc(t('cancel'))}</button><button class="btn primary" type="submit">${esc(t('save'))}</button></div></form>`, (d) => {
    const f = d.querySelector('form'), el = f.elements;
    // Monthly: which day of the month (rule 'w1-1' … or 'd5'); the next date is shown under the choice.
    const mRule = () => (el.mkind.value === 'w' ? `w${el.mweek.value}-${el.mdow.value}` : `d${el.mday.value}`);
    const showMonth = () => {
      const box = d.querySelector('#monthBox'); box.hidden = el.recurrence.value !== 'monthly';
      box.querySelectorAll('[data-mk]').forEach((x) => (x.hidden = x.dataset.mk !== el.mkind.value));
      const nx = nextMonthly(mRule()); d.querySelector('#monthNext').textContent = nx ? t('mNextOn', { d: fmtDateLong(nx.toISOString()) }) : '';
    };
    ['recurrence', 'mkind', 'mweek', 'mdow', 'mday'].forEach((n) => el[n].addEventListener('change', showMonth));
    showMonth();
    el.project_id.onchange = async () => { pid = Number(el.project_id.value); members = await projectMembers(pid); drawPt(); clearImport(); kpiPicker(d.querySelector('#kpiPick'), pid, null, true).then(syncKpi).catch(fail); d.querySelector('#blocBox').innerHTML = blocBox(pid, blocsOf(pid).map((b) => b.id)); };
    dlg = d; drawPt();
    // ── Import from an invitation (.ics) / pasted To-Cc line ──
    // Project accounts → Attends. Accounts of other projects → administrators choose the project(s) to add them to
    // (the series' project = they attend); everyone else → usual guests of the series.
    let impRows = [];
    const impBox = d.querySelector('#impPeople');
    const clearImport = () => { impRows = []; impBox.innerHTML = ''; };
    const showImport = async (list) => {
      const memberIds = new Set(members.map((x) => x.id));
      const rows = matchPeople(list, Object.values(state.people)).map((x) => ({ ...x, kind: x.user ? (memberIds.has(x.user.id) ? 'in' : 'acc') : 'none' }));
      const seen = new Set(impRows.map((x) => (x.user ? `u:${x.user.id}` : `g:${x.email || x.name}`)));
      impRows = [...impRows, ...rows.filter((x) => !seen.has(x.user ? `u:${x.user.id}` : `g:${x.email || x.name}`))];
      const accIds = impRows.filter((x) => x.kind === 'acc').map((x) => x.user.id);
      const mem = accIds.length ? await q(sb.from('project_members').select('project_id, user_id').in('user_id', accIds)) : [];
      const admin = isAdmin();
      const projs = activeProjects();
      const sec = (k) => impRows.map((x, i) => [x, i]).filter(([x]) => x.kind === k);
      const label = (x) => esc(x.user?.full_name || x.user?.username || x.name || x.email);
      const mail = (x) => (x.email || x.user?.email ? `<small>${esc(x.email || x.user?.email)}</small>` : '');
      const head = (k, n) => (n ? `<h4 class="imp-h">${esc(t(k))} <span class="badge">${n}</span></h4>` : '');
      impBox.innerHTML = `<p class="small" style="margin:10px 0 4px"><strong>${esc(t('impPeopleTitle', { n: impRows.length }))}</strong> <span class="muted">${esc(t('ptImpUntick'))}</span></p>
        ${head('ptImpIn', sec('in').length)}${sec('in').map(([x, i]) => `<label class="imp-row"><input type="checkbox" data-imp="${i}" checked><span class="who">${label(x)}<small>${esc(t('ptImpToAtt'))}</small></span></label>`).join('')}
        ${head('ptImpAcc', sec('acc').length)}${sec('acc').length ? `<p class="small muted" style="margin:0 0 6px">${esc(admin ? t('ptImpAccHint', { p: projectById(pid)?.code || '' }) : t('ptImpAccNoAdmin'))}</p>` : ''}
        ${sec('acc').map(([x, i]) => { const has = new Set(mem.filter((r) => r.user_id === x.user.id).map((r) => r.project_id)); return `<div class="imp-row"><input type="checkbox" data-imp="${i}" checked aria-label="${label(x)}"><span class="who">${label(x)}${mail(x)}</span>
          ${admin ? `<span class="imp-projs">${projs.map((p) => `<label class="chip check-chip"><input type="checkbox" data-proj="${i}" value="${p.id}" ${has.has(p.id) ? 'checked disabled' : p.id === pid ? 'checked' : ''}><span>${esc(p.code)}${has.has(p.id) ? ` ${icon('check')}` : ''}</span></label>`).join('')}</span>
          <select class="input sm" data-role="${i}" aria-label="${esc(t('role'))}">${['member', 'planner', 'chair'].map((r) => `<option value="${r}">${esc(t(`role${r[0].toUpperCase()}${r.slice(1)}`))}</option>`).join('')}</select>` : `<small class="muted">${esc(t('ptImpAsGuest'))}</small>`}</div>`; }).join('')}
        ${head('ptImpNone', sec('none').length)}${sec('none').map(([x, i]) => `<label class="imp-row"><input type="checkbox" data-imp="${i}" checked><span class="who">${label(x)}${mail(x)}</span><small class="muted">${esc(t('ptImpAsGuest'))}</small></label>`).join('')}
        <div class="row" style="gap:8px;justify-content:flex-end;margin-top:8px"><button class="btn ghost sm" type="button" id="impCancel">${esc(t('cancel'))}</button><button class="btn primary sm" type="button" id="impApply">${esc(t('ptImpApply'))}</button></div>`;
      impBox.querySelector('#impCancel').onclick = clearImport;
      impBox.querySelector('#impApply').onclick = (ev) => busy(ev.currentTarget, async () => {
        const on = (i) => impBox.querySelector(`[data-imp="${i}"]`)?.checked;
        const attIds = sec('in').filter(([, i]) => on(i)).map(([x]) => x.user.id);
        const guests = sec('none').filter(([, i]) => on(i)).map(([x]) => x);
        const adds = [];
        sec('acc').filter(([, i]) => on(i)).forEach(([x, i]) => {
          const ps = admin ? [...impBox.querySelectorAll(`[data-proj="${i}"]:checked:not(:disabled)`)].map((c) => Number(c.value)) : [];
          const role = impBox.querySelector(`[data-role="${i}"]`)?.value || 'member';
          ps.forEach((p) => adds.push({ project_id: p, user_id: x.user.id, role }));
          if (ps.includes(pid)) attIds.push(x.user.id); else guests.push(x);
        });
        if (adds.length) { await q(sb.from('project_members').insert(adds).select('user_id')); clearMemberCache(); members = await projectMembers(pid, true); }
        // tick the attendees (keeping what is already ticked), then redraw the table
        const cur = new Set([...d.querySelectorAll('[name=att]:checked')].map((c) => c.value));
        attIds.forEach((u) => cur.add(u));
        const keepOwn = [...d.querySelectorAll('[name=own]:checked')].map((c) => c.value), keepView = [...d.querySelectorAll('[name=viewer]:checked')].map((c) => c.value);
        const cols = ptCols(); cols[0].selected = [...cur]; cols[0].ids = new Set([...cols[0].ids, ...cur]); cols[1].selected = keepOwn; cols[2].selected = keepView;
        d.querySelector('#ptWrap').innerHTML = peopleTable('ptSeries', ptPeople(), cols);
        ptCtl = bindPeopleTable(d, 'ptSeries', cols);
        attIds.forEach((u) => d.querySelector(`[data-pt-row="${u}"]`)?.classList.add('pt-new'));
        // usual guests: append, skipping names / e-mails already listed
        const gl = textToGuests(el.guests.value); const known = new Set(gl.map((g) => (g.email || g.name).toLowerCase()));
        const newG = guests.map((x) => ({ name: x.user?.full_name || x.name || x.email, company: x.user?.company || '', email: x.email || x.user?.email || '', phone: x.user?.phone || '' })).filter((g) => !known.has((g.email || g.name).toLowerCase()));
        if (newG.length) el.guests.value = guestsToText([...gl, ...newG]);
        clearImport();
        toast(t('ptImpDone', { a: attIds.length, p: adds.length, g: newG.length }));
      });
    };
    d.querySelector('#icsBtn').onclick = () => d.querySelector('#icsInput').click();
    d.querySelector('#icsInput').onchange = async (e) => {
      const file = e.target.files[0]; e.target.value = '';
      if (!file) return;
      const ev = parseIcs(await file.text());
      if (!ev) return toast(t('importOutlookBad'), true);
      showImport([...(ev.organizer ? [ev.organizer] : []), ...ev.people]).catch(fail);
    };
    d.querySelector('#pasteBtn').onclick = () => { const b = d.querySelector('#pasteBox'); b.hidden = !b.hidden; if (!b.hidden) d.querySelector('#pasteTxt').focus(); };
    d.querySelector('#pasteUse').onclick = () => {
      const add = parseAddresses(d.querySelector('#pasteTxt').value);
      if (!add.length) return;
      showImport(add).catch(fail); d.querySelector('#pasteBox').hidden = true; d.querySelector('#pasteTxt').value = '';
    };
    const syncKpi = () => { d.querySelector('#kpiPick').hidden = !el.include_kpis.checked; };
    el.include_kpis.addEventListener('change', syncKpi);
    kpiPicker(d.querySelector('#kpiPick'), pid, s?.kpi_ids ?? null, s?.show_sap ?? true).then(syncKpi).catch(fail);
    const emails = () => el.ext.value.split(/[,;\s]+/).map((x) => x.trim().toLowerCase()).filter(Boolean);
    f.onsubmit = (e) => {
      e.preventDefault();
      if (!validate(f, { name: (v) => (v ? '' : t('required')), ext: () => (emails().every((x) => EMAIL_RE.test(x)) ? '' : t('badEmail')) })) return;
      if (blocsMissing(pid, f)) return toast(t('BLOC_REQUIRED'), true);
      busy(f.querySelector('[type=submit]'), async () => {
        const tpl = el.tpl.value.split('\n').map((l) => l.trim()).filter(Boolean).map((l) => {
          const [title, mins] = l.split('|').map((x) => x.trim());
          return { title, duration_min: /^\d+$/.test(mins || '') ? Number(mins) : null };
        });
        const row = {
          name: el.name.value.trim(), recurrence: el.recurrence.value, default_time: el.default_time.value || '08:30', monthly_rule: el.recurrence.value === 'monthly' ? mRule() : null,
          language: el.language.value, default_location: el.default_location.value.trim(), agenda_template: tpl,
          default_attendees: [...f.querySelectorAll('[name=att]:checked')].map((c) => c.value),
          owner_ids: [...f.querySelectorAll('[name=own]:checked')].map((c) => c.value),
          viewer_ids: [...f.querySelectorAll('[name=viewer]:checked')].map((c) => c.value), viewer_group_ids: [...f.querySelectorAll('[name=vgrp]:checked')].map((c) => Number(c.value)),
          external_recipients: emails().map((email) => ({ email })),
          default_objective: el.objective.value.trim(), default_guests: textToGuests(el.guests.value), include_kpis: el.include_kpis.checked, include_jph: el.include_jph.checked,
          bloc_ids: readBlocs(f), ...readKpiPick(d.querySelector('#kpiPick')),
        };
        if (s) { row.active = el.active.checked; await q(sb.from('meeting_series').update(row).eq('id', s.id).select('id')); }
        else await q(sb.from('meeting_series').insert({ ...row, project_id: pid }).select('id'));
        d.close(); toast(t('saved')); await refreshSeries(); renderSeries();
      });
    };
  }, 'wide');
}

// ───────── Meeting data ─────────
async function loadMeeting(id) {
  const m = await q(sb.from('meetings').select('*').eq('id', id).single());
  const [agenda, attendance, decisions, raised, reviews, guests] = await Promise.all([
    q(sb.from('agenda_items').select('*').eq('meeting_id', id).order('position')),
    q(sb.from('attendance').select('*').eq('meeting_id', id)),
    q(sb.from('decisions').select('*').eq('meeting_id', id).order('created_at')),
    q(sb.from('actions_view').select('*').eq('meeting_id', id).order('number')),
    q(sb.from('action_updates_view').select('*').eq('meeting_id', id).order('created_at')),
    q(sb.from('meeting_guests').select('*').eq('meeting_id', id).order('created_at')),
  ]);
  const series = m.series_id ? await q(sb.from('meeting_series').select('*').eq('id', m.series_id).maybeSingle()) : null;
  // KPIs of the meeting day (for the minutes)
  const day = isoDate(new Date(m.starts_at));
  const blocs = meetingBlocs(m).map((id) => blocsOf(m.project_id, true).find((b) => b.id === id)).filter(Boolean);
  const rawKpis = agenda.some((x) => x.is_kpi) ? (await loadKpis(m.project_id)).filter((k) => !m.kpi_ids || m.kpi_ids.includes(k.id)) : [];
  const rawValues = rawKpis.length ? await q(sb.from('kpi_values').select('*').in('kpi_id', rawKpis.map((k) => k.id)).eq('day', day)) : [];
  const { kpis, kpiValues } = expandKpisForBlocs(rawKpis, rawValues, blocs);
  const sap = agenda.some((x) => x.is_kpi) && m.show_sap !== false ? await sapPanel(null, { projectId: m.project_id, blocIds: blocs.map((b) => b.id), day, dataOnly: true }).catch(() => []) : [];
  return { m, agenda, attendance, decisions, raised, reviews, guests, series, kpis, kpiValues, sap, blocs, blocLabel: blocLabel(m), project: projectById(m.project_id) };
}
// Open actions to follow up: everything open in the project not raised in this meeting,
// plus actions closed during this meeting (so they stay visible with their new status).
// Only the meeting's blocs, plus the JPH-level actions (they are followed up in every meeting).
async function loadFollowup(m) {
  // A meeting follows up (JPH-level meetings included): the open actions of its series; actions without a series only in a
  // follow-up meeting of the meeting they were raised in (meetings.followup_of, down the chain); JPH-level actions without a
  // series also in series with include_jph; plus actions closed during this meeting (they stay visible with their new status).
  const OPENS = ['open', 'in_progress', 'waiting'];
  const notHere = `meeting_id.is.null,meeting_id.neq.${m.id}`;
  const G = globalProject();
  const withJph = Boolean(m.series_id && (state.series.find((s) => s.id === m.series_id)?.include_jph
    ?? (await q(sb.from('meeting_series').select('include_jph').eq('id', m.series_id)))[0]?.include_jph));
  const chain = m.followup_of ? (await q(sb.rpc('meeting_chain', { p_meeting: m.id }))).map((x) => (typeof x === 'string' ? x : Object.values(x)[0])) : [];
  const [series, fromChain, jph, closedHere] = await Promise.all([
    m.series_id ? q(sb.from('actions_view').select('*').eq('series_id', m.series_id).in('status', OPENS).or(notHere)) : [],
    chain.length ? q(sb.from('actions_view').select('*').is('series_id', null).in('meeting_id', chain).in('status', OPENS)) : [],
    G && withJph ? q(sb.from('actions_view').select('*').eq('project_id', G.id).is('series_id', null).in('status', OPENS).or(notHere)) : [],
    q(sb.from('actions_view').select('*').eq('closed_meeting_id', m.id).order('number')),
  ]);
  const seen = new Set();
  const rows = [...series, ...fromChain, ...jph, ...closedHere.filter((a) => a.meeting_id !== m.id)].filter((a) => !seen.has(a.id) && seen.add(a.id));
  return rows.sort((a, b) => (Number(b.overdue) - Number(a.overdue)) || String(a.due_date || '9').localeCompare(String(b.due_date || '9')) || a.number - b.number);
}

// ───────── Meeting page ─────────
export async function renderMeeting(id) {
  const data = await loadMeeting(id);
  const { m, agenda, attendance, decisions, raised, reviews, project, guests } = data;
  const manage = isMeetingOwner(m), note = canNoteMeeting(m);
  const members = await projectMembers(m.project_id);
  const mailReq = m.status === 'closed' ? (await q(sb.from('email_requests').select('*').eq('meeting_id', m.id).order('created_at', { ascending: false }).limit(1)))[0] : null;
  // Closed, minutes e-mails on with review, nothing sent yet: the owners review (and may still correct) before sending.
  const reviewing = m.status === 'closed' && !mailReq && state.settings?.email_minutes !== false && state.settings?.minutes_review !== false;
  const editable = manage && (m.status !== 'closed' || reviewing);
  // Final minutes edited outside the app (Word) and uploaded during the review: sent instead of the generated PDF.
  const finalFile = m.status === 'closed' ? (await sb.from('meeting_minutes_files').select('filename, mime, size_bytes, uploaded_by, uploaded_at').eq('meeting_id', m.id).maybeSingle()).data : null;
  const finalLine = finalFile ? `<p class="small final-file">${icon('file')}<span><strong>${esc(t('finalMinutes'))}:</strong> ${esc(finalFile.filename)} · ${esc(fmtSize(finalFile.size_bytes))} · ${esc(personName(finalFile.uploaded_by) || '—')}, ${esc(fmtDateTime(finalFile.uploaded_at))}</span>
    <button class="btn ghost sm" type="button" data-final="get">${icon('download')}${esc(t('download'))}</button>${reviewing && manage && finalFile.mime.includes('word') ? `<button class="btn ghost sm" type="button" data-final="sync">${icon('actions')}${esc(t('syncButton'))}</button>` : ''}${reviewing && manage ? `<button class="btn ghost sm" type="button" data-final="del">${icon('trash')}${esc(t('remove'))}</button>` : ''}</p>` : '';
  const mailState = () => {
    if (!mailReq) return state.settings?.email_minutes === false ? t('minutesOffNote') : t('minutesNotSent');
    if (mailReq.status === 'sent') return t('minutesSentTo', { d: fmtDateTime(mailReq.sent_at), n: mailReq.recipients.length });
    if (mailReq.status === 'error') return t('minutesError', { e: mailReq.error || '?' });
    if (mailReq.status === 'skipped') return mailReq.error === 'NOT_SENT_BY_CHOICE' ? t('minutesNotSentChoice', { d: fmtDateTime(mailReq.created_at) }) : t('minutesSkipped');
    return t('minutesQueued');
  };
  const attOf = (uid) => attendance.find((a) => a.user_id === uid)?.status || '';
  // Only the people invited to this meeting (usual attendees of the series + anyone added here).
  const people = invitees(attendance);
  const reviewedIds = new Set(reviews.map((r) => r.action_id));
  const present = attendance.filter((a) => a.status === 'present').length;
  const totalMin = agenda.reduce((s, i) => s + (i.duration_min || 0), 0);
  const totalAct = agenda.reduce((s, i) => s + (i.actual_seconds || 0), 0);

  // Follow-up meetings: the meeting this one follows on from, and the ones planned from it.
  const [fuParent, fuChildren] = await Promise.all([
    m.followup_of ? q(sb.from('meetings').select('id, title, starts_at').eq('id', m.followup_of)) : [],
    q(sb.from('meetings').select('id, title, starts_at').eq('followup_of', m.id).order('starts_at')),
  ]);
  const fuLink = (x) => `<a href="#/meeting/${x.id}">${esc(x.title)} (${esc(fmtDate(x.starts_at))})</a>`;
  const fuLinks = (fuParent.length || fuChildren.length) ? `<p class="small muted" style="margin:4px 0 0">${fuParent.length ? `${esc(t('followupOf'))}: ${fuLink(fuParent[0])}` : ''}${fuParent.length && fuChildren.length ? ' · ' : ''}${fuChildren.length ? `${esc(t('followupMeetings'))}: ${fuChildren.map(fuLink).join(', ')}` : ''}</p>` : '';
  render('meetings', `<div class="page-head"><div>
      <a class="small back-link" href="#/meetings">${icon('back')}${esc(t('meetings'))}</a>
      <h1>${esc(m.title)}</h1>
      <p class="muted row wrap" style="gap:6px;margin-top:6px">${mtgBadge(m)}<span>${esc(project?.code || '')}${blocLabel(m) ? ` · ${esc(blocLabel(m))}` : ''}</span>·<span>${esc(fmtDateLong(m.starts_at))} ${esc(fmtTime(m.starts_at))}</span>${m.location ? `·<span>${icon('pin')}${esc(m.location)}</span>` : ''}·<span>${esc(t('chair'))}: ${esc(personName(m.chair_id))}</span>·<span title="${esc(t('ownersHint'))}">${icon('shield')}${esc(t('owners'))}: ${esc((m.owner_ids || []).map(personName).join(', ') || '—')}</span></p>${fuLinks}</div>
      <div class="row wrap">
        ${manage && m.status !== 'closed' ? `<a class="btn primary" href="#/run/${m.id}">${icon(m.status === 'in_progress' ? 'screen' : 'play')}${esc(t(m.status === 'in_progress' ? 'resumeMeeting' : 'startMeeting'))}</a>` : ''}
        ${!manage && m.status === 'in_progress' ? `<a class="btn primary" href="#/run/${m.id}">${icon('screen')}${esc(t('followMeeting'))}</a>` : ''}
        ${!m.series_id && canCreateMeeting(m.project_id) ? `<button class="btn" type="button" id="planFu" title="${esc(t('planFollowupHint'))}">${icon('plus')}${esc(t('planFollowup'))}</button>` : ''}
        ${m.status !== 'closed' ? `<button class="btn" type="button" id="addCal" title="${esc(t('addToCalendarHint'))}">${icon('calendar')}${esc(t('addToCalendar'))}</button>` : ''}
        <div style="position:relative"><button class="btn" type="button" id="minBtn" aria-haspopup="true" aria-expanded="false">${icon('download')}${esc(t('minutes'))}</button>
          <div class="menu" id="minMenu" hidden><button class="btn ghost" type="button" data-fmt="pdf">${icon('file')}PDF</button><button class="btn ghost" type="button" data-fmt="docx">${icon('file')}Word (.docx)</button></div></div>
        ${editable ? `<button class="btn" type="button" id="editM">${icon('edit')}${esc(t('edit'))}</button>` : ''}
        ${manage && (m.status === 'planned' || isAdmin()) ? `<button class="btn ghost icon-btn" type="button" id="delM" aria-label="${esc(t('delete'))}" title="${esc(t('delete'))}">${icon('trash')}</button>` : ''}
      </div></div>
    ${reviewing ? `<section class="card mail-card mail-review">${icon('mail')}<div class="grow"><strong>${esc(t('minutesToReview'))}</strong><p class="small">${esc(manage ? t('minutesReviewHint') : t('minutesReviewWait'))}</p>${manage ? `<p class="small muted">${esc(t(finalFile ? 'finalWillSend' : 'finalHint'))}</p>` : ''}${finalLine}</div>
      ${manage ? `<div class="mail-btns"><button class="btn" type="button" id="prevMin">${icon('file')}${esc(t('previewPdf'))}</button><input type="file" id="finalInput" accept=".pdf,.docx,application/pdf,application/vnd.openxmlformats-officedocument.wordprocessingml.document" hidden><button class="btn" type="button" id="finalUp">${icon('file')}${esc(t(finalFile ? 'replaceFinal' : 'uploadFinal'))}</button><button class="btn" type="button" id="finishMin">${icon('check')}${esc(t('finishNoSend'))}</button><button class="btn primary" type="button" id="approveMin">${icon('mail')}${esc(t('approveSend'))}</button></div>` : ''}</section>`
    : m.status === 'closed' ? `<section class="card mail-card mail-${mailReq?.status || 'none'}">${icon('mail')}<div class="grow"><strong>${esc(t('minutesEmail'))}</strong><p class="small">${esc(mailState())}</p>${finalLine}</div>
      ${manage ? `<button class="btn" type="button" id="sendMin">${icon('mail')}${esc(mailReq && mailReq.error !== 'NOT_SENT_BY_CHOICE' ? t('sendAgain') : t('sendMinutes'))}</button>` : ''}</section>` : ''}
    <section class="card objective-card">
      <div class="grow"><h2 class="small-h">${esc(t('objective'))}</h2><p class="notes">${m.objective ? esc(m.objective) : `<span class="muted">${esc(t('noObjective'))}</span>`}</p></div>
      <div class="prepared"><h2 class="small-h">${esc(t('preparedBy'))}</h2><p>${esc(personName(m.prepared_by || m.chair_id))}</p></div>
    </section>
    <div class="meeting-grid">
      <section class="card stack">
        <div class="row" style="justify-content:space-between"><h2>${esc(t('agenda'))}</h2><span class="small muted num">${totalMin ? t('totalMin', { n: totalMin }) : ''}${totalAct ? ` · ${esc(t('actualShort', { t: fmtDur(totalAct) }))}` : ''}</span></div>
        <ol class="agenda-list">${agenda.map((it, i) => `<li data-item="${it.id}">
          <span class="agenda-no num">${i + 1}</span>
          <span class="grow"><strong>${esc(it.title)}</strong>${it.is_followup ? ` <span class="badge">${icon('history')}${esc(t('auto'))}</span>` : ''}${it.is_kpi ? ` <span class="badge">${icon('chart')}KPI</span>` : ''}
            <span class="small muted" style="display:block">${it.duration_min ? `${it.duration_min} min` : ''}${it.actual_seconds ? `${it.duration_min ? ' · ' : ''}<span class="${it.duration_min && it.actual_seconds > it.duration_min * 60 ? 'ag-over' : ''}">${esc(t('actualShort', { t: fmtDur(it.actual_seconds) }))}</span>` : ''}${it.presenter_id ? `${it.duration_min || it.actual_seconds ? ' · ' : ''}${esc(personName(it.presenter_id))}` : ''}</span>
            ${it.notes ? `<span class="notes small">${esc(it.notes)}</span>` : ''}</span>
          ${editable ? `<span class="row" style="gap:2px">
            <button class="btn ghost icon-btn sm" type="button" data-up="${it.id}" aria-label="${esc(t('moveUp'))}" ${i === 0 ? 'disabled' : ''}>${icon('up')}</button>
            <button class="btn ghost icon-btn sm" type="button" data-down="${it.id}" aria-label="${esc(t('moveDown'))}" ${i === agenda.length - 1 ? 'disabled' : ''}>${icon('down')}</button>
            <button class="btn ghost icon-btn sm" type="button" data-edit-item="${it.id}" aria-label="${esc(t('edit'))}">${icon('edit')}</button>
            ${it.is_followup && (m.series_id || m.followup_of) ? '' : `<button class="btn ghost icon-btn sm" type="button" data-del-item="${it.id}" aria-label="${esc(t('delete'))}">${icon('trash')}</button>`}</span>` : ''}
        </li>`).join('')}</ol>
        ${editable ? `<form class="row wrap" id="addItem" novalidate><label class="field grow" style="min-width:200px"><span class="sr">${esc(t('newItem'))}</span><input class="input" name="title" placeholder="${esc(t('newItemPh'))}"></label>
          <label class="field" style="width:110px"><span class="sr">${esc(t('durationMin'))}</span><input class="input" type="number" min="0" max="600" name="duration_min" placeholder="min"></label>
          <button class="btn" type="submit">${icon('plus')}${esc(t('add'))}</button></form>` : ''}
        ${editable && !agenda.some((x) => x.is_kpi) ? `<button class="btn ghost sm" type="button" id="addKpiItem" hidden>${icon('chart')}${esc(t('addKpiItem'))}</button>` : ''}
        ${m.notes ? `<div><h3 class="small muted">${esc(t('generalNotes'))}</h3><p class="notes">${esc(m.notes)}</p></div>` : ''}
      </section>
      <section class="card stack">
        <div class="row" style="justify-content:space-between"><h2>${esc(t('attendance'))}</h2><span class="row" style="gap:var(--s2)"><span class="small muted" id="presentCount">${esc(t('presentOf', { n: present, total: people.length }))}</span>${editable ? `<button class="btn sm" type="button" id="invite">${icon('users')}${esc(t('invitePeople'))}</button>` : ''}</span></div>
        <div class="att-list">${people.map((uid) => `<div class="att-row"><span class="avatar sm" aria-hidden="true">${esc((personName(uid) || '?').split(' ').map((w) => w[0]).slice(0, 2).join(''))}</span><span class="grow">${esc(personName(uid))}</span>
          ${editable ? `<div class="seg mini" role="radiogroup" aria-label="${esc(personName(uid))}">${['present', 'absent', 'excused'].map((s) => `<label><input type="radio" name="att-${uid}" value="${s}" data-att="${uid}" ${attOf(uid) === s ? 'checked' : ''}><span>${esc(t(`att_${s}`))}</span></label>`).join('')}</div>`
            : `<span class="small ${attOf(uid) === 'present' ? '' : 'muted'}">${esc(attOf(uid) ? t(`att_${attOf(uid)}`) : '—')}</span>`}</div>`).join('') || `<p class="small muted">${esc(t('noInvitees'))}</p>`}</div>
        <div class="guests"><h3>${esc(t('guests'))} <span class="muted small">(${guests.length})</span></h3><p class="small muted">${esc(t('guestsIntro'))}</p>
          <ul class="guest-list">${guests.map((g) => `<li><span class="grow"><strong>${esc(g.name)}</strong>${g.company ? ` · ${esc(g.company)}` : ''}<span class="small muted" style="display:block">${[g.email, g.phone].filter(Boolean).map(esc).join(' · ')}</span></span>
            ${editable ? `<button class="btn ghost icon-btn sm" type="button" data-edit-guest="${g.id}" aria-label="${esc(t('edit'))} ${esc(g.name)}">${icon('edit')}</button><button class="btn ghost icon-btn sm" type="button" data-del-guest="${g.id}" aria-label="${esc(t('delete'))} ${esc(g.name)}">${icon('trash')}</button>` : ''}</li>`).join('')}</ul>
          ${editable ? `<form class="guest-form" id="addGuest" novalidate>
            <label class="field"><span class="sr">${esc(t('name'))}</span><input class="input" name="name" placeholder="${esc(t('name'))}"></label>
            <label class="field"><span class="sr">${esc(t('company'))}</span><input class="input" name="company" placeholder="${esc(t('companyPh'))}"></label>
            <label class="field"><span class="sr">${esc(t('email'))}</span><input class="input" type="email" name="email" placeholder="${esc(t('email'))}"></label>
            <label class="field"><span class="sr">${esc(t('phone'))}</span><input class="input" type="tel" name="phone" placeholder="${esc(t('phone'))}"></label>
            <button class="btn" type="submit">${icon('plus')}${esc(t('addGuest'))}</button></form>` : ''}</div>
      </section>
    </div>
    <section class="stack" style="margin-top:var(--s5)">
      <div class="row" style="justify-content:space-between"><h2>${esc(t('actionsRaised'))} <span class="muted">(${raised.length})</span></h2>${note && (m.status !== 'closed' || reviewing) ? `<button class="btn" type="button" id="addAct">${icon('plus')}${esc(t('newAction'))}</button>` : ''}</div>
      <div class="stack-sm" id="raised">${raised.map((a) => actionRow(a, { showProject: false })).join('') || `<p class="muted small">—</p>`}</div>
      <h2>${esc(t('decisions'))} <span class="muted">(${decisions.length})</span></h2>
      <ul class="decision-list">${decisions.map((dd) => `<li>${icon('decision')}<span class="grow">${esc(dd.text)}</span>${editable ? `<button class="btn ghost icon-btn sm" type="button" data-edit-dec="${dd.id}" aria-label="${esc(t('editDecision'))}">${icon('edit')}</button><button class="btn ghost icon-btn sm" type="button" data-del-dec="${dd.id}" aria-label="${esc(t('delete'))}">${icon('trash')}</button>` : ''}</li>`).join('') || `<li class="muted small">—</li>`}</ul>
      ${reviewedIds.size ? `<h2>${esc(t('followupDone'))} <span class="muted">(${reviewedIds.size})</span></h2><p class="small muted">${esc(t('followupDoneHint'))}</p>` : ''}
    </section>
    <form class="card stack" id="nextForm" novalidate style="margin-top:var(--s5)">
      <h2>${esc(t('nextMeeting'))}</h2>
      <div class="form-grid two">
        <label class="field"><span class="lbl">${esc(t('dateTime'))}</span><input class="input" type="datetime-local" name="next_at" value="${m.next_meeting_at ? esc(toLocalInput(m.next_meeting_at)) : ''}" ${manage ? '' : 'disabled'}></label>
        <label class="field"><span class="lbl">${esc(t('location'))}</span><input class="input" name="next_location" value="${esc(m.next_location || m.location || '')}" ${manage ? '' : 'disabled'}></label>
      </div>
      <label class="field"><span class="lbl">${esc(t('objective'))}</span><textarea class="input" name="next_objective" rows="2" style="min-height:64px" ${manage ? '' : 'disabled'}>${esc(m.next_objective || '')}</textarea></label>
      ${manage ? `<div class="row wrap"><button class="btn primary" type="submit">${esc(t('save'))}</button>${canCreateMeeting(m.project_id) ? `<button class="btn" type="button" id="planNext">${icon('calendar')}${esc(t('planNext'))}</button>` : ''}</div>` : ''}
    </form>`);

  const reload = () => renderMeeting(id);
  live(['meetings', 'agenda_items', 'attendance', 'decisions', 'actions', 'action_updates', 'meeting_guests', 'email_requests', 'kpi_values', 'sap_values'], reload);
  bindActionCards($app, reload);
  document.getElementById('addCal')?.addEventListener('click', () => meetingIcs(m, agenda));
  document.getElementById('planFu')?.addEventListener('click', () => followupMeetingDialog(m, attendance, guests, raised));
  document.getElementById('addAct')?.addEventListener('click', () => actionDialog({ projectId: m.project_id, meetingId: m.id, seriesId: m.series_id, blocIds: meetingBlocs(m), onSaved: reload }));
  const mb = document.getElementById('minBtn'), mm = document.getElementById('minMenu');
  mb.onclick = (e) => { e.stopPropagation(); mm.hidden = !mm.hidden; mb.setAttribute('aria-expanded', String(!mm.hidden)); if (!mm.hidden) document.addEventListener('click', () => { mm.hidden = true; }, { once: true }); };
  mm.querySelectorAll('[data-fmt]').forEach((b) => (b.onclick = () => { mm.hidden = true; busy(mb, async () => { const fresh = await loadMeeting(id); await exportMinutes({ ...fresh, followup: await loadFollowup(fresh.m) }, b.dataset.fmt); }, t('preparing')); }));
  document.getElementById('editM')?.addEventListener('click', () => editMeetingDialog(m, members, reload));
  document.getElementById('delM')?.addEventListener('click', async () => {
    if (!(await confirmDialog(t('confirmDeleteMeeting'), t('delete'), true))) return;
    const { error } = await sb.from('meetings').delete().eq('id', m.id);
    if (error) return fail(error);
    toast(t('deleted')); location.hash = '#/meetings';
  });
  document.getElementById('prevMin')?.addEventListener('click', (e) => busy(e.currentTarget, async () => { const fresh = await loadMeeting(id); await exportMinutes({ ...fresh, followup: await loadFollowup(fresh.m) }, 'pdf'); }, t('preparing')));
  document.getElementById('approveMin')?.addEventListener('click', async (e) => {
    if (!(await confirmDialog(t('confirmApproveSend'), t('approveSend')))) return;
    busy(e.target.closest('button'), async () => { await q(sb.from('email_requests').insert({ kind: 'minutes', meeting_id: m.id }).select('id')); toast(t('minutesQueued')); reload(); });
  });
  const fin = document.getElementById('finalInput');
  document.getElementById('finalUp')?.addEventListener('click', () => fin.click());
  fin?.addEventListener('change', () => {
    const file = fin.files[0]; fin.value = '';
    if (!file) return;
    const mime = /\.pdf$/i.test(file.name) ? 'application/pdf' : /\.docx$/i.test(file.name) ? 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' : '';
    if (!mime) return toast(t('finalBadType'), true);
    if (file.size > 10 * 1024 * 1024) return toast(t('finalTooBig'), true);
    busy(document.getElementById('finalUp'), async () => {
      const content = await new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(String(r.result).split(',')[1]); r.onerror = rej; r.readAsDataURL(file); });
      await q(sb.from('meeting_minutes_files').upsert({ meeting_id: m.id, filename: file.name.slice(-200), mime, size_bytes: file.size, content, uploaded_by: state.profile.id, uploaded_at: new Date().toISOString() }, { onConflict: 'meeting_id' }).select('meeting_id'));
      toast(t('finalUploaded'));
      if (mime.includes('word')) await syncActionsDialog({ m, raised, buf: await file.arrayBuffer(), onDone: reload });
      reload();
    });
  });
  $app.querySelector('[data-final=get]')?.addEventListener('click', (e) => busy(e.currentTarget, async () => {
    const f = (await q(sb.from('meeting_minutes_files').select('filename, mime, content').eq('meeting_id', m.id)))[0];
    if (!f) return;
    const bin = atob(f.content), bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i += 1) bytes[i] = bin.charCodeAt(i);
    saveBlob(new Blob([bytes], { type: f.mime }), f.filename);
  }));
  $app.querySelector('[data-final=sync]')?.addEventListener('click', (e) => busy(e.currentTarget, async () => {
    const f = (await q(sb.from('meeting_minutes_files').select('content').eq('meeting_id', m.id)))[0];
    if (!f) return;
    const bin = atob(f.content), bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i += 1) bytes[i] = bin.charCodeAt(i);
    await syncActionsDialog({ m, raised, buf: bytes.buffer, onDone: reload });
  }));
  $app.querySelector('[data-final=del]')?.addEventListener('click', async () => {
    if (!(await confirmDialog(t('confirmRemoveFinal'), t('remove'), true))) return;
    const { error } = await sb.from('meeting_minutes_files').delete().eq('meeting_id', m.id);
    if (error) return fail(error);
    reload();
  });
  document.getElementById('finishMin')?.addEventListener('click', async (e) => {
    if (!(await confirmDialog(t('confirmFinishNoSend'), t('finishNoSend')))) return;
    busy(e.target.closest('button'), async () => { await q(sb.from('email_requests').insert({ kind: 'minutes', meeting_id: m.id, status: 'skipped', error: 'NOT_SENT_BY_CHOICE' }).select('id')); toast(t('saved')); reload(); });
  });
  $app.querySelectorAll('[data-del-dec]').forEach((b) => (b.onclick = async () => { const { error } = await sb.from('decisions').delete().eq('id', b.dataset.delDec); if (error) fail(error); else reload(); }));
  $app.querySelectorAll('[data-edit-dec]').forEach((b) => (b.onclick = () => {
    const dd = decisions.find((x) => x.id === b.dataset.editDec);
    openDialog(`<form method="dialog" novalidate class="stack">${dialogHead(t('editDecision'))}<label class="field"><span class="sr">${esc(t('decisions'))}</span><textarea class="input" name="text" rows="3">${esc(dd.text)}</textarea></label>
      <div class="dialog-foot"><button class="btn" type="button" data-close>${esc(t('cancel'))}</button><button class="btn primary" type="submit">${esc(t('save'))}</button></div></form>`, (d) => {
      const f = d.querySelector('form');
      f.onsubmit = (ev) => { ev.preventDefault(); const v = f.elements.text.value.trim(); if (!v) return; busy(f.querySelector('[type=submit]'), async () => { await q(sb.from('decisions').update({ text: v }).eq('id', dd.id).select('id')); d.close(); reload(); }); };
    }, 'narrow');
  }));
  document.getElementById('sendMin')?.addEventListener('click', (e) => busy(e.currentTarget, async () => {
    await q(sb.from('email_requests').insert({ kind: 'minutes', meeting_id: m.id }).select('id'));
    toast(t('minutesQueued')); reload();
  }));
  const nf = document.getElementById('nextForm');
  const nextRow = () => ({ next_meeting_at: nf.elements.next_at.value ? new Date(nf.elements.next_at.value).toISOString() : null, next_location: nf.elements.next_location.value.trim(), next_objective: nf.elements.next_objective.value.trim() });
  nf.onsubmit = (e) => { e.preventDefault(); if (!manage) return; busy(nf.querySelector('[type=submit]'), async () => { await q(sb.from('meetings').update(nextRow()).eq('id', m.id).select('id')); toast(t('saved')); }); };
  document.getElementById('planNext')?.addEventListener('click', (e) => {
    if (!validate(nf, { next_at: (v) => (v ? '' : t('required')) })) return;
    busy(e.currentTarget, async () => {
      const row = nextRow();
      await q(sb.from('meetings').update(row).eq('id', m.id).select('id'));
      const nm = await createMeeting({ project_id: m.project_id, series: data.series, bloc_ids: m.bloc_ids, title: m.title, starts_at: row.next_meeting_at, location: row.next_location, chair_id: m.chair_id || state.profile.id, objective: row.next_objective || data.series?.default_objective || '' });
      toast(t('meetingCreated')); location.hash = `#/meeting/${nm.id}`;
    });
  });
  if (!editable) return;
  document.getElementById('invite')?.addEventListener('click', () => inviteDialog(m, people, reload));
  // Guests (attendees without a login)
  const gf = document.getElementById('addGuest');
  gf.onsubmit = (e) => {
    e.preventDefault();
    if (!validate(gf, { name: (v) => (v ? '' : t('required')), email: (v) => (v && !EMAIL_RE.test(v) ? t('badEmail') : '') })) return;
    busy(gf.querySelector('[type=submit]'), async () => {
      const el = gf.elements;
      await q(sb.from('meeting_guests').insert({ meeting_id: m.id, name: el.name.value.trim(), company: el.company.value.trim(), email: el.email.value.trim(), phone: el.phone.value.trim() }).select('id'));
      reload();
    });
  };
  // Edit a guest (name, company, e-mail, phone).
  $app.querySelectorAll('[data-edit-guest]').forEach((b) => (b.onclick = () => {
    const g = guests.find((x) => x.id === b.dataset.editGuest || String(x.id) === b.dataset.editGuest); if (!g) return;
    openDialog(`<form method="dialog" novalidate class="stack">${dialogHead(t('editGuest'), esc(g.name))}
      <div class="form-grid two">
        <label class="field"><span class="lbl">${esc(t('name'))}</span><input class="input" name="name" value="${esc(g.name || '')}"></label>
        <label class="field"><span class="lbl">${esc(t('company'))}</span><input class="input" name="company" value="${esc(g.company || '')}" placeholder="${esc(t('companyPh'))}"></label>
        <label class="field"><span class="lbl">${esc(t('email'))}</span><input class="input" type="email" name="email" value="${esc(g.email || '')}"></label>
        <label class="field"><span class="lbl">${esc(t('phone'))}</span><input class="input" type="tel" name="phone" value="${esc(g.phone || '')}"></label>
      </div>
      <div class="dialog-foot"><button class="btn" type="button" data-close>${esc(t('cancel'))}</button><button class="btn primary" type="submit">${esc(t('save'))}</button></div></form>`, (d) => {
      const f = d.querySelector('form'), el = f.elements;
      f.onsubmit = (e) => {
        e.preventDefault();
        if (!validate(f, { name: (v) => (v ? '' : t('required')), email: (v) => (v && !EMAIL_RE.test(v) ? t('badEmail') : '') })) return;
        busy(f.querySelector('[type=submit]'), async () => {
          await q(sb.from('meeting_guests').update({ name: el.name.value.trim(), company: el.company.value.trim(), email: el.email.value.trim(), phone: el.phone.value.trim() }).eq('id', g.id).select('id'));
          d.close(); toast(t('saved')); reload();
        });
      };
    });
  }));
  $app.querySelectorAll('[data-del-guest]').forEach((b) => (b.onclick = async () => { const { error } = await sb.from('meeting_guests').delete().eq('id', b.dataset.delGuest); if (error) fail(error); else reload(); }));
  // Attendance: saved on every change.
  $app.querySelectorAll('[data-att]').forEach((r) => (r.onchange = async () => {
    const { error } = await sb.from('attendance').upsert({ meeting_id: m.id, user_id: r.dataset.att, status: r.value }, { onConflict: 'meeting_id,user_id' });
    if (error) return fail(error);
    const row = attendance.find((a) => a.user_id === r.dataset.att);
    if (row) row.status = r.value; else attendance.push({ user_id: r.dataset.att, status: r.value });
    document.getElementById('presentCount').textContent = t('presentOf', { n: attendance.filter((a) => a.status === 'present').length, total: people.length });
    toast(t('saved'));
  }));
  // Agenda
  const swap = async (idA, dir) => {
    const i = agenda.findIndex((x) => x.id === idA), j = i + dir; if (j < 0 || j >= agenda.length) return;
    const ordered = [...agenda]; [ordered[i], ordered[j]] = [ordered[j], ordered[i]];
    await Promise.all(ordered.map((it, k) => (it.position !== k ? sb.from('agenda_items').update({ position: k }).eq('id', it.id) : null)));
    reload();
  };
  $app.querySelectorAll('[data-up]').forEach((b) => (b.onclick = () => swap(b.dataset.up, -1).catch(fail)));
  $app.querySelectorAll('[data-down]').forEach((b) => (b.onclick = () => swap(b.dataset.down, 1).catch(fail)));
  $app.querySelectorAll('[data-del-item]').forEach((b) => (b.onclick = async () => {
    if (!(await confirmDialog(t('confirmDeleteItem'), t('delete'), true))) return;
    const { error } = await sb.from('agenda_items').delete().eq('id', b.dataset.delItem); if (error) return fail(error); reload();
  }));
  $app.querySelectorAll('[data-edit-item]').forEach((b) => (b.onclick = () => itemDialog(agenda.find((x) => x.id === b.dataset.editItem), members, reload)));
  const kb = document.getElementById('addKpiItem');
  if (kb) {
    loadKpis(m.project_id).then((ks) => { kb.hidden = !ks.length && !blocsOf(m.project_id).some((b) => b.sap_entity); }).catch(() => {});
    kb.onclick = () => busy(kb, async () => {
      await q(sb.from('agenda_items').insert({ meeting_id: m.id, title: t('kpiItem', {}, data.series?.language || getLang()), is_followup: false, is_kpi: true, duration_min: 5, position: agenda.length ? Math.max(...agenda.map((x) => x.position)) + 1 : 0 }).select('id'));
      reload();
    });
  }
  const af = document.getElementById('addItem');
  af.onsubmit = (e) => {
    e.preventDefault();
    if (!validate(af, { title: (v) => (v ? '' : t('required')) })) return;
    busy(af.querySelector('[type=submit]'), async () => {
      const dm = af.elements.duration_min.value;
      await q(sb.from('agenda_items').insert({ meeting_id: m.id, title: af.elements.title.value.trim(), duration_min: dm ? Number(dm) : null, position: agenda.length ? Math.max(...agenda.map((x) => x.position)) + 1 : 0 }).select('id'));
      reload();
    });
  };
}

function itemDialog(it, members, onSaved) {
  openDialog(`<form method="dialog" novalidate class="stack">${dialogHead(t('agendaItem'))}
    <label class="field"><span class="lbl">${esc(t('title'))}</span><input class="input" name="title" value="${esc(it.title)}"></label>
    <div class="form-grid two">
      <label class="field"><span class="lbl">${esc(t('durationMin'))}</span><input class="input" type="number" min="0" max="600" name="duration_min" value="${it.duration_min ?? ''}"></label>
      <label class="field"><span class="lbl">${esc(t('presenter'))}</span><select class="input" name="presenter_id"><option value="">—</option>${members.map((p) => `<option value="${p.id}" ${p.id === it.presenter_id ? 'selected' : ''}>${esc(p.full_name || p.username)}</option>`).join('')}</select></label>
    </div>
    <label class="field"><span class="lbl">${esc(t('notes'))}</span><textarea class="input" name="notes" rows="4">${esc(it.notes || '')}</textarea></label>
    <div class="dialog-foot"><button class="btn" type="button" data-close>${esc(t('cancel'))}</button><button class="btn primary" type="submit">${esc(t('save'))}</button></div></form>`, (d) => {
    const f = d.querySelector('form'), el = f.elements;
    f.onsubmit = (e) => {
      e.preventDefault();
      if (!validate(f, { title: (v) => (v ? '' : t('required')) })) return;
      busy(f.querySelector('[type=submit]'), async () => {
        await q(sb.from('agenda_items').update({ title: el.title.value.trim(), duration_min: el.duration_min.value ? Number(el.duration_min.value) : null, presenter_id: el.presenter_id.value || null, notes: el.notes.value }).eq('id', it.id).select('id'));
        d.close(); onSaved();
      });
    };
  });
}

function editMeetingDialog(m, members, onSaved) {
  const ownPeople = [...new Map([...members.map((p) => [p.id, p]), ...(m.owner_ids || []).filter((x) => !members.some((p) => p.id === x)).map((x) => [x, { id: x, full_name: personName(x) }])]).values()];
  const ownCols = [{ key: 'own', label: t('ptOwner'), ids: null, selected: m.owner_ids || [] }];
  openDialog(`<form method="dialog" novalidate class="stack">${dialogHead(t('editMeeting'))}
    <label class="field"><span class="lbl">${esc(t('title'))}</span><input class="input" name="title" value="${esc(m.title)}"></label>
    <div class="form-grid three">
      <label class="field"><span class="lbl">${esc(t('dateTime'))}</span><input class="input" type="datetime-local" name="starts_at" value="${esc(toLocalInput(m.starts_at))}"></label>
      <label class="field"><span class="lbl">${esc(t('location'))}</span><input class="input" name="location" value="${esc(m.location)}"></label>
      <label class="field"><span class="lbl">${esc(t('chair'))}</span><select class="input" name="chair_id">${members.map((p) => `<option value="${p.id}" ${p.id === m.chair_id ? 'selected' : ''}>${esc(p.full_name || p.username)}</option>`).join('')}${members.some((p) => p.id === m.chair_id) || !m.chair_id ? '' : `<option value="${m.chair_id}" selected>${esc(personName(m.chair_id))}</option>`}</select></label>
    </div>
    <div>${blocBox(m.project_id, meetingBlocs(m))}</div>
    <div id="kpiPickM"></div>
    <fieldset class="pt-field"><legend>${esc(t('owners'))}</legend><p class="small muted" style="margin:0 0 6px">${esc(t('ownersHint'))}</p>${peopleTable('ptOwn', ownPeople, ownCols)}</fieldset>
    <label class="field"><span class="lbl">${esc(t('preparedBy'))}</span><select class="input" name="prepared_by"><option value="">—</option>${members.map((p) => `<option value="${p.id}" ${p.id === (m.prepared_by || m.chair_id) ? 'selected' : ''}>${esc(p.full_name || p.username)}</option>`).join('')}</select></label>
    <label class="field"><span class="lbl">${esc(t('objective'))}</span><textarea class="input" name="objective" rows="3">${esc(m.objective || '')}</textarea></label>
    <div class="dialog-foot"><button class="btn" type="button" data-close>${esc(t('cancel'))}</button><button class="btn primary" type="submit">${esc(t('save'))}</button></div></form>`, (d) => {
    const f = d.querySelector('form'), el = f.elements;
    bindPeopleTable(d, 'ptOwn', ownCols);
    q(sb.from('agenda_items').select('id').eq('meeting_id', m.id).eq('is_kpi', true)).then((r) => (r.length ? kpiPicker(d.querySelector('#kpiPickM'), m.project_id, m.kpi_ids ?? null, m.show_sap) : null)).catch(fail);
    f.onsubmit = (e) => {
      e.preventDefault();
      if (!validate(f, { title: (v) => (v ? '' : t('required')), starts_at: (v) => (v ? '' : t('required')) })) return;
      if (blocsMissing(m.project_id, f)) return toast(t('BLOC_REQUIRED'), true);
      busy(f.querySelector('[type=submit]'), async () => {
        await q(sb.from('meetings').update({ ...readKpiPick(d.querySelector('#kpiPickM')), owner_ids: [...f.querySelectorAll('[name=own]:checked')].map((c) => c.value), bloc_ids: readBlocs(f), title: el.title.value.trim(), starts_at: new Date(el.starts_at.value).toISOString(), location: el.location.value.trim(), chair_id: el.chair_id.value, prepared_by: el.prepared_by.value || null, objective: el.objective.value.trim() }).eq('id', m.id).select('id'));
        d.close(); toast(t('saved')); onSaved();
      });
    };
  }, 'wide');
}

// ───────── Meeting mode (projector / shared screen) ─────────
let runTimer = null;
export async function renderRun(id) {
  clearInterval(runTimer);
  let data = await loadMeeting(id);
  // owner: runs the meeting (timer, attendance, close); note: a chair of the project (notes, decisions, actions,
  // follow-up); view: everyone else follows along read-only. Non-owners follow the item the owner is on.
  const role = isMeetingOwner(data.m) ? 'owner' : canNoteMeeting(data.m) ? 'note' : 'view';
  const owner = role === 'owner', canWrite = role !== 'view';
  if (data.m.status === 'closed') { toast(t('meetingIsClosed')); location.hash = `#/meeting/${id}`; return; }
  if (!owner && data.m.status !== 'in_progress') { toast(t('onlyOwnersStart'), true); location.hash = `#/meeting/${id}`; return; }
  if (data.m.status === 'planned') {
    data.m = await q(sb.from('meetings').update({ status: 'in_progress', started_at: new Date().toISOString() }).eq('id', id).select('*').single());
  }
  let followup = await loadFollowup(data.m);
  // Keep the cards in the order they had when the meeting started: a card must not jump away after a review.
  const order = new Map(followup.map((a, i) => [a.id, i]));
  const stable = (rows) => {
    rows.forEach((a) => { if (!order.has(a.id)) order.set(a.id, order.size); });
    return rows.sort((a, b) => order.get(a.id) - order.get(b.id));
  };
  // Timekeeper: the running item and since when are stored on the meeting, so a reload or an exit keeps the time.
  const has = (x) => x && data.agenda.some((a) => a.id === x);
  let current = has(data.m.current_item_id) ? data.m.current_item_id : (owner && has(sessionStorageGet(`run-${id}`)) ? sessionStorageGet(`run-${id}`) : data.agenda[0]?.id);
  const ownerSince = () => (current === data.m.current_item_id && data.m.current_item_since ? new Date(data.m.current_item_since).getTime() : null);
  let since = owner ? ownerSince() || Date.now() : ownerSince();
  let ownerItem = data.m.current_item_id;
  let leaving = false, lastZone = '';
  let focusIdx = 0;
  document.body.classList.add('run-mode');
  const itemById = (x) => data.agenda.find((a) => a.id === x);
  const itemSecs = (it) => (it?.actual_seconds || 0) + (it && it.id === current && since ? (Date.now() - since) / 1000 : 0);
  async function saveTiming(prev) {
    const ops = [sb.from('meetings').update({ current_item_id: current || null, current_item_since: since ? new Date(since).toISOString() : null }).eq('id', id)];
    if (prev) ops.push(sb.from('agenda_items').update({ actual_seconds: prev.actual_seconds }).eq('id', prev.id));
    const err = (await Promise.all(ops)).find((r) => r.error)?.error;
    if (err) { setSaved(t('notSaved')); fail(err); }
  }
  // Add the running time to the current item; then either start the next item or pause.
  function banking() {
    const it = itemById(current);
    if (it && since) it.actual_seconds = (it.actual_seconds || 0) + Math.round((Date.now() - since) / 1000);
    return it;
  }
  async function pauseTiming() { if (!since) return; const it = banking(); since = null; await saveTiming(it); }
  // Leaving meeting mode by any route (Exit, menu, browser back) pauses the item timer.
  const onLeave = () => {
    if (location.hash.startsWith(`#/run/${id}`)) return;
    window.removeEventListener('hashchange', onLeave); leaving = true; pauseTiming().catch(fail);
  };
  if (owner) {
    window.addEventListener('hashchange', onLeave);
    if (current && (data.m.current_item_id !== current || !data.m.current_item_since)) saveTiming(null).catch(fail);
  }

  const reviewedNow = () => new Set(data.reviews.map((r) => r.action_id));
  const refresh = async () => {
    const banked = new Map(data.agenda.map((x) => [x.id, x.actual_seconds || 0]));
    data = await loadMeeting(id);
    data.agenda.forEach((x) => { x.actual_seconds = Math.max(x.actual_seconds || 0, banked.get(x.id) || 0); }); // a save may still be on its way
    if (!owner) {
      if (data.m.status === 'closed') { clearInterval(runTimer); toast(t('meetingClosed')); location.hash = `#/meeting/${id}`; return; }
      if (data.m.current_item_id !== ownerItem && has(data.m.current_item_id)) { ownerItem = data.m.current_item_id; current = ownerItem; focusIdx = 0; }
      since = ownerSince();
    }
    followup = stable(await loadFollowup(data.m)); draw();
  };
  const setSaved = (txt = t('saved')) => { const s = document.getElementById('savedInd'); if (s) { s.textContent = txt; s.classList.toggle('pending', txt !== t('saved')); } };

  function followupCards() {
    const rv = reviewedNow();
    if (!followup.length) return `<div class="empty">${icon('done')}<p>${esc(t('noFollowup'))}</p></div>`;
    const todo = followup.filter((a) => !rv.has(a.id)).length;
    return `<p class="run-sub">${esc(t('followupProgress', { n: followup.length - todo, total: followup.length }))} ${canWrite ? `<span class="kbd-hint">${esc(t('kbdHint'))}</span>` : ''}</p>
      <div class="fu-list" role="list">${followup.map((a, i) => `<article class="fu-card${rv.has(a.id) ? ' reviewed' : ''}${a.overdue ? ' is-late' : ''}${i === focusIdx ? ' focused' : ''}" role="listitem" data-fu="${a.id}" data-idx="${i}" tabindex="-1">
        <div class="fu-main">
          <div class="row wrap" style="gap:8px"><span class="ref">${esc(a.ref)}</span>${a.is_global ? levelHtml(a) : ''}${statusBadge(a)}${rv.has(a.id) ? `<span class="badge reviewed-b">${icon('check')}${esc(t('reviewed'))}</span>` : ''}</div>
          <p class="fu-desc">${esc(a.description)}</p>
          <p class="fu-meta">${esc(a.owner_name || t('unassigned'))} · ${esc(t('due'))} <strong>${esc(fmtDate(a.due_date))}</strong>${a.equipment ? ` · ${esc(a.equipment)}` : ''}${a.meeting_title ? ` · ${esc(t('raisedIn'))} ${esc(fmtDate(a.meeting_date))}` : ''}</p>
          ${canWrite ? `<button class="btn ghost sm fu-link" type="button" data-linked="${a.id}">${icon('plus')}${esc(t('linkedAction'))}</button>` : ''}
        </div>
        ${canWrite ? `<div class="fu-btns">
          <button class="btn fu-done" type="button" data-do="done" data-id="${a.id}">${icon('done')}${esc(t('btnDone'))}</button>
          <button class="btn fu-open" type="button" data-do="open" data-id="${a.id}">${icon('clock')}${esc(t('btnStillOpen'))}</button>
          <button class="btn fu-cancel" type="button" data-do="cancelled" data-id="${a.id}">${icon('cancelled')}${esc(t('btnCancel'))}</button>
        </div>` : ''}</article>`).join('')}</div>`;
  }
  function itemContent(it) {
    const acts = data.raised.filter((a) => a.agenda_item_id === it.id);
    const decs = data.decisions.filter((x) => x.agenda_item_id === it.id);
    return `${canWrite ? `<label class="field"><span class="lbl">${esc(t('notes'))}</span><textarea class="input run-notes" id="notes" rows="6" placeholder="${esc(t('notesPh'))}">${esc(it.notes || '')}</textarea></label>`
      : `<div><h3 class="small muted">${esc(t('notes'))}</h3><p class="notes">${it.notes ? esc(it.notes) : '<span class="muted">—</span>'}</p></div>`}
      <div class="run-cols">
        <section><div class="row" style="justify-content:space-between"><h3>${esc(t('actions'))} (${acts.length})</h3>${canWrite ? `<button class="btn primary" type="button" id="runAddAct">${icon('plus')}${esc(t('newAction'))} <kbd>N</kbd></button>` : ''}</div>
          <div class="stack-sm" style="margin-top:var(--s3)">${acts.map((a) => actionRow(a, { showProject: false })).join('') || `<p class="muted">—</p>`}</div></section>
        <section><h3>${esc(t('decisions'))} (${decs.length})</h3>
          <ul class="decision-list" style="margin-top:var(--s3)">${decs.map((x) => `<li>${icon('decision')}<span class="grow">${esc(x.text)}</span>${canWrite ? `<button class="btn ghost icon-btn sm" type="button" data-del-dec="${x.id}" aria-label="${esc(t('delete'))}">${icon('trash')}</button>` : ''}</li>`).join('')}</ul>
          ${canWrite ? '' : '<!--'}<form class="row" id="decForm" novalidate style="margin-top:var(--s2)"><label class="field grow"><span class="sr">${esc(t('newDecision'))}</span><input class="input" name="text" placeholder="${esc(t('newDecisionPh'))}"></label><button class="btn" type="submit">${icon('plus')}${esc(t('add'))}</button></form>${canWrite ? '' : '-->'}</section>
      </div>`;
  }
  let drawnItem;
  function draw() {
    const it = data.agenda.find((x) => x.id === current) || data.agenda[0];
    const idx = data.agenda.indexOf(it);
    const present = data.attendance.filter((a) => a.status === 'present').length;
    $app.innerHTML = `<div class="run">
      <header class="run-top">
        <div class="grow"><strong class="run-title">${esc(data.m.title)}</strong><span class="run-meta">${esc(data.project?.code || '')}${blocLabel(data.m) ? ` · ${esc(blocLabel(data.m))}` : ''} · ${esc(fmtDateLong(data.m.starts_at))}</span></div>
        <div class="run-time"><span class="run-clock num" id="clock" title="${esc(t('elapsed'))}">${icon('clock')}<span>00:00</span></span><span class="run-plan" id="planInfo"></span></div>
        ${canWrite ? `<span class="run-saved" id="savedInd" role="status">${esc(t('saved'))}</span>` : ''}
        ${owner ? `<button class="btn" type="button" id="attBtn">${icon('users')}${esc(t('attendance'))} <span class="num">${present + data.guests.length}</span></button>
        <button class="btn primary" type="button" id="closeBtn">${icon('stop')}${esc(t('closeMeeting'))}</button>`
          : `<span class="badge">${icon('screen')}${esc(t(canWrite ? 'noteTaker' : 'viewOnly'))}</span><span class="run-meta">${icon('users')} <span class="num">${present + data.guests.length}</span></span>`}
        <button class="btn ghost" type="button" id="exitBtn">${icon('close')}${esc(t('exit'))}</button>
      </header>
      <div class="run-body">
        <nav class="run-agenda" aria-label="${esc(t('agenda'))}"><ol>${data.agenda.map((x, i) => `<li><button type="button" data-goto="${x.id}" ${x.id === it?.id ? 'aria-current="step"' : ''}><span class="agenda-no num">${i + 1}</span><span class="grow">${esc(x.title)}</span>${agendaTime(x, x.id === it?.id)}</button></li>`).join('')}</ol></nav>
        <main id="main" class="run-main">${it ? `<div class="row" style="justify-content:space-between;align-items:flex-start;gap:var(--s4)">
            <h1 class="run-h">${idx + 1}. ${esc(it.title)}</h1>
            <div class="row"><span class="item-timer num" id="itemTimer" role="timer" aria-live="off"></span><button class="btn icon-btn" type="button" id="prevItem" aria-label="${esc(t('previous'))}" ${idx <= 0 ? 'disabled' : ''}>${icon('up')}</button><button class="btn icon-btn" type="button" id="nextItem" aria-label="${esc(t('next'))}" ${idx >= data.agenda.length - 1 ? 'disabled' : ''}>${icon('down')}</button></div></div>
          ${it.is_followup ? followupCards() + `<div class="fu-extra">${itemContent(it)}</div>` : it.is_kpi ? `<div id="kpiRun">${skeleton(3)}</div><div class="fu-extra">${itemContent(it)}</div>` : itemContent(it)}` : `<p class="muted">${esc(t('noAgenda'))}</p>`}</main>
      </div><div class="sr" id="timerSay" aria-live="assertive"></div></div>`;
    lastZone = '';
    // A new agenda item fades in (a live refresh of the same item does not move).
    if (it && it.id !== drawnItem) { if (drawnItem !== undefined && motionOk()) document.getElementById('main')?.classList.add('page-enter'); drawnItem = it.id; }
    tick();
    bindRun(it);
  }
  function bindRun(it) {
    $app.querySelectorAll('[data-goto]').forEach((b) => (b.onclick = () => go(b.dataset.goto)));
    document.getElementById('prevItem')?.addEventListener('click', () => step(-1));
    document.getElementById('nextItem')?.addEventListener('click', () => step(1));
    document.getElementById('attBtn')?.addEventListener('click', () => attendanceDialog());
    document.getElementById('closeBtn')?.addEventListener('click', () => closeMeeting());
    document.getElementById('exitBtn').onclick = (e) => busy(e.currentTarget, async () => {
      window.removeEventListener('hashchange', onLeave); leaving = true;
      if (owner) await pauseTiming();
      location.hash = `#/meeting/${id}`;
    });
    bindActionCards($app, refresh);
    $app.querySelectorAll('[data-do]').forEach((b) => (b.onclick = () => review(b.dataset.id, b.dataset.do)));
    $app.querySelectorAll('[data-linked]').forEach((b) => (b.onclick = (e) => {
      e.stopPropagation();
      const a = followup.find((x) => x.id === b.dataset.linked);
      actionDialog({ projectId: data.m.project_id, meetingId: id, seriesId: data.m.series_id, agendaItemId: current, onSaved: refresh, blocIds: a.bloc_ids?.length ? a.bloc_ids : meetingBlocs(data.m),
        prefill: { description: `${t('followOn', { r: a.ref })} `, owner_id: a.owner_id, equipment: a.equipment, priority: a.priority } });
    }));
    $app.querySelectorAll('[data-fu]').forEach((c) => c.addEventListener('click', () => { focusIdx = Number(c.dataset.idx); markFocus(); }));
    if (!it) return;
    if (it.is_kpi) {
      const box = document.getElementById('kpiRun'), day = isoDate(new Date(data.m.starts_at));
      box.innerHTML = '<div id="sapRun"></div><div id="kpiRunGrid"></div>';
      if (data.m.show_sap !== false) sapPanel(document.getElementById('sapRun'), { projectId: data.m.project_id, blocIds: meetingBlocs(data.m), day, big: true }).catch(fail);
      if (!data.m.kpi_ids || data.m.kpi_ids.length) kpiGrids(document.getElementById('kpiRunGrid'), { projectId: data.m.project_id, blocIds: meetingBlocs(data.m), day, meetingId: id, kpiIds: data.m.kpi_ids, editable: canWrite, big: true, onSaved: () => setSaved() }).catch(fail);
    }
    if (!canWrite) return;
    const notes = document.getElementById('notes');
    let nt;
    notes.oninput = () => {
      setSaved(t('saving')); clearTimeout(nt);
      nt = setTimeout(async () => {
        const { error } = await sb.from('agenda_items').update({ notes: notes.value }).eq('id', it.id);
        if (error) { setSaved(t('notSaved')); fail(error); } else { it.notes = notes.value; setSaved(); }
      }, 700);
    };
    document.getElementById('runAddAct').onclick = () => actionDialog({ projectId: data.m.project_id, meetingId: id, seriesId: data.m.series_id, agendaItemId: it.id, blocIds: meetingBlocs(data.m), onSaved: refresh });
    const df = document.getElementById('decForm');
    df.onsubmit = (e) => {
      e.preventDefault();
      const v = df.elements.text.value.trim(); if (!v) return;
      busy(df.querySelector('[type=submit]'), async () => { await q(sb.from('decisions').insert({ meeting_id: id, agenda_item_id: it.id, text: v }).select('id')); await refresh(); document.querySelector('#decForm input')?.focus(); });
    };
    $app.querySelectorAll('[data-del-dec]').forEach((b) => (b.onclick = async () => { const { error } = await sb.from('decisions').delete().eq('id', b.dataset.delDec); if (error) fail(error); else refresh(); }));
  }
  function go(itemId) {
    if (itemId === current) return;
    if (!owner) { current = itemId; since = ownerSince(); focusIdx = 0; draw(); return; } // look only; the owner keeps the time
    const prev = banking();
    current = itemId; since = Date.now(); focusIdx = 0; sessionStorageSet(`run-${id}`, itemId);
    draw(); saveTiming(prev).catch(fail);
  }
  function agendaTime(x, isCurrent) {
    const act = isCurrent ? 0 : x.actual_seconds || 0;
    if (!act) return x.duration_min ? `<span class="small muted num">${x.duration_min}′</span>` : '';
    const over = x.duration_min && act > x.duration_min * 60;
    return `<span class="small num ${over ? 'ag-over' : 'muted'}" title="${esc(x.duration_min ? t('plannedActual', { p: x.duration_min, a: fmtDur(act) }) : t('actualShort', { t: fmtDur(act) }))}">${fmtDur(act)}${x.duration_min ? ` / ${x.duration_min}′` : ''}</span>`;
  }
  // Every second: item countdown (with 1-minute warning and overrun), total elapsed vs plan, expected end.
  function tick() {
    const it = itemById(current);
    const el = document.getElementById('itemTimer');
    if (el && it) {
      const used = itemSecs(it), plan = (it.duration_min || 0) * 60;
      let zone = 'free', txt = t('itemElapsed', { t: fmtDur(used) });
      if (plan) {
        const left = plan - used, warnAt = Math.min(60, plan * 0.25);
        if (left < 0) { zone = 'over'; txt = t('timeOver', { t: fmtDur(-left) }); }
        else if (left <= warnAt) { zone = 'warn'; txt = t('timeLeftWarn', { t: fmtDur(left) }); }
        else { zone = 'ok'; txt = t('timeLeft', { t: fmtDur(left) }); }
      }
      el.className = `item-timer num t-${zone}`;
      // Planned items show a ring that empties as time runs (updated in place so it moves smoothly).
      const ring = el.querySelector('.t-ring');
      if (plan && ring) { ring.querySelector('.tr-fg').setAttribute('stroke-dashoffset', (2 * Math.PI * 9 * (1 - Math.max(0, plan - used) / plan)).toFixed(2)); el.querySelector('span').textContent = txt; }
      else el.innerHTML = `${plan ? ringSvg((plan - used) / plan) : icon('clock')}<span>${esc(txt)}</span>`;
      if (zone !== lastZone) {
        if (lastZone && (zone === 'warn' || zone === 'over')) document.getElementById('timerSay').textContent = t(zone === 'warn' ? 'sayWarn' : 'sayOver', { item: it.title });
        lastZone = zone;
      }
    }
    const clock = document.querySelector('#clock span');
    if (clock) clock.textContent = fmtDur((Date.now() - started) / 1000);
    const pi = document.getElementById('planInfo');
    if (pi) {
      const planned = data.agenda.reduce((a, x) => a + (x.duration_min || 0), 0) * 60;
      if (!planned) { pi.textContent = ''; return; }
      const idx = data.agenda.findIndex((x) => x.id === current);
      const remaining = data.agenda.reduce((a, x, i) => {
        const p = (x.duration_min || 0) * 60;
        if (i < idx && x.actual_seconds) return a; // already discussed
        return a + Math.max(p - itemSecs(x), 0);  // current, next, or skipped items still to do
      }, 0);
      const end = new Date(Date.now() + remaining * 1000);
      const late = Math.round((end - (started + planned * 1000)) / 60000);
      pi.innerHTML = `<span>${esc(t('plannedTotal', { p: Math.round(planned / 60) }))}</span> · <span>${esc(t('expectedEnd', { t: fmtTime(end.toISOString()) }))}</span>${late > 0 ? ` <span class="plan-late">${esc(t('vsPlan', { n: late }))}</span>` : ''}`;
    }
  }
  function step(dir) { const i = data.agenda.findIndex((x) => x.id === current) + dir; if (i >= 0 && i < data.agenda.length) go(data.agenda[i].id); }
  function markFocus() {
    $app.querySelectorAll('.fu-card').forEach((c) => c.classList.toggle('focused', Number(c.dataset.idx) === focusIdx));
    $app.querySelector('.fu-card.focused')?.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
  }
  async function review(actionId, what) {
    const a = followup.find((x) => x.id === actionId); if (!a) return;
    if (what === 'open') return stillOpenDialog(a);
    setSaved(t('saving'));
    const { error } = await sb.rpc('update_action_status', { p_action: a.id, p_status: what, p_due: a.due_date, p_comment: '', p_meeting: id });
    if (error) { setSaved(t('notSaved')); return fail(error); }
    focusIdx = Math.min(focusIdx + 1, followup.length - 1);
    await refresh(); setSaved();
    if (what === 'done') { const card = $app.querySelector(`[data-fu="${a.id}"]`); card?.classList.add('just-done'); tickOn(card); }
  }
  function stillOpenDialog(a) {
    openDialog(`<form method="dialog" novalidate class="stack">${dialogHead(`${a.ref} · ${t('btnStillOpen')}`, esc(a.description))}
      <div class="form-grid two">
        <label class="field"><span class="lbl">${esc(t('status'))}</span><select class="input" name="status">${['open', 'in_progress', 'waiting'].map((s) => `<option value="${s}" ${a.status === s ? 'selected' : ''}>${esc(statusLabel(s))}</option>`).join('')}</select></label>
        <label class="field"><span class="lbl">${esc(t('newDue'))}</span><input class="input" type="date" name="due" value="${esc(a.due_date || '')}"></label>
      </div>
      <div class="chips">${[7, 14, 30].map((n) => `<button type="button" class="chip" data-plus="${n}">+${n} ${esc(t('days_short'))}</button>`).join('')}</div>
      <label class="field"><span class="lbl">${esc(t('comment'))} <span class="opt">(${esc(t('optional'))})</span></span><textarea class="input" name="comment" rows="2" style="min-height:64px" placeholder="${esc(t('commentPh'))}"></textarea></label>
      <div class="dialog-foot"><button class="btn" type="button" data-close>${esc(t('cancel'))}</button><button class="btn primary" type="submit">${esc(t('save'))}</button></div></form>`, (d) => {
      const f = d.querySelector('form'), el = f.elements;
      const base = () => (a.due_date && a.due_date > today() ? a.due_date : today());
      d.querySelectorAll('[data-plus]').forEach((b) => (b.onclick = () => { const x = new Date(`${base()}T12:00:00`); x.setDate(x.getDate() + Number(b.dataset.plus)); el.due.value = isoDate(x); }));
      if (!canManage(a.project_id) && !owner) el.due.disabled = true;
      f.onsubmit = (e) => {
        e.preventDefault();
        busy(f.querySelector('[type=submit]'), async () => {
          const { error } = await sb.rpc('update_action_status', { p_action: a.id, p_status: el.status.value, p_due: el.due.value || null, p_comment: el.comment.value.trim(), p_meeting: id });
          if (error) throw error;
          d.close(); focusIdx = Math.min(focusIdx + 1, followup.length - 1); await refresh();
        });
      };
      setTimeout(() => el.due.focus(), 50);
    }, 'narrow');
  }
  async function attendanceDialog() {
    const ids = invitees(data.attendance);
    const st = (uid) => data.attendance.find((a) => a.user_id === uid)?.status || '';
    openDialog(`<div class="stack" style="padding:var(--s5)">${dialogHead(t('attendance'))}
      <div class="row" style="justify-content:flex-end"><button class="btn sm" type="button" id="inviteRun">${icon('users')}${esc(t('invitePeople'))}</button></div>
      <div class="att-list">${ids.map((uid) => `<div class="att-row"><span class="grow">${esc(personName(uid))}</span><div class="seg mini" role="radiogroup" aria-label="${esc(personName(uid))}">${['present', 'absent', 'excused'].map((s) => `<label><input type="radio" name="a-${uid}" value="${s}" data-att="${uid}" ${st(uid) === s ? 'checked' : ''}><span>${esc(t(`att_${s}`))}</span></label>`).join('')}</div></div>`).join('')}</div>
      ${data.guests.length ? `<h3 style="margin-top:var(--s4)">${esc(t('guests'))}</h3><ul class="guest-list">${data.guests.map((g) => `<li>${esc(g.name)}${g.company ? ` · <span class="muted">${esc(g.company)}</span>` : ''}</li>`).join('')}</ul>` : ''}
      <div class="dialog-foot"><button class="btn primary" type="button" data-close>${esc(t('done'))}</button></div></div>`, (d) => {
      d.querySelectorAll('[data-att]').forEach((r) => (r.onchange = async () => {
        const { error } = await sb.from('attendance').upsert({ meeting_id: id, user_id: r.dataset.att, status: r.value }, { onConflict: 'meeting_id,user_id' });
        if (error) fail(error);
      }));
      d.querySelector('#inviteRun').onclick = () => { d.close(); inviteDialog(data.m, ids, async () => { await refresh(); attendanceDialog(); }); };
      d.addEventListener('close', refresh);
    });
  }
  async function closeMeeting() {
    const rv = reviewedNow();
    const left = followup.filter((a) => !rv.has(a.id)).length;
    const msg = left ? t('confirmCloseLeft', { n: left }) : t('confirmClose');
    if (!(await confirmDialog(msg, t('closeMeeting')))) return;
    window.removeEventListener('hashchange', onLeave); leaving = true;
    await pauseTiming();
    const { error } = await sb.from('meetings').update({ status: 'closed', closed_at: new Date().toISOString(), closed_by: state.profile.id, current_item_id: null, current_item_since: null }).eq('id', id);
    if (error) return fail(error);
    clearInterval(runTimer); document.removeEventListener('keydown', onKey);
    doneBurst(t('meetingClosed'));
    toast(state.settings?.email_minutes !== false && state.settings?.minutes_review !== false ? `${t('meetingClosed')} · ${t('minutesToReview')}` : t('meetingClosed')); location.hash = `#/meeting/${id}`;
  }
  function onKey(e) {
    if (!document.body.classList.contains('run-mode')) return document.removeEventListener('keydown', onKey);
    if (document.querySelector('dialog[open]') || /^(INPUT|TEXTAREA|SELECT)$/.test(e.target.tagName) || e.ctrlKey || e.metaKey || e.altKey) return;
    const it = data.agenda.find((x) => x.id === current);
    const k = e.key.toLowerCase();
    if (it?.is_followup && followup.length && canWrite) {
      if (k === 'arrowdown' || k === 'j') { e.preventDefault(); focusIdx = Math.min(focusIdx + 1, followup.length - 1); return markFocus(); }
      if (k === 'arrowup' || k === 'k') { e.preventDefault(); focusIdx = Math.max(focusIdx - 1, 0); return markFocus(); }
      const a = followup[focusIdx];
      if (k === 'd') return review(a.id, 'done');
      if (k === 'o') return review(a.id, 'open');
      if (k === 'x') return review(a.id, 'cancelled');
    }
    if (k === 'n' && it && canWrite) return document.getElementById('runAddAct')?.click();
    if (k === 'pagedown' || k === 'arrowright') { e.preventDefault(); return step(1); }
    if (k === 'pageup' || k === 'arrowleft') { e.preventDefault(); return step(-1); }
  }
  document.addEventListener('keydown', onKey);
  live(['meetings', 'agenda_items', 'attendance', 'decisions', 'actions', 'action_updates', 'meeting_guests'], refresh);
  const started = new Date(data.m.started_at || Date.now()).getTime();
  runTimer = setInterval(() => {
    if (leaving || !document.body.classList.contains('run-mode')) { clearInterval(runTimer); return; }
    tick();
  }, 1000);
  draw();
}
function sessionStorageGet(k) { try { return sessionStorage.getItem(k); } catch { return null; } }
function sessionStorageSet(k, v) { try { sessionStorage.setItem(k, v); } catch { /* ignore */ } }
