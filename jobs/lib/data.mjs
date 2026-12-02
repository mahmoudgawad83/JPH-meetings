// Meeting data for the minutes (same shape as loadMeeting + loadFollowup in web/meetings.js).
import { zonedParts } from './time.mjs';
import { sapFigures, sapName } from '../../web/mom.js';
const must = ({ data, error }) => { if (error) throw new Error(error.message); return data; };

export async function loadMeetingData(sb, id, tz = 'Africa/Casablanca') {
  const m = must(await sb.from('meetings').select('*').eq('id', id).single());
  const [agenda, attendance, decisions, raised, reviews, guests, project, series] = await Promise.all([
    sb.from('agenda_items').select('*').eq('meeting_id', id).order('position').then(must),
    sb.from('attendance').select('*').eq('meeting_id', id).then(must),
    sb.from('decisions').select('*').eq('meeting_id', id).order('created_at').then(must),
    sb.from('actions_view').select('*').eq('meeting_id', id).order('number').then(must),
    sb.from('action_updates_view').select('*').eq('meeting_id', id).order('created_at').then(must),
    sb.from('meeting_guests').select('*').eq('meeting_id', id).order('created_at').then(must),
    sb.from('projects').select('*').eq('id', m.project_id).single().then(must),
    m.series_id ? sb.from('meeting_series').select('*').eq('id', m.series_id).maybeSingle().then(must) : Promise.resolve(null),
  ]);
  // Blocs of the meeting (empty = every bloc of the project); JPH-level actions are followed up everywhere.
  // A JPH-level meeting: JPH-level actions plus the open actions of the ticked blocs of any project (none ticked = JPH only).
  const jphMeeting = Boolean(project.is_global);
  const allBlocs = jphMeeting ? [] : must(await sb.from('blocs').select('*').eq('project_id', m.project_id).order('position').order('id'));
  const blocs = m.bloc_ids?.length ? allBlocs.filter((b) => m.bloc_ids.includes(b.id)) : allBlocs.filter((b) => b.active);
  const global = must(await sb.from('projects').select('id').eq('is_global', true)).map((x) => x.id);
  // Same rule as the app: the meeting's series only (no series: the project's / blocs' actions without a series), plus JPH-level ones without a series
  // (JPH-level meetings, or a series with include_jph).
  const OPENS = ['open', 'in_progress', 'waiting'], notHere = `meeting_id.is.null,meeting_id.neq.${m.id}`;
  let own = sb.from('actions_view').select('*').in('status', OPENS).or(notHere).is('series_id', null);
  own = jphMeeting ? own.eq('is_global', false) : own.eq('project_id', m.project_id);
  if (m.bloc_ids?.length) own = own.overlaps('bloc_ids', m.bloc_ids);
  const [inSeries, open, jph, closedHere] = await Promise.all([
    m.series_id ? sb.from('actions_view').select('*').eq('series_id', m.series_id).in('status', OPENS).or(notHere).then(must) : [],
    (jphMeeting ? !m.bloc_ids?.length : m.series_id) ? [] : own.order('due_date', { ascending: true, nullsFirst: false }).order('number').then(must),
    global.length && (jphMeeting || series?.include_jph) ? sb.from('actions_view').select('*').in('project_id', global).is('series_id', null).in('status', OPENS).or(notHere).then(must) : [],
    sb.from('actions_view').select('*').eq('closed_meeting_id', m.id).order('number').then(must),
  ]);
  const seen = new Set();
  const followup = [...inSeries, ...open, ...jph, ...closedHere.filter((a) => a.meeting_id !== m.id)].filter((a) => !seen.has(a.id) && seen.add(a.id));
  // KPIs of the meeting day (in the site's time zone), per bloc when the meeting covers several
  const day = zonedParts(new Date(m.starts_at), tz).ymd;
  const hasKpi = agenda.some((x) => x.is_kpi);
  const rawKpis = hasKpi ? must(await sb.from('project_kpis').select('*').eq('project_id', m.project_id).eq('active', true).order('position'))
    .filter((k) => !m.kpi_ids || m.kpi_ids.includes(k.id)) : []; // the KPIs chosen for this meeting
  const rawValues = rawKpis.length ? must(await sb.from('kpi_values').select('*').in('kpi_id', rawKpis.map((k) => k.id)).eq('day', day)) : [];
  let kpis = rawKpis, kpiValues = rawValues.filter((v) => !blocs[0] || v.bloc_id === blocs[0].id);
  if (blocs.length > 1) {
    kpis = []; kpiValues = [];
    for (const k of rawKpis) for (const b of blocs) {
      kpis.push({ ...k, id: `${k.id}:${b.id}`, name: `${k.name} · ${b.name}` });
      const v = rawValues.find((x) => x.kpi_id === k.id && x.bloc_id === b.id); if (v) kpiValues.push({ ...v, kpi_id: `${k.id}:${b.id}` });
    }
  }
  // SAP PM figures per bloc
  let sap = [];
  if (hasKpi && m.show_sap !== false) {
    const sk = must(await sb.from('sap_kpis').select('*').eq('project_id', m.project_id).eq('active', true).order('position'));
    const from = new Date(`${day}T12:00:00Z`); from.setUTCDate(from.getUTCDate() - 7);
    const sv = sk.length && blocs.length ? must(await sb.from('sap_values').select('*').in('sap_kpi_id', sk.map((k) => k.id)).in('bloc_id', blocs.map((b) => b.id)).gte('day', from.toISOString().slice(0, 10)).lte('day', day)) : [];
    sap = blocs.map((b) => { const f = sapFigures(sk, sv, b.id, day); return { bloc: b, day: f.day, perf: f.score.performance, qual: f.score.quality, targets: { performance: project.sap_target_perf ?? 90, quality: project.sap_target_qual ?? 90 },
      off: [...f.score.performance.off, ...f.score.quality.off].map((k) => ({ k, code: k.code, name: sapName(k) })) }; }).filter((x) => x.day);
  }
  const blocLabel = !m.bloc_ids?.length ? '' : jphMeeting
    ? must(await sb.from('blocs').select('name, position, id').in('id', m.bloc_ids).order('position').order('id')).map((b) => b.name).join(', ')
    : allBlocs.length > 1 ? blocs.map((b) => b.name).join(', ') : '';
  return { m, agenda, attendance, decisions, raised, reviews, guests, project, series, followup, kpis, kpiValues, sap, blocs, blocLabel };
}
