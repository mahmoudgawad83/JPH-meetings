// Meeting data for the minutes (same shape as loadMeeting + loadFollowup in web/meetings.js).
import { zonedParts } from './time.mjs';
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
  const [open, closedHere] = await Promise.all([
    sb.from('actions_view').select('*').eq('project_id', m.project_id).in('status', ['open', 'in_progress', 'waiting'])
      .or(`meeting_id.is.null,meeting_id.neq.${m.id}`).order('due_date', { ascending: true, nullsFirst: false }).order('number').then(must),
    sb.from('actions_view').select('*').eq('closed_meeting_id', m.id).order('number').then(must),
  ]);
  const followup = [...open, ...closedHere.filter((a) => a.meeting_id !== m.id)];
  // KPIs of the meeting day (in the site's time zone)
  const kpis = agenda.some((x) => x.is_kpi) ? must(await sb.from('project_kpis').select('*').eq('project_id', m.project_id).eq('active', true).order('position')) : [];
  const day = zonedParts(new Date(m.starts_at), tz).ymd;
  const kpiValues = kpis.length ? must(await sb.from('kpi_values').select('*').in('kpi_id', kpis.map((k) => k.id)).eq('day', day)) : [];
  return { m, agenda, attendance, decisions, raised, reviews, guests, project, series, followup, kpis, kpiValues };
}
