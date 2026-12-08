// "Add to calendar": iCalendar (.ics) files that Outlook, Google Calendar and phones open.
// One meeting, a list of meetings (my upcoming ones), or a series as a recurring entry.
import { t } from './i18n.js';
import { saveBlob, slug, nextMonthly } from './core.js';

const pad = (n) => String(n).padStart(2, '0');
const utc = (d) => `${d.getUTCFullYear()}${pad(d.getUTCMonth() + 1)}${pad(d.getUTCDate())}T${pad(d.getUTCHours())}${pad(d.getUTCMinutes())}00Z`;
const local = (d) => `${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}T${pad(d.getHours())}${pad(d.getMinutes())}00`;
const text = (s) => String(s ?? '').replace(/\\/g, '\\\\').replace(/;/g, '\\;').replace(/,/g, '\\,').replace(/\r?\n/g, '\\n');
// Lines longer than 75 bytes are folded (continuation lines start with a space).
function fold(line) {
  const out = []; let cur = '';
  for (const ch of line) {
    if (new TextEncoder().encode(cur + ch).length > (out.length ? 74 : 75)) { out.push(cur); cur = ''; }
    cur += ch;
  }
  out.push(cur);
  return out.join('\r\n ');
}
const appUrl = () => location.href.split('#')[0];

function calendar(events) {
  const lines = ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//JESA AM BU Meetings//EN', 'CALSCALE:GREGORIAN', 'METHOD:PUBLISH', ...events.flat(), 'END:VCALENDAR'];
  return lines.map(fold).join('\r\n') + '\r\n';
}
function meetingEvent(m, minutes, agenda = []) {
  const start = new Date(m.starts_at), end = new Date(start.getTime() + (minutes || 60) * 60000);
  const desc = [m.objective || '', agenda.length ? `${t('agenda')}:\n${agenda.map((a, i) => `${i + 1}. ${a.title}${a.duration_min ? ` (${a.duration_min} min)` : ''}`).join('\n')}` : '', `${appUrl()}#/meeting/${m.id}`].filter(Boolean).join('\n\n');
  return ['BEGIN:VEVENT', `UID:meeting-${m.id}@jesa-ambu-meetings`, `DTSTAMP:${utc(new Date())}`, `DTSTART:${utc(start)}`, `DTEND:${utc(end)}`,
    `SUMMARY:${text(m.title)}`, ...(m.location ? [`LOCATION:${text(m.location)}`] : []), `DESCRIPTION:${text(desc)}`, `URL:${appUrl()}#/meeting/${m.id}`,
    'STATUS:CONFIRMED', 'END:VEVENT'];
}
const download = (ics, name) => saveBlob(new Blob([ics], { type: 'text/calendar;charset=utf-8' }), `${slug(name) || 'meeting'}.ics`);

// One meeting; the length is the agenda's planned minutes (60 if none).
export function meetingIcs(m, agenda = []) {
  const minutes = agenda.reduce((s, a) => s + (a.duration_min || 0), 0);
  download(calendar([meetingEvent(m, minutes, agenda)]), `${m.title} ${String(m.starts_at).slice(0, 10)}`);
}
// Several meetings (each 60 min unless `minutesOf` says otherwise).
export function meetingsIcs(list, name, minutesOf = () => 60) {
  download(calendar(list.map((m) => meetingEvent(m, minutesOf(m)))), name);
}
// A series as a recurring entry: daily = Monday to Friday, weekly = the weekday of `from`, monthly = its monthly_rule; ad hoc has no rule.
export function seriesIcs(s, from = new Date()) {
  const [h, mi] = String(s.default_time || '08:30').split(':').map(Number);
  const start = new Date(from); start.setHours(h, mi || 0, 0, 0);
  if (start < new Date()) start.setDate(start.getDate() + 1); // today's slot already passed: start with the next one
  if (s.recurrence === 'daily') { while ([0, 6].includes(start.getDay())) start.setDate(start.getDate() + 1); }
  const monthly = s.recurrence === 'monthly' && nextMonthly(s.monthly_rule, start);
  if (monthly) start.setFullYear(monthly.getFullYear(), monthly.getMonth(), monthly.getDate());
  const minutes = (s.agenda_template || []).reduce((n, a) => n + (a.duration_min || 0), 0) + 10 + (s.include_kpis ? 10 : 0); // + follow-up (+ HSE / KPIs)
  const end = new Date(start.getTime() + Math.max(minutes, 30) * 60000);
  const days = ['SU', 'MO', 'TU', 'WE', 'TH', 'FR', 'SA'];
  const mr = s.monthly_rule || '';
  const rule = s.recurrence === 'daily' ? 'RRULE:FREQ=WEEKLY;BYDAY=MO,TU,WE,TH,FR' : s.recurrence === 'weekly' ? `RRULE:FREQ=WEEKLY;BYDAY=${days[start.getDay()]}`
    : monthly ? `RRULE:FREQ=MONTHLY;${mr[0] === 'd' ? `BYMONTHDAY=${mr === 'dL' ? -1 : mr.slice(1)}` : `BYDAY=${mr[1] === 'L' ? -1 : mr[1]}${days[Number(mr.slice(3)) % 7]}`}` : null;
  const desc = [s.default_objective || '', (s.agenda_template || []).length ? `${t('agenda')}:\n${s.agenda_template.map((a, i) => `${i + 1}. ${a.title}${a.duration_min ? ` (${a.duration_min} min)` : ''}`).join('\n')}` : '', `${appUrl()}#/meetings`].filter(Boolean).join('\n\n');
  // Floating local time: the series' time stays the same in the reader's own time zone.
  const ev = ['BEGIN:VEVENT', `UID:series-${s.id}@jesa-ambu-meetings`, `DTSTAMP:${utc(new Date())}`, `DTSTART:${local(start)}`, `DTEND:${local(end)}`,
    ...(rule ? [rule] : []), `SUMMARY:${text(s.name)}`, ...(s.default_location ? [`LOCATION:${text(s.default_location)}`] : []), `DESCRIPTION:${text(desc)}`, 'END:VEVENT'];
  download(calendar([ev]), s.name);
}
