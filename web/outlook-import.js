// "Import from Outlook": reads a meeting saved from Outlook (.ics, iCalendar) or a pasted address line
// ("Name <mail>; Name <mail>") and matches the people to accounts (e-mail, then name). No library.

// Windows time-zone names used by Outlook → IANA (the common ones for JESA sites; others fall back to the VTIMEZONE block).
const WIN_TZ = {
  'Morocco Standard Time': 'Africa/Casablanca', 'Romance Standard Time': 'Europe/Paris', 'W. Europe Standard Time': 'Europe/Berlin',
  'Central Europe Standard Time': 'Europe/Budapest', 'Central European Standard Time': 'Europe/Warsaw', 'GMT Standard Time': 'Europe/London',
  'Greenwich Standard Time': 'Atlantic/Reykjavik', 'UTC': 'UTC', 'Coordinated Universal Time': 'UTC', 'W. Central Africa Standard Time': 'Africa/Lagos',
  'Arabian Standard Time': 'Asia/Dubai', 'Arab Standard Time': 'Asia/Riyadh', 'Egypt Standard Time': 'Africa/Cairo', 'E. Africa Standard Time': 'Africa/Nairobi',
  'South Africa Standard Time': 'Africa/Johannesburg', 'India Standard Time': 'Asia/Kolkata', 'Eastern Standard Time': 'America/New_York',
  'Central Standard Time': 'America/Chicago', 'Pacific Standard Time': 'America/Los_Angeles', 'Turkey Standard Time': 'Europe/Istanbul',
};

function unfold(text) { return String(text || '').replace(/\r\n/g, '\n').replace(/\n[ \t]/g, ''); }
function props(block) {
  return block.split('\n').filter(Boolean).map((line) => {
    // NAME;PARAM=a;PARAM="b:c":value — the first ':' outside quotes splits.
    let q = false, i = 0;
    for (; i < line.length; i += 1) { if (line[i] === '"') q = !q; else if (line[i] === ':' && !q) break; }
    const head = line.slice(0, i), value = line.slice(i + 1);
    const [name, ...ps] = head.match(/(?:[^;"]|"[^"]*")+/g) || [''];
    const params = {};
    ps.forEach((p) => { const k = p.indexOf('='); if (k > 0) params[p.slice(0, k).toUpperCase()] = p.slice(k + 1).replace(/^"|"$/g, ''); });
    return { name: name.toUpperCase(), params, value };
  });
}
const unescape = (s) => String(s || '').replace(/\\n/gi, '\n').replace(/\\([,;\\])/g, '$1').trim();

// Wall-clock time in an IANA zone → Date (UTC instant).
function zoned(y, mo, d, h, mi, s, tz) {
  let guess = Date.UTC(y, mo - 1, d, h, mi, s);
  for (let k = 0; k < 2; k += 1) {
    const parts = Object.fromEntries(new Intl.DateTimeFormat('en-US', { timeZone: tz, hourCycle: 'h23', year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit' })
      .formatToParts(new Date(guess)).map((p) => [p.type, p.value]));
    const asUtc = Date.UTC(+parts.year, +parts.month - 1, +parts.day, +parts.hour % 24, +parts.minute, +parts.second);
    guess += Date.UTC(y, mo - 1, d, h, mi, s) - asUtc;
  }
  return new Date(guess);
}
function readTime(p, vtz) {
  if (!p) return null;
  const m = p.value.match(/^(\d{4})(\d{2})(\d{2})(?:T(\d{2})(\d{2})(\d{2})?(Z)?)?$/);
  if (!m) return null;
  const [y, mo, d, h = 0, mi = 0, s = 0] = m.slice(1, 7).map((x) => Number(x || 0));
  if (m[7]) return new Date(Date.UTC(y, mo - 1, d, h, mi, s));
  const tzid = p.params.TZID;
  if (tzid) {
    const local = Date.UTC(y, mo - 1, d, h, mi, s);
    const z = vtz[tzid];
    if (z) return new Date(local - offsetAt(z, y, local) * 60000); // the zone as Outlook defined it in the file
    const iana = WIN_TZ[tzid] || (/^[A-Za-z]+\/[A-Za-z_]+/.test(tzid) ? tzid : null);
    if (iana) { try { return zoned(y, mo, d, h, mi, s, iana); } catch { /* unknown zone: floating */ } }
  }
  return new Date(y, mo - 1, d, h, mi, s); // floating time: as on this device
}
// Outlook / Teams add a "join" block under a line of underscores: keep only what was written above it.
function cleanDescription(s) {
  const lines = unescape(s).split('\n');
  const cut = lines.findIndex((l) => /^_{8,}/.test(l.trim()) || /^(Microsoft Teams|Réunion Microsoft Teams|Join (on your computer|the meeting))/i.test(l.trim()));
  return (cut >= 0 ? lines.slice(0, cut) : lines).join('\n').replace(/\n{3,}/g, '\n\n').trim().slice(0, 800);
}
const minutes = (off) => { const m = String(off || '').match(/^([+-])(\d{2})(\d{2})/); return m ? (m[1] === '-' ? -1 : 1) * (Number(m[2]) * 60 + Number(m[3])) : 0; };
// Wall-clock moment (as a UTC number) when a yearly rule (e.g. BYMONTH=3;BYDAY=-1SU, at DTSTART's time) fires in year y.
function ruleMoment(part, y) {
  const month = Number((part.rule.match(/BYMONTH=(\d+)/) || [])[1] || part.start.slice(4, 6));
  const t = part.start.match(/T(\d{2})(\d{2})/) || [0, '02', '00'];
  const by = part.rule.match(/BYDAY=(-?\d)?(SU|MO|TU|WE|TH|FR|SA)/);
  let day = Number(part.start.slice(6, 8)) || 1;
  if (by) {
    const wd = ['SU', 'MO', 'TU', 'WE', 'TH', 'FR', 'SA'].indexOf(by[2]), n = Number(by[1] || 1);
    if (n > 0) { const first = new Date(Date.UTC(y, month - 1, 1)).getUTCDay(); day = 1 + ((wd - first + 7) % 7) + (n - 1) * 7; }
    else { const lastD = new Date(Date.UTC(y, month, 0)).getUTCDate(), lastW = new Date(Date.UTC(y, month - 1, lastD)).getUTCDay(); day = lastD - ((lastW - wd + 7) % 7) + (n + 1) * 7; }
  }
  return Date.UTC(y, month - 1, day, Number(t[1]), Number(t[2]));
}
// Offset (minutes east of UTC) of a VTIMEZONE at a wall-clock moment.
function offsetAt(z, y, local) {
  if (!z.dst || !z.dst.rule) return z.std.to;
  const on = ruleMoment(z.dst, y), off = ruleMoment(z.std, y);
  const inDst = on < off ? local >= on && local < off : local >= on || local < off; // southern hemisphere: wraps the year
  return inDst ? z.dst.to : z.std.to;
}
const mailOf = (v) => String(v || '').replace(/^mailto:/i, '').trim().toLowerCase();

export function parseIcs(text) {
  const all = unfold(text);
  const vtz = {};
  for (const m of all.matchAll(/BEGIN:VTIMEZONE\n([\s\S]*?)END:VTIMEZONE/g)) {
    const id = (m[1].match(/^TZID:(.*)$/m) || [])[1];
    const part = (kind) => {
      const blk = (m[1].match(new RegExp(`BEGIN:${kind}\\n([\\s\\S]*?)END:${kind}`)) || [])[1];
      if (!blk) return null;
      const get = (k) => (blk.match(new RegExp(`^${k}[^:\\n]*:(.*)$`, 'm')) || [])[1]?.trim();
      return { to: minutes(get('TZOFFSETTO')), start: get('DTSTART') || '', rule: get('RRULE') || '' };
    };
    const std = part('STANDARD');
    if (id && std) vtz[id.trim()] = { std, dst: part('DAYLIGHT') };
  }
  const ev = (all.match(/BEGIN:VEVENT\n([\s\S]*?)END:VEVENT/) || [])[1];
  if (!ev) return null;
  const ps = props(ev);
  const one = (n) => ps.find((p) => p.name === n);
  const org = one('ORGANIZER');
  const people = ps.filter((p) => p.name === 'ATTENDEE').map((p) => ({
    name: unescape(p.params.CN || ''), email: mailOf(p.value), kind: (p.params.CUTYPE || 'INDIVIDUAL').toUpperCase(), optional: p.params.ROLE === 'OPT-PARTICIPANT',
  }));
  const rooms = people.filter((x) => x.kind === 'ROOM' || x.kind === 'RESOURCE');
  return {
    title: unescape(one('SUMMARY')?.value),
    start: readTime(one('DTSTART'), vtz),
    end: readTime(one('DTEND'), vtz),
    location: unescape(one('LOCATION')?.value) || rooms.map((r) => r.name).join(', '),
    description: cleanDescription(one('DESCRIPTION')?.value || ''),
    organizer: org ? { name: unescape(org.params.CN || ''), email: mailOf(org.value) } : null,
    people: people.filter((x) => x.kind !== 'ROOM' && x.kind !== 'RESOURCE'),
  };
}

// "Ali Benali <ali@x.com>; Sara <sara@y.com>, bob@z.com" (Outlook To / Cc line, or one per line)
export function parseAddresses(text) {
  const out = [];
  // Outlook separates people with ";" (names may contain commas: "Benali, Ali <ali@x.com>"); split on commas only
  // when a piece holds several addresses.
  const pieces = String(text || '').split(/[;\n]/).flatMap((x) => ((x.match(/@/g) || []).length > 1 ? x.split(',') : [x]));
  pieces.map((x) => x.trim()).filter(Boolean).forEach((part) => {
    const m = part.match(/^"?([^"<(]*?)"?\s*[<(]\s*([^>)\s]+@[^>)\s]+)\s*[>)]$/);
    if (m) out.push({ name: m[1].trim(), email: m[2].trim().toLowerCase() });
    else if (/^[^\s@<>]+@[^\s@<>]+$/.test(part)) out.push({ name: '', email: part.toLowerCase() });
    else out.push({ name: part.replace(/^"|"$/g, ''), email: '' });
  });
  return out;
}

const fold = (s) => String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/[^a-z0-9 ]+/g, ' ').replace(/\s+/g, ' ').trim();
const sorted = (s) => fold(s).split(' ').filter(Boolean).sort().join(' ');
// Outlook often writes names as "LASTNAME Firstname" or "Lastname, Firstname": sorted words match either order.
export function matchPeople(list, people) {
  const seen = new Set();
  return list.map((x) => {
    const byMail = x.email && people.find((p) => p.active !== false && (p.email || '').toLowerCase() === x.email);
    const byName = !byMail && x.name && people.find((p) => p.active !== false && sorted(p.full_name) === sorted(x.name));
    const p = byMail || byName || null;
    return { ...x, user: p };
  }).filter((x) => {
    const k = x.user ? `u:${x.user.id}` : `g:${x.email || fold(x.name)}`;
    if (!x.email && !x.name) return false;
    if (seen.has(k)) return false; seen.add(k); return true;
  });
}
