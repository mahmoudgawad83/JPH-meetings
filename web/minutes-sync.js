// "Update actions from the Word file": reads the Action items table of a Word file made from the app's
// own minutes (Minutes › Word), compares it with the actions raised in the meeting and applies the
// changes the owner ticks. Nothing is changed without that confirmation; deleted rows are only flagged.
import { t } from './i18n.js';
import { sb, state, esc, toast, busy, openDialog, dialogHead, fmtDate, isGlobal, errText, blocsOf } from './core.js';

// ───────── Reading the .docx (a zip) without a library ─────────
async function inflateRaw(bytes) {
  const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
  return new Uint8Array(await new Response(stream).arrayBuffer());
}
export async function docxDocumentXml(buf) {
  const u8 = new Uint8Array(buf), dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
  let eocd = -1;
  for (let i = u8.length - 22; i >= Math.max(0, u8.length - 66000); i -= 1) if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  if (eocd < 0) throw new Error('NOT_DOCX');
  const count = dv.getUint16(eocd + 10, true);
  let p = dv.getUint32(eocd + 16, true);
  for (let n = 0; n < count; n += 1) {
    if (dv.getUint32(p, true) !== 0x02014b50) break;
    const method = dv.getUint16(p + 10, true), size = dv.getUint32(p + 20, true);
    const nameLen = dv.getUint16(p + 28, true), extraLen = dv.getUint16(p + 30, true), commentLen = dv.getUint16(p + 32, true);
    const local = dv.getUint32(p + 42, true);
    const name = new TextDecoder().decode(u8.subarray(p + 46, p + 46 + nameLen));
    if (name === 'word/document.xml') {
      const start = local + 30 + dv.getUint16(local + 26, true) + dv.getUint16(local + 28, true);
      const data = u8.subarray(start, start + size);
      return new TextDecoder().decode(method === 8 ? await inflateRaw(data) : data);
    }
    p += 46 + nameLen + extraLen + commentLen;
  }
  throw new Error('NOT_DOCX');
}

// ───────── The Action items table ─────────
const fold = (s) => String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/\s+/g, ' ').trim();
const HEAD = ['en', 'fr'].map((l) => ['colAction', 'colOwner', 'colDue'].map((k) => fold(t(k, {}, l))));
const cellText = (tc) => [...tc.getElementsByTagName('w:p')].map((pp) => [...pp.getElementsByTagName('w:t')].map((x) => x.textContent).join('')).join(' ').replace(/\s+/g, ' ').trim();
export function actionRows(xml) {
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  for (const tbl of doc.getElementsByTagName('w:tbl')) {
    const trs = [...tbl.getElementsByTagName('w:tr')];
    if (!trs.length) continue;
    const head = [...trs[0].getElementsByTagName('w:tc')].map((c) => fold(cellText(c)));
    if (!HEAD.some((h) => h.every((x, i) => head[i] === x))) continue;
    return trs.slice(1).map((tr) => [...tr.getElementsByTagName('w:tc')].map(cellText))
      .filter((c) => c.length >= 3 && c[0] && c[0] !== '—')
      .map(([first, owner, due]) => {
        const m = first.match(/^([A-Z][A-Z0-9]*-\d{3,})\s*[·•:–-]\s*(.*)$/s);
        return { ref: m ? m[1] : null, description: (m ? m[2] : first).trim(), owner: owner.trim(), due: due.trim() };
      });
  }
  return null; // no action table found
}

// dd/mm/yyyy (or TBD / empty) → ISO date, null, or undefined when it cannot be read.
function readDue(s) {
  const v = fold(s);
  if (!v || v === '—' || v === '-' || ['en', 'fr'].some((l) => v === fold(t('tbd', {}, l)))) return null;
  const m = v.match(/^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2}|\d{4})$/);
  if (!m) return undefined;
  const y = m[3].length === 2 ? `20${m[3]}` : m[3], mo = Number(m[2]), d = Number(m[1]);
  if (mo < 1 || mo > 12 || d < 1 || d > 31) return undefined;
  return `${y}-${String(mo).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
}
// Owner text → an account (full name, same words in any order, or username), else kept as text.
function readOwner(s) {
  const v = fold(s);
  if (!v || v === '—' || v === '-') return { owner_id: null, owner_text: '', label: '—' };
  const sorted = (x) => fold(x).split(' ').sort().join(' ');
  const p = Object.values(state.people).find((x) => x.active !== false && (fold(x.full_name) === v || sorted(x.full_name) === sorted(s) || fold(x.username) === v));
  return p ? { owner_id: p.id, owner_text: '', label: p.full_name || p.username } : { owner_id: null, owner_text: s.trim(), label: s.trim() };
}

export function diffActions(rows, raised) {
  const out = [], seen = new Set();
  for (const r of rows) {
    // No ref (a row typed in Word): an action of this meeting with the same description is that row (already created).
    const a = r.ref ? raised.find((x) => x.ref === r.ref) : raised.find((x) => !seen.has(x.id) && fold(x.description) === fold(r.description));
    if (r.ref && !a) { out.push({ kind: 'other', ref: r.ref, row: r }); continue; }
    const owner = readOwner(r.owner), due = readDue(r.due);
    if (!a) { out.push({ kind: 'new', row: r, owner, due: due ?? null, badDue: due === undefined }); continue; }
    seen.add(a.id);
    let desc = r.description;
    if (a.bloc_names && desc.endsWith(`(${a.bloc_names})`)) desc = desc.slice(0, -(a.bloc_names.length + 2)).trim();
    const ch = {};
    if (desc && desc !== a.description) ch.description = desc;
    const curOwner = a.owner_id ? state.people[a.owner_id]?.full_name || a.owner_name || '' : a.owner_text || '';
    if (fold(owner.label === '—' ? '' : owner.label) !== fold(curOwner)) ch.owner = owner;
    if (due !== undefined && (due || null) !== (a.due_date || null)) ch.due = due;
    if (Object.keys(ch).length || due === undefined) out.push({ kind: 'update', a, ch, badDue: due === undefined, rawDue: r.due });
  }
  raised.filter((a) => !seen.has(a.id)).forEach((a) => out.push({ kind: 'missing', a }));
  return out;
}

// ───────── Preview and apply ─────────
export async function syncActionsDialog({ m, raised, buf, onDone }) {
  let rows;
  try { rows = actionRows(await docxDocumentXml(buf)); } catch { rows = null; }
  if (!rows) return toast(t('syncNoTable'), true);
  const changes = diffActions(rows, raised);
  const doable = changes.filter((c) => c.kind === 'new' || (c.kind === 'update' && Object.keys(c.ch).length));
  if (!doable.length && !changes.some((c) => c.kind !== 'missing')) return toast(t('syncNothing'));
  const dueTxt = (d) => (d ? fmtDate(d) : t('tbd'));
  const li = (c, i) => {
    if (c.kind === 'new') return `<label class="check sync-row"><input type="checkbox" name="sync" value="${i}" checked><span><span class="badge sync-new">${esc(t('syncNew'))}</span> <strong>${esc(c.row.description)}</strong><br><span class="small muted">${esc(t('owner'))}: ${esc(c.owner.label)}${c.owner.owner_id ? '' : c.owner.owner_text ? ` (${esc(t('syncAsText'))})` : ''} · ${esc(t('due'))}: ${esc(dueTxt(c.due))}${c.badDue ? ` · ${esc(t('syncBadDue', { d: c.row.due }))}` : ''}</span></span></label>`;
    if (c.kind === 'update') {
      const parts = [
        c.ch.description !== undefined ? `${esc(t('description'))}: <s>${esc(c.a.description)}</s> → <strong>${esc(c.ch.description)}</strong>` : '',
        c.ch.owner ? `${esc(t('owner'))}: <s>${esc(c.a.owner_name || '—')}</s> → <strong>${esc(c.ch.owner.label)}</strong>${c.ch.owner.owner_id || !c.ch.owner.owner_text ? '' : ` (${esc(t('syncAsText'))})`}` : '',
        c.ch.due !== undefined ? `${esc(t('due'))}: <s>${esc(dueTxt(c.a.due_date))}</s> → <strong>${esc(dueTxt(c.ch.due))}</strong>` : '',
        c.badDue ? `<span class="muted">${esc(t('syncBadDue', { d: c.rawDue }))}</span>` : '',
      ].filter(Boolean);
      return Object.keys(c.ch).length
        ? `<label class="check sync-row"><input type="checkbox" name="sync" value="${i}" checked><span><span class="ref">${esc(c.a.ref)}</span><br><span class="small">${parts.join('<br>')}</span></span></label>`
        : `<p class="small sync-row"><span class="ref">${esc(c.a.ref)}</span> ${parts.join(' ')}</p>`;
    }
    if (c.kind === 'missing') return `<p class="small muted sync-row"><span class="ref">${esc(c.a.ref)}</span> ${esc(t('syncMissing'))}</p>`;
    return `<p class="small muted sync-row"><span class="ref">${esc(c.ref)}</span> ${esc(t('syncOther'))}</p>`;
  };
  openDialog(`<form method="dialog" novalidate class="stack">${dialogHead(t('syncTitle'), esc(m.title))}
    <p class="small muted" style="margin:0">${esc(doable.length ? t('syncIntro', { n: doable.length }) : t('syncNothing'))}</p>
    <div class="stack-sm sync-list">${changes.map(li).join('')}</div>
    <div class="dialog-foot"><button class="btn" type="button" data-close>${esc(doable.length ? t('cancel') : t('close'))}</button>${doable.length ? `<button class="btn primary" type="submit">${esc(t('syncApply'))}</button>` : ''}</div></form>`, (d) => {
    const f = d.querySelector('form');
    f.onsubmit = (e) => {
      e.preventDefault();
      const picked = [...f.querySelectorAll('[name=sync]:checked')].map((x) => changes[Number(x.value)]);
      if (!picked.length) { d.close(); return; }
      busy(f.querySelector('[type=submit]'), async () => {
        let ok = 0; const errs = [];
        const blocIds = isGlobal(m.project_id) ? [] : (m.bloc_ids?.length ? m.bloc_ids : blocsOf(m.project_id).map((b) => b.id));
        for (const c of picked) {
          try {
            if (c.kind === 'new') {
              const { error } = await sb.from('actions').insert({ project_id: m.project_id, meeting_id: m.id, series_id: m.series_id || null, description: c.row.description,
                owner_id: c.owner.owner_id, owner_text: c.owner.owner_text, due_date: c.due, priority: 'medium', bloc_ids: blocIds, equipment: '' });
              if (error) throw error;
            } else {
              const row = {};
              if (c.ch.description !== undefined) row.description = c.ch.description;
              if (c.ch.owner) Object.assign(row, { owner_id: c.ch.owner.owner_id, owner_text: c.ch.owner.owner_text });
              if (Object.keys(row).length) { const { error } = await sb.from('actions').update(row).eq('id', c.a.id); if (error) throw error; }
              if (c.ch.due !== undefined) {
                const { error } = await sb.rpc('update_action_status', { p_action: c.a.id, p_status: c.a.status, p_due: c.ch.due, p_comment: t('syncComment'), p_meeting: m.id });
                if (error) throw error;
              }
            }
            ok += 1;
          } catch (err) { errs.push(`${c.a?.ref || c.row.description.slice(0, 40)}: ${errText(err)}`); }
        }
        d.close();
        if (errs.length) toast(`${t('syncDone', { n: ok })} · ${errs.join(' · ')}`, true); else toast(t('syncDone', { n: ok }));
        onDone?.();
      });
    };
  }, 'wide');
}
