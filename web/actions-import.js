// Actions › Import actions: an existing action tracker (Excel) brought into one project (or the JPH level).
// Columns are recognised by their header (English or French): action / description, owner ("Action by"), due date, status,
// closing date, meeting date, MOM ref, remarks, priority, equipment. Owners are matched to accounts by name, username or
// e-mail; anything else (shared owners, people without an account) is kept as the owner text. Each action keeps its dates:
// raised on = meeting date, closed on = closing date. Nothing is saved before the preview is confirmed.
import { t } from './i18n.js';
import {
  sb, state, icon, esc, toast, busy, q, openDialog, dialogHead, loadScript, errText, canManage, managedProjects, globalProject,
  isGlobal, blocsOf, blocChecks, readBlocs, projectLabel, statusBadge, fmtDate, seriesFor, seriesLabel,
} from './core.js';

const EXCELJS = 'https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js';
const norm = (s) => String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
const key = (s) => norm(s).split(' ').filter(Boolean).sort().join(' '); // "ECHKOUNDI NADA" = "Nada Echkoundi"
const proper = (s) => String(s).trim().toLowerCase().replace(/(^|[\s'-])(\p{L})/gu, (m, a, b) => a + b.toUpperCase());

// Header synonyms (the longest one that starts the header wins: "action by" beats "action").
const COLS = {
  description: ['action needed', 'action description', 'description', 'action', 'actions', 'action a mener', 'libelle', 'sujet'],
  owner: ['action by', 'owner', 'responsible', 'responsable', 'pilote', 'porteur', 'by'],
  due: ['due date', 'due', 'deadline', 'echeance', 'date limite', 'date prevue'],
  status: ['status', 'statut', 'etat'],
  closed: ['closed on', 'action closure date', 'closure date', 'date de cloture', 'cloture le', 'closed date'],
  raised: ['meeting date', 'raised on', 'date de reunion', 'date reunion', 'date ouverture', 'opened on'],
  ref: ['mom ref', 'mom reference', 'ref mom', 'reference'],
  remarks: ['remarks', 'remark', 'comments', 'comment', 'commentaires', 'commentaire', 'remarques'],
  priority: ['priority', 'priorite'],
  equipment: ['equipment', 'equipement', 'functional location', 'poste technique', 'tag'],
};
const STATUS = [
  [/^(closed?|done|completed?|ferme|fermee|cloture|clotured|realise|realisee|termine|terminee)$/, 'done'],
  [/^(cancell?ed|annule|annulee)$/, 'cancelled'],
  [/^(stand ?by|on hold|hold|waiting|en attente|attente|bloque|blocked)/, 'waiting'],
  [/^(in progress|ongoing|en cours)$/, 'in_progress'],
  [/^(open|ouvert|ouverte|new|nouveau|a faire|to do|todo)$/, 'open'],
];
const PRIO = { low: 'low', faible: 'low', basse: 'low', medium: 'medium', moyenne: 'medium', normal: 'medium', high: 'high', haute: 'high', elevee: 'high', critical: 'critical', critique: 'critical', urgent: 'critical' };

function cellValue(c) {
  let v = c?.value;
  if (v && typeof v === 'object' && !(v instanceof Date)) v = 'result' in v ? v.result : v.richText ? v.richText.map((r) => r.text).join('') : v.text ?? null;
  return v;
}
const textOf = (c) => { const v = cellValue(c); return v instanceof Date ? v.toISOString().slice(0, 10) : String(v ?? '').trim(); };
// Excel dates come as Date (UTC midnight) or as text like 06/01/2026 or 2026-01-06; anything else (e.g. "Stand By") = no date.
function dateOf(c) {
  const v = cellValue(c);
  if (v instanceof Date && !Number.isNaN(v.getTime())) return v.toISOString().slice(0, 10);
  if (typeof v === 'number' && v > 20000 && v < 80000) return new Date(Math.round((v - 25569) * 86400000)).toISOString().slice(0, 10);
  const s = String(v ?? '').trim();
  let m = s.match(/^(\d{4})-(\d{2})-(\d{2})/); if (m) return `${m[1]}-${m[2]}-${m[3]}`;
  m = s.match(/^(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})$/); if (m) return `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`;
  return null;
}

function parseTracker(wb, people) {
  let best = null;
  wb.eachSheet((ws) => {
    for (let r = 1; r <= Math.min(ws.rowCount, 20); r++) {
      const map = {};
      ws.getRow(r).eachCell((c, ci) => {
        const h = norm(textOf(c)); if (!h) return;
        let pick = null, len = 0;
        for (const [k, syns] of Object.entries(COLS)) for (const s of syns) if ((h === s || h.startsWith(`${s} `)) && s.length > len && !map[k]) { pick = k; len = s.length; }
        if (pick) map[pick] = ci;
      });
      if (map.description && Object.keys(map).length >= 2 && (!best || Object.keys(map).length > Object.keys(best.map).length)) best = { ws, header: r, map };
    }
  });
  if (!best) return null;
  const { ws, header, map } = best;
  const byKey = new Map(), byLogin = new Map();
  for (const u of people) { if (u.full_name) byKey.set(key(u.full_name), u); byLogin.set(u.username, u); if (u.email) byLogin.set(u.email.toLowerCase(), u); }
  const findPerson = (name) => byKey.get(key(name)) || byLogin.get(name.trim().toLowerCase()) || null;
  const rows = [];
  for (let r = header + 1; r <= ws.rowCount; r++) {
    const row = ws.getRow(r);
    const get = (k) => (map[k] ? row.getCell(map[k]) : null);
    const description = textOf(get('description')).replace(/\s+/g, ' ');
    if (!description) continue;
    const rawStatus = norm(textOf(get('status')));
    const dueRaw = textOf(get('due'));
    let status = STATUS.find(([re]) => re.test(rawStatus))?.[1] || null;
    const due = dateOf(get('due'));
    const notes = [];
    if (!due && dueRaw && !/^\d/.test(dueRaw)) { notes.push(dueRaw); if (!status || status === 'open') status = STATUS.find(([re]) => re.test(norm(dueRaw)))?.[1] || status; }
    if (!status) status = 'open';
    const ownerRaw = textOf(get('owner'));
    const names = ownerRaw.split(/\s*(?:\/|,|;|&|\+|\bet\b|\band\b)\s*/i).map((x) => x.trim()).filter(Boolean);
    const one = names.length === 1 ? findPerson(names[0]) : null;
    const raised = dateOf(get('raised'));
    const closed = dateOf(get('closed'));
    rows.push({
      line: r, description, status, due, raised, closed, ref: textOf(get('ref')), remarks: textOf(get('remarks')), equipment: textOf(get('equipment')),
      priority: PRIO[norm(textOf(get('priority')))] || 'medium', ownerRaw, owner: one, ownerText: one ? '' : names.map((n) => (findPerson(n)?.full_name || proper(n))).join(' / '), notes,
    });
  }
  return { rows, sheet: ws.name, columns: Object.keys(map) };
}

export async function importActionsDialog(onDone) {
  const G = globalProject();
  const projects = [...managedProjects(), ...(G && canManage(G.id) ? [G] : [])];
  if (!projects.length) return toast(t('NOT_ALLOWED'), true);
  let parsed = null, existing = new Set();
  let pid = projects[0].id;
  openDialog(`<form method="dialog" novalidate class="stack">${dialogHead(t('actImpTitle'))}
    <div class="info">${icon('info')}<p class="small">${esc(t('actImpHelp'))}</p></div>
    <div class="form-grid two">
      <label class="field"><span class="lbl">${esc(t('project'))}</span><select class="input" name="project_id">${projects.map((p) => `<option value="${p.id}">${esc(projectLabel(p))}</option>`).join('')}</select></label>
      <label class="field"><span class="lbl">${esc(t('sapFile'))}</span><input class="input" type="file" name="file" accept=".xlsx"></label>
    </div>
    <label class="field"><span class="lbl">${esc(t('seriesOne'))}</span><select class="input" name="series_id"></select><span class="hint">${esc(t('actImpSeriesHint'))}</span></label>
    <div id="aiBlocs"></div>
    <div id="aiPreview"></div>
    <div class="dialog-foot"><button class="btn" type="button" data-close>${esc(t('cancel'))}</button><button class="btn primary" type="submit" disabled>${esc(t('impRun'))}</button></div></form>`, (d) => {
    const f = d.querySelector('form'), el = f.elements, box = d.querySelector('#aiPreview'), go = f.querySelector('[type=submit]');
    const drawSeries = () => { el.series_id.innerHTML = [['', t('noSeriesAction')], ...seriesFor(pid).map((x) => [x.id, seriesLabel(x)])].map(([v, l]) => `<option value="${v}">${esc(l)}</option>`).join(''); };
    drawSeries();
    const drawBlocs = () => { d.querySelector('#aiBlocs').innerHTML = isGlobal(pid) ? `<p class="small muted">${esc(t('jphLevelHint'))}</p>` : blocChecks(pid, blocsOf(pid).map((b) => b.id)); };
    drawBlocs();
    const loadExisting = async () => {
      const rows = await q(sb.from('actions').select('description, created_at').eq('project_id', pid).limit(5000));
      existing = new Set(rows.map((a) => `${norm(a.description)}|${String(a.created_at).slice(0, 10)}`));
    };
    const plan = () => parsed.rows.map((r) => ({ ...r, dup: existing.has(`${norm(r.description)}|${r.raised || ''}`) }));
    const draw = () => {
      const rows = plan(), todo = rows.filter((r) => !r.dup);
      const n = (s) => todo.filter((r) => r.status === s).length;
      const owners = new Map();
      for (const r of todo) { const k = r.owner ? `u:${r.owner.id}` : `t:${r.ownerText}`; const o = owners.get(k) || { r, n: 0 }; o.n++; owners.set(k, o); }
      const ownerList = [...owners.values()].sort((a, b) => b.n - a.n);
      box.innerHTML = `<div class="stack-sm">
        <p class="small">${esc(t('actImpFound', { n: rows.length, s: parsed.sheet }))} · <b>${todo.length}</b> ${esc(t('impToCreate'))}${rows.length - todo.length ? ` · ${rows.length - todo.length} ${esc(t('actImpDup'))}` : ''}</p>
        <p class="small">${['open', 'in_progress', 'waiting', 'done', 'cancelled'].filter((s) => n(s)).map((s) => `${statusBadge({ status: s })} <b>${n(s)}</b>`).join(' &nbsp; ')}</p>
        <details><summary class="small"><b>${esc(t('actImpOwners', { n: ownerList.length }))}</b> · ${esc(t('actImpOwnersMatched', { n: ownerList.filter((o) => o.r.owner).length }))}</summary>
          <div class="table-wrap" style="max-height:220px;overflow:auto"><table class="table"><thead><tr><th>${esc(t('actImpInFile'))}</th><th>${esc(t('owner'))}</th><th class="num">${esc(t('actions'))}</th></tr></thead><tbody>
          ${ownerList.map((o) => `<tr><td class="small">${esc(o.r.ownerRaw || '—')}</td><td>${o.r.owner ? `${icon('check')} <b>${esc(o.r.owner.full_name || o.r.owner.username)}</b>` : o.r.ownerText ? `<span class="muted">${esc(o.r.ownerText)}</span> <span class="small muted">(${esc(t('actImpAsText'))})</span>` : `<span class="muted">${esc(t('unassigned'))}</span>`}</td><td class="num">${o.n}</td></tr>`).join('')}
          </tbody></table></div></details>
        <div class="table-wrap" style="max-height:320px;overflow:auto"><table class="table"><thead><tr><th>#</th><th>${esc(t('description'))}</th><th>${esc(t('owner'))}</th><th>${esc(t('actImpRaised'))}</th><th>${esc(t('due'))}</th><th>${esc(t('status'))}</th></tr></thead><tbody>
          ${rows.map((r) => `<tr${r.dup ? ' class="muted"' : ''}><td class="num small">${r.line}</td><td class="small">${esc(r.description)}${r.notes.length ? `<span class="small muted" style="display:block">${esc(r.notes.join(' · '))}</span>` : ''}</td>
            <td class="small">${esc(r.owner ? r.owner.full_name : r.ownerText || '—')}</td><td class="small nowrap">${esc(r.raised ? fmtDate(r.raised) : '—')}${r.ref ? ` · ${esc(r.ref)}` : ''}</td><td class="small nowrap">${esc(r.due ? fmtDate(r.due) : 'TBD')}</td>
            <td>${r.dup ? `<span class="badge off">${esc(t('actImpDupShort'))}</span>` : statusBadge({ status: r.status })}${r.closed && ['done', 'cancelled'].includes(r.status) ? `<span class="small muted" style="display:block">${esc(fmtDate(r.closed))}</span>` : ''}</td></tr>`).join('')}
          </tbody></table></div></div>`;
      go.disabled = !todo.length;
      go.textContent = t('actImpRun', { n: todo.length });
    };
    const read = () => busy(go, async () => {
      const file = el.file.files[0]; if (!file) return;
      await loadScript(EXCELJS);
      const wb = new window.ExcelJS.Workbook();
      try { await wb.xlsx.load(await file.arrayBuffer()); } catch { box.innerHTML = `<p class="err-box">${esc(t('sapBadFile'))}</p>`; return; }
      const people = Object.values(state.people);
      parsed = parseTracker(wb, people);
      if (!parsed || !parsed.rows.length) { box.innerHTML = `<p class="err-box">${esc(t('actImpNoRows'))}</p>`; parsed = null; go.disabled = true; return; }
      await loadExisting();
    }, t('sapReading')).then(() => { if (parsed) draw(); else go.disabled = true; }); // busy() restores the button: draw after
    el.file.onchange = read;
    el.project_id.onchange = async () => { pid = Number(el.project_id.value); drawBlocs(); drawSeries(); if (parsed) { await loadExisting(); draw(); } };
    f.onsubmit = (e) => {
      e.preventDefault();
      if (!parsed) return;
      const blocIds = isGlobal(pid) ? [] : readBlocs(f);
      if (!isGlobal(pid) && !blocIds.length) return toast(t('BLOC_REQUIRED'), true);
      const todo = plan().filter((r) => !r.dup);
      busy(go, async () => {
        let done = 0;
        for (let i = 0; i < todo.length; i += 50) {
          const chunk = todo.slice(i, i + 50);
          go.textContent = t('impProgress', { n: Math.min(i + 50, todo.length), total: todo.length });
          // Every row carries the same fields (PostgREST bulk insert).
          const ins = chunk.map((r) => ({
            project_id: pid, description: r.description, owner_id: r.owner?.id || null, owner_text: r.owner ? '' : r.ownerText, due_date: r.due,
            priority: r.priority, status: r.status, equipment: r.equipment, bloc_ids: blocIds, series_id: el.series_id.value ? Number(el.series_id.value) : null,
            created_at: r.raised ? `${r.raised}T08:00:00Z` : new Date().toISOString(),
            closed_at: ['done', 'cancelled'].includes(r.status) ? `${r.closed || r.due || r.raised || new Date().toISOString().slice(0, 10)}T12:00:00Z` : null,
          }));
          const saved = await q(sb.from('actions').insert(ins).select('id'));
          // Where it came from, kept in each action's history.
          const notes = chunk.map((r, k) => ({ action_id: saved[k]?.id, comment: [t('actImpFrom', { f: parsed.fileName || parsed.sheet }), r.ref, r.raised ? t('actImpMeeting', { d: fmtDate(r.raised) }) : '', ...r.notes, r.remarks].filter(Boolean).join(' · ') }))
            .filter((x) => x.action_id);
          if (notes.length) await q(sb.from('action_updates').insert(notes).select('id'));
          done += saved.length;
        }
        d.close(); toast(t('actImpDone', { n: done })); onDone?.();
      }, t('saving'));
    };
  }, 'xwide');
}
