// Exports: action plan (Excel, CSV, PDF, Word) and meeting minutes (PDF, Word).
// Libraries are loaded on demand from jsDelivr, only when someone exports.
import { t, getLang } from './i18n.js';
import {
  fmtDur, loadScript, saveBlob, fileStamp, slug, fmtDate, fmtDateLong, fmtTime, fmtDateTime, today, daysLate,
  statusLabel, prioLabel, personName, state,
} from './core.js';

const LIB = {
  exceljs: 'https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js',
  jspdf: 'https://cdn.jsdelivr.net/npm/jspdf@2.5.2/dist/jspdf.umd.min.js',
  autotable: 'https://cdn.jsdelivr.net/npm/jspdf-autotable@3.8.4/dist/jspdf.plugin.autotable.min.js',
  docx: 'https://cdn.jsdelivr.net/npm/docx@8.5.0/+esm',
};
const NAVY = '253C8D', TEXT2 = '475569', BORDER = 'E2E8F0', STRIPE = 'F8FAFC';
// Status fills from design-system/MASTER.md §2
const ST_FILL = { open: ['E2E8F0', '334155'], in_progress: ['DBEAFE', '1E40AF'], done: ['D1FAE5', '065F46'], cancelled: ['F1F5F9', '64748B'] };
const LATE = ['FFEDD5', '9A3412'];
const PR_FILL = { low: ['E2E8F0', '334155'], medium: ['FEF3C7', '92400E'], high: ['FFEDD5', '9A3412'], critical: ['FEE2E2', '991B1B'] };
const hex = (h) => [parseInt(h.slice(0, 2), 16), parseInt(h.slice(2, 4), 16), parseInt(h.slice(4, 6), 16)];

const isLate = (a) => a.overdue ?? (['open', 'in_progress'].includes(a.status) && a.due_date && a.due_date < today());
const statusText = (a) => statusLabel(a.status) + (isLate(a) ? ` · ${t('lateBy', { n: daysLate(a.due_date) })}` : '');
const sapText = (a) => (a.type === 'sap' ? `SAP${a.sap_state ? ` · ${t(`sap_${a.sap_state}`)}` : ''}${a.sap_number ? ` · ${a.sap_number}` : ''}` : t('typeInternal'));

function columns() {
  return [
    { key: 'ref', h: t('ref'), w: 12, v: (a) => a.ref },
    { key: 'project', h: t('project'), w: 10, v: (a) => a.project_code || '' },
    { key: 'description', h: t('description'), w: 60, v: (a) => a.description },
    { key: 'equipment', h: t('equipment'), w: 18, v: (a) => a.equipment || '' },
    { key: 'owner', h: t('owner'), w: 20, v: (a) => a.owner_name || '' },
    { key: 'due', h: t('due'), w: 12, v: (a) => a.due_date || '' },
    { key: 'priority', h: t('priority'), w: 11, v: (a) => prioLabel(a.priority) },
    { key: 'status', h: t('status'), w: 18, v: (a) => statusText(a) },
    { key: 'type', h: t('type'), w: 18, v: (a) => sapText(a) },
    { key: 'raised', h: t('raisedIn'), w: 26, v: (a) => (a.meeting_title ? `${a.meeting_title} (${fmtDate(a.meeting_date)})` : '') },
    { key: 'created', h: t('createdOn'), w: 12, v: (a) => (a.created_at || '').slice(0, 10) },
    { key: 'closed', h: t('closedOn'), w: 12, v: (a) => (a.closed_at || '').slice(0, 10) },
  ];
}
const baseName = (what) => `${slug(t('appName'))}_${slug(what)}_${fileStamp()}`;

let logoCache;
async function logoDataUrl() {
  if (logoCache !== undefined) return logoCache;
  try {
    const blob = await (await fetch('brand/jesa-logo.png')).blob();
    logoCache = await new Promise((r) => { const fr = new FileReader(); fr.onload = () => r(fr.result); fr.readAsDataURL(blob); });
  } catch { logoCache = null; }
  return logoCache;
}
async function logoBytes() {
  try { return new Uint8Array(await (await fetch('brand/jesa-logo.png')).arrayBuffer()); } catch { return null; }
}

// ───────── Action plan ─────────
export async function exportActions(rows, fmt, filters = []) {
  const title = t('actionPlan');
  const meta = [`${t('generatedOn')} ${fmtDateTime(new Date().toISOString())} · ${state.profile?.full_name || ''}`, filters.length ? `${t('filtersOn')}: ${filters.join(' · ')}` : t('noFilters'), t('nActions', { n: rows.length })];
  if (fmt === 'csv') return actionsCsv(rows);
  if (fmt === 'xlsx') return actionsXlsx(rows, title, meta);
  if (fmt === 'pdf') return actionsPdf(rows, title, meta);
  if (fmt === 'docx') return actionsDocx(rows, title, meta);
  throw new Error(`Unknown format ${fmt}`);
}

function actionsCsv(rows) {
  const cols = columns();
  const cell = (v) => { const s = String(v ?? ''); return /[;"\n\r]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s; };
  const lines = [cols.map((c) => cell(c.h)).join(';'), ...rows.map((a) => cols.map((c) => cell(c.v(a))).join(';'))];
  saveBlob(new Blob(['﻿' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8' }), `${baseName(t('actionPlan'))}.csv`);
}

async function actionsXlsx(rows, title, meta) {
  await loadScript(LIB.exceljs);
  const wb = new window.ExcelJS.Workbook();
  wb.creator = t('appName'); wb.created = new Date();
  const ws = wb.addWorksheet(t('actions'), { views: [{ state: 'frozen', ySplit: 5 }], pageSetup: { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, paperSize: 9 } });
  const cols = columns();
  ws.columns = cols.map((c) => ({ key: c.key, width: c.w }));
  ws.mergeCells(1, 1, 1, cols.length);
  Object.assign(ws.getCell(1, 1), { value: title });
  ws.getCell(1, 1).font = { bold: true, size: 16, color: { argb: `FF${NAVY}` } };
  meta.forEach((m, i) => { ws.mergeCells(2 + i, 1, 2 + i, cols.length); ws.getCell(2 + i, 1).value = m; ws.getCell(2 + i, 1).font = { size: 10, color: { argb: `FF${TEXT2}` } }; });
  const hr = ws.getRow(5);
  cols.forEach((c, i) => {
    const cell = hr.getCell(i + 1);
    cell.value = c.h; cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: `FF${NAVY}` } };
    cell.alignment = { vertical: 'middle', wrapText: true };
  });
  hr.height = 22;
  const dateKeys = new Set(['due', 'created', 'closed']);
  rows.forEach((a, r) => {
    const row = ws.getRow(6 + r);
    cols.forEach((c, i) => {
      const cell = row.getCell(i + 1);
      const v = c.v(a);
      cell.value = dateKeys.has(c.key) && v ? new Date(`${v}T00:00:00Z`) : v;
      if (dateKeys.has(c.key)) cell.numFmt = 'dd/mm/yyyy';
      cell.alignment = { vertical: 'top', wrapText: c.key === 'description' || c.key === 'raised' };
      cell.border = { bottom: { style: 'thin', color: { argb: `FF${BORDER}` } } };
      const fill = c.key === 'status' ? (isLate(a) ? LATE : ST_FILL[a.status]) : c.key === 'priority' ? PR_FILL[a.priority] : null;
      if (fill) { cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: `FF${fill[0]}` } }; cell.font = { color: { argb: `FF${fill[1]}` }, bold: c.key === 'status' }; }
      else if (r % 2) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: `FF${STRIPE}` } };
    });
  });
  ws.autoFilter = { from: { row: 5, column: 1 }, to: { row: 5 + rows.length, column: cols.length } };
  const buf = await wb.xlsx.writeBuffer();
  saveBlob(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), `${baseName(title)}.xlsx`);
}

async function newPdf(orientation) {
  await loadScript(LIB.jspdf); await loadScript(LIB.autotable);
  const doc = new window.jspdf.jsPDF({ orientation, unit: 'mm', format: 'a4' });
  return doc;
}
// Navy header band with logo, title and subtitle; page numbers in the footer.
async function pdfHeader(doc, title, sub) {
  const W = doc.internal.pageSize.getWidth();
  doc.setFillColor(...hex(NAVY)); doc.rect(0, 0, W, 4, 'F');
  const logo = await logoDataUrl();
  if (logo) doc.addImage(logo, 'PNG', 12, 9, 30, 7);
  doc.setTextColor(...hex(NAVY)); doc.setFont('helvetica', 'bold'); doc.setFontSize(16);
  doc.text(title, logo ? 48 : 12, 15);
  doc.setFont('helvetica', 'normal'); doc.setFontSize(9); doc.setTextColor(...hex(TEXT2));
  const lines = (Array.isArray(sub) ? sub : [sub]).flatMap((s) => doc.splitTextToSize(s, W - 24));
  doc.text(lines, 12, 23);
  return 23 + lines.length * 4 + 2;
}
function pdfFooter(doc, label) {
  const n = doc.getNumberOfPages(), W = doc.internal.pageSize.getWidth(), H = doc.internal.pageSize.getHeight();
  for (let i = 1; i <= n; i++) {
    doc.setPage(i); doc.setFontSize(8); doc.setTextColor(...hex(TEXT2));
    doc.text(label, 12, H - 6); doc.text(`${i} / ${n}`, W - 12, H - 6, { align: 'right' });
  }
}
const tableStyles = {
  styles: { font: 'helvetica', fontSize: 8.5, cellPadding: 1.8, lineColor: hex(BORDER), lineWidth: 0.1, textColor: [30, 41, 59], valign: 'top' },
  headStyles: { fillColor: hex(NAVY), textColor: 255, fontStyle: 'bold' },
  alternateRowStyles: { fillColor: hex(STRIPE) },
  margin: { left: 12, right: 12, bottom: 12 },
};

async function actionsPdf(rows, title, meta) {
  const doc = await newPdf('landscape');
  const y = await pdfHeader(doc, title, meta);
  const cols = columns().filter((c) => !['created', 'closed', 'type'].includes(c.key));
  doc.autoTable({
    ...tableStyles, startY: y,
    head: [cols.map((c) => c.h)],
    body: rows.map((a) => cols.map((c) => (c.key === 'due' ? fmtDate(a.due_date) : c.key === 'ref' && a.type === 'sap' ? `${a.ref}\nSAP${a.sap_number ? ` ${a.sap_number}` : ''}` : c.v(a)))),
    columnStyles: { 0: { cellWidth: 20, fontStyle: 'bold' }, 1: { cellWidth: 18 }, 2: { cellWidth: 'auto' }, 3: { cellWidth: 28 }, 4: { cellWidth: 30 }, 5: { cellWidth: 20 }, 6: { cellWidth: 18 }, 7: { cellWidth: 28 }, 8: { cellWidth: 34 } },
    didParseCell: (h) => {
      if (h.section !== 'body') return;
      const a = rows[h.row.index], key = cols[h.column.index].key;
      const fill = key === 'status' ? (isLate(a) ? LATE : ST_FILL[a.status]) : key === 'priority' ? PR_FILL[a.priority] : null;
      if (fill) { h.cell.styles.fillColor = hex(fill[0]); h.cell.styles.textColor = hex(fill[1]); h.cell.styles.fontStyle = 'bold'; }
    },
  });
  pdfFooter(doc, `${t('appName')} · ${title}`);
  doc.save(`${baseName(title)}.pdf`);
}

async function docxLib() { return import(LIB.docx); }
function docxCell(D, text, { bold = false, fill, color } = {}) { // column widths come from the table
  return new D.TableCell({
    shading: fill ? { type: D.ShadingType.CLEAR, color: 'auto', fill } : undefined,
    margins: { top: 60, bottom: 60, left: 80, right: 80 },
    children: String(text ?? '').split('\n').map((line) => new D.Paragraph({ children: [new D.TextRun({ text: line, bold, color, size: 17, font: 'Calibri' })] })),
  });
}
async function docxHeader(D, title, meta) {
  const logo = await logoBytes();
  return [
    ...(logo ? [new D.Paragraph({ children: [new D.ImageRun({ data: logo, transformation: { width: 120, height: 28 } })] })] : []),
    new D.Paragraph({ spacing: { before: 120, after: 80 }, children: [new D.TextRun({ text: title, bold: true, size: 32, color: NAVY, font: 'Calibri' })] }),
    ...meta.map((m) => new D.Paragraph({ children: [new D.TextRun({ text: m, size: 18, color: TEXT2, font: 'Calibri' })] })),
    new D.Paragraph({ text: '' }),
  ];
}
async function saveDocx(D, sections, name) {
  const doc = new D.Document({ creator: t('appName'), title: name, sections });
  saveBlob(await D.Packer.toBlob(doc), `${baseName(name)}.docx`);
}
async function actionsDocx(rows, title, meta) {
  const D = await docxLib();
  const cols = columns().filter((c) => !['created', 'closed', 'project', 'raised'].includes(c.key));
  const widths = { ref: 9, description: 33, equipment: 12, owner: 13, due: 9, priority: 8, status: 9, type: 7 };
  const usable = 16838 - 1440; // A4 landscape width minus margins, in twips
  const table = new D.Table({
    width: { size: usable, type: D.WidthType.DXA }, layout: D.TableLayoutType.FIXED,
    columnWidths: cols.map((c) => Math.round((widths[c.key] / 100) * usable)),
    rows: [
      new D.TableRow({ tableHeader: true, children: cols.map((c) => docxCell(D, c.h, { bold: true, fill: NAVY, color: 'FFFFFF', width: widths[c.key] })) }),
      ...rows.map((a, i) => new D.TableRow({ cantSplit: true, children: cols.map((c) => {
        const fill = c.key === 'status' ? (isLate(a) ? LATE : ST_FILL[a.status]) : c.key === 'priority' ? PR_FILL[a.priority] : null;
        const v = c.key === 'due' ? fmtDate(a.due_date) : c.key === 'ref' ? `${a.ref}${a.project_code ? `\n${a.project_code}` : ''}` : c.v(a);
        return docxCell(D, v, { bold: c.key === 'ref' || !!fill, fill: fill ? fill[0] : i % 2 ? STRIPE : undefined, color: fill ? fill[1] : undefined, width: widths[c.key] });
      }) })),
    ],
  });
  await saveDocx(D, [{ properties: { page: { size: { orientation: D.PageOrientation.LANDSCAPE }, margin: { top: 720, bottom: 720, left: 720, right: 720 } } }, children: [...(await docxHeader(D, title, meta)), table] }], title);
}

// ───────── Minutes (JESA "Meeting Minutes" template) ─────────
// Layout follows the JPH MOM template: header + info block on every page, numbered navy section bars,
// attendance table, discussion by topic with bullets, action items, next meeting, "Submitted by" footer.
// Labels use the series' minutes language (falls back to the user's language).
const MOM_NAVY = '1F4E79', MOM_GREY = 'E7E7E7', MOM_LINE = '8C8C8C';
const pad2 = (n) => String(n).padStart(2, '0');
const ddmmyyyy = (iso) => { if (!iso) return ''; const d = new Date(iso.length === 10 ? `${iso}T12:00:00` : iso); return `${pad2(d.getDate())}/${pad2(d.getMonth() + 1)}/${d.getFullYear()}`; };
const clock = (iso, lang) => {
  if (!iso) return '';
  const d = new Date(iso);
  if (lang !== 'en') return `${pad2(d.getHours())}:${pad2(d.getMinutes())}`;
  const h = d.getHours() % 12 || 12;
  return `${pad2(h)}:${pad2(d.getMinutes())} ${d.getHours() < 12 ? 'AM' : 'PM'}`;
};
// Notes typed as lines (with or without "-", "•", "*") become bullets.
const bullets = (txt) => String(txt || '').split('\n').map((l) => l.replace(/^\s*[-•*–]\s*/, '').trim()).filter(Boolean);

function minutesModel(data) {
  const { m, agenda, attendance, decisions, raised, reviews, followup, project, guests = [], series } = data;
  const lang = series?.language || getLang();
  const tt = (k, v) => t(k, v, lang);
  const person = (id) => state.people[id] || {};
  const present = attendance.filter((a) => a.status === 'present').map((a) => person(a.user_id));
  const byStatus = (s) => attendance.filter((a) => a.status === s).map((a) => personName(a.user_id));
  const lastReview = (id) => [...reviews].reverse().find((r) => r.action_id === id);
  const reviewed = followup.filter((a) => reviews.some((r) => r.action_id === a.id));
  const outcome = (a) => {
    const r = lastReview(a.id);
    let o = tt(`st_${a.status}`);
    if (r?.new_due && r.new_due !== r.old_due) o += ` · ${tt('newDue')} ${ddmmyyyy(r.new_due)}`;
    if (r?.comment) o += ` · ${r.comment}`;
    return o;
  };
  // Discussion: one block per agenda item that has something to report.
  const topics = agenda.map((it) => {
    const lines = [...bullets(it.notes)];
    if (it.is_followup) reviewed.forEach((a) => lines.push(`${a.ref} – ${a.description}: ${outcome(a)}`));
    decisions.filter((d) => d.agenda_item_id === it.id).forEach((d) => lines.push(tt('decisionBullet', { t: d.text })));
    return { title: it.title, timing: it.actual_seconds ? (it.duration_min ? tt('plannedActual', { p: it.duration_min, a: fmtDur(it.actual_seconds) }) : tt('actualShort', { t: fmtDur(it.actual_seconds) })) : '', lines };
  }).filter((x) => x.lines.length);
  const loose = decisions.filter((d) => !d.agenda_item_id).map((d) => tt('decisionBullet', { t: d.text }));
  if (m.notes || loose.length) topics.push({ title: tt('generalNotes'), timing: '', lines: [...bullets(m.notes), ...loose] });
  const preparedBy = personName(m.prepared_by || m.chair_id);
  return {
    lang, tt,
    title: m.title,
    info: { project: [m.title, project?.name].filter(Boolean).join(' — '), date: ddmmyyyy(m.starts_at), time: clock(m.starts_at, lang), preparedBy, location: m.location || '' },
    objective: m.objective || '',
    attendees: [
      ...present.map((p) => [p.full_name || p.username || '', p.company || '', p.email || '', p.phone || '']),
      ...guests.map((g) => [g.name, g.company, g.email, g.phone]),
    ],
    excused: byStatus('excused'), absent: byStatus('absent'),
    topics,
    actions: raised.map((a) => [`${a.ref} · ${a.description}${a.type === 'sap' ? ' (SAP)' : ''}`, a.owner_name || '—', a.due_date ? ddmmyyyy(a.due_date) : tt('tbd')]),
    next: { date: ddmmyyyy(m.next_meeting_at), time: clock(m.next_meeting_at, lang), location: m.next_location || '', objective: m.next_objective || '' },
    draft: m.status !== 'closed',
  };
}

export async function exportMinutes(data, fmt) {
  const M = minutesModel(data);
  const name = `MOM ${M.title} ${data.m.starts_at.slice(0, 10)}`;
  if (fmt === 'docx') return minutesDocx(M, name);
  return minutesPdf(M, name);
}

async function minutesPdf(M, name) {
  const { tt } = M;
  const doc = await newPdf('portrait');
  const W = doc.internal.pageSize.getWidth(), H = doc.internal.pageSize.getHeight();
  const X = 15, CW = W - 30, TOP = 58, BOTTOM = 20;
  const logo = await logoDataUrl();
  const dark = [30, 30, 30];

  // Header + info block, drawn on every page at the end.
  function header() {
    if (logo) doc.addImage(logo, 'PNG', X, 9, 34, 8);
    doc.setTextColor(...dark); doc.setFont('helvetica', 'normal'); doc.setFontSize(14);
    doc.text(M.title, W / 2 + 18, 13, { align: 'center', maxWidth: 120 });
    doc.setFont('helvetica', 'bold'); doc.text(`${tt('momTitle')}${M.draft ? ` (${tt('draft')})` : ''}`, W / 2 + 18, 20, { align: 'center' });
    doc.setDrawColor(...dark); doc.setLineWidth(0.4); doc.line(X + 5, 24, W - X - 5, 24);
    doc.autoTable({
      startY: 27, margin: { left: X, right: X }, theme: 'grid', tableWidth: CW,
      styles: { font: 'helvetica', fontStyle: 'italic', fontSize: 8.5, cellPadding: 1.4, lineColor: [0, 0, 0], lineWidth: 0.25, textColor: dark, valign: 'top' },
      columnStyles: { 0: { cellWidth: 70, fillColor: hex(MOM_GREY) }, 1: { cellWidth: 25 }, 2: { cellWidth: 35, fillColor: hex(MOM_GREY) }, 3: { cellWidth: CW - 130 } },
      body: [
        [tt('momProject'), { content: M.info.project, colSpan: 3, styles: { halign: 'center' } }],
        [tt('momDate'), M.info.date, tt('momTime'), M.info.time],
        [tt('momPrepared'), M.info.preparedBy, tt('momLocation'), M.info.location],
      ],
    });
  }
  function footer(i, n) {
    doc.setDrawColor(...dark); doc.setLineWidth(0.3); doc.line(X + 5, H - 13, W - X - 5, H - 13);
    doc.setFont('helvetica', 'normal'); doc.setFontSize(8); doc.setTextColor(120, 120, 120);
    doc.text(tt('submittedBy', { n: M.info.preparedBy || '—' }), X + 6, H - 9);
    doc.text(`${i} / ${n}`, W - X - 6, H - 9, { align: 'right' });
  }
  let y = TOP;
  const room = (h) => { if (y + h > H - BOTTOM) { doc.addPage(); y = TOP; } };
  const bar = (txt) => {
    room(16);
    doc.setFillColor(...hex(MOM_NAVY)); doc.rect(X, y, CW, 7.5, 'F');
    doc.setTextColor(255, 255, 255); doc.setFont('helvetica', 'bold'); doc.setFontSize(12.5); doc.text(txt, X + 2.5, y + 5.4);
    y += 9.5;
  };
  const para = (txt, { bold = false, size = 9.5, indent = 0, bullet = false } = {}) => {
    doc.setFont('helvetica', bold ? 'bold' : 'normal'); doc.setFontSize(size); doc.setTextColor(...dark);
    const lines = doc.splitTextToSize(txt, CW - 5 - indent - (bullet ? 6 : 0));
    room(lines.length * 4.4 + 1.5);
    if (bullet) doc.text('•', X + 2.5 + indent, y + 3.4);
    doc.text(lines, X + 2.5 + indent + (bullet ? 6 : 0), y + 3.4);
    y += lines.length * 4.4 + 1.5;
  };
  const grid = (head, body, columnStyles, extra = {}) => {
    doc.autoTable({
      startY: y, margin: { left: X, right: X, top: TOP, bottom: BOTTOM }, tableWidth: CW, theme: 'grid',
      head: head ? [head] : undefined, body,
      styles: { font: 'helvetica', fontSize: 8.5, cellPadding: 1.6, lineColor: hex(MOM_LINE), lineWidth: 0.15, textColor: dark, valign: 'middle' },
      headStyles: { fillColor: hex(MOM_GREY), textColor: dark, fontStyle: 'italic', fontSize: 9.5 },
      columnStyles, ...extra,
    });
    y = doc.lastAutoTable.finalY + 4;
  };

  bar(tt('sec1'));
  para(M.objective || '—'); y += 2;

  bar(tt('sec2'));
  grid([tt('colName'), tt('colPosition'), tt('colEmail'), tt('colPhone')], M.attendees.length ? M.attendees : [['—', '', '', '']],
    { 0: { cellWidth: 60 }, 1: { cellWidth: 28, halign: 'center' }, 2: { cellWidth: 62 }, 3: { cellWidth: CW - 150 } });
  if (M.excused.length) para(`${tt('att_excused')}: ${M.excused.join(', ')}`, { size: 8.5 });
  if (M.absent.length) para(`${tt('att_absent')}: ${M.absent.join(', ')}`, { size: 8.5 });

  bar(tt('sec3'));
  doc.setFillColor(...hex(MOM_GREY)); room(8); doc.rect(X, y, CW, 6, 'F');
  doc.setFont('helvetica', 'normal'); doc.setFontSize(9.5); doc.setTextColor(...dark); doc.text(tt('summary'), X + 2.5, y + 4.2); y += 8;
  if (!M.topics.length) para('—');
  M.topics.forEach((tp) => {
    room(14);
    para(`${tp.title}${tp.timing ? `  (${tp.timing})` : ''}`, { bold: true });
    tp.lines.forEach((l) => para(l, { bullet: true, indent: 6 }));
    y += 1;
  });
  y += 2;

  bar(tt('sec4'));
  grid([tt('colAction'), tt('colOwner'), tt('colDue')], M.actions.length ? M.actions : [['—', '', '']],
    { 0: { cellWidth: CW - 60 }, 1: { cellWidth: 32, halign: 'center' }, 2: { cellWidth: 28, halign: 'center' } }, { styles: { font: 'helvetica', fontSize: 8, cellPadding: 1.4, lineColor: hex(MOM_LINE), lineWidth: 0.15, textColor: dark, valign: 'middle' } });
  y -= 3;
  room(16);
  grid(null, [
    [{ content: tt('nextMeetingLbl'), styles: { fillColor: hex(MOM_GREY) } }, M.next.date, { content: tt('momTime'), styles: { fillColor: hex(MOM_GREY) } }, M.next.time, { content: tt('momLocation'), styles: { fillColor: hex(MOM_GREY) } }, M.next.location],
    [{ content: tt('objectiveLbl'), styles: { fontStyle: 'bold', fillColor: hex(MOM_GREY) } }, { content: M.next.objective, colSpan: 5 }],
  ], { 0: { cellWidth: 30 }, 1: { cellWidth: 30 }, 2: { cellWidth: 22 }, 3: { cellWidth: 30 }, 4: { cellWidth: 22 }, 5: { cellWidth: CW - 134 } }, { styles: { font: 'helvetica', fontSize: 9, cellPadding: 1.8, lineColor: [0, 0, 0], lineWidth: 0.25, textColor: dark } });

  const n = doc.getNumberOfPages();
  for (let i = 1; i <= n; i++) { doc.setPage(i); header(); footer(i, n); }
  doc.save(`${baseName(name)}.pdf`);
}

async function minutesDocx(M, name) {
  const { tt } = M;
  const D = await docxLib();
  const usable = 11906 - 2 * 850; // A4 portrait minus margins (twips)
  const run = (text, o = {}) => new D.TextRun({ text, bold: o.bold, italics: o.italics, size: o.size || 19, color: o.color || '1E1E1E', font: 'Arial' });
  const P = (text, o = {}) => new D.Paragraph({ spacing: { after: 60 }, indent: o.indent ? { left: o.indent } : undefined, bullet: o.bullet ? { level: 0 } : undefined, children: [run(text, o)] });
  const thin = { style: D.BorderStyle.SINGLE, size: 4, color: MOM_LINE };
  const black = { style: D.BorderStyle.SINGLE, size: 6, color: '000000' };
  const cell = (text, w, o = {}) => new D.TableCell({
    width: { size: w, type: D.WidthType.DXA }, columnSpan: o.span,
    shading: o.fill ? { type: D.ShadingType.CLEAR, color: 'auto', fill: o.fill } : undefined,
    margins: { top: 50, bottom: 50, left: 80, right: 80 },
    borders: o.borders ? { top: o.borders, bottom: o.borders, left: o.borders, right: o.borders } : undefined,
    children: String(text ?? '').split('\n').map((l) => new D.Paragraph({ alignment: o.center ? D.AlignmentType.CENTER : undefined, children: [run(l, { italics: o.italics, bold: o.bold, size: o.size || 17 })] })),
  });
  const table = (widths, rows) => new D.Table({ width: { size: usable, type: D.WidthType.DXA }, layout: D.TableLayoutType.FIXED, columnWidths: widths, rows });
  const pct = (arr) => arr.map((p) => Math.round((p / 100) * usable));
  const bar = (text) => new D.Paragraph({ spacing: { before: 200, after: 100 }, shading: { type: D.ShadingType.CLEAR, color: 'auto', fill: MOM_NAVY }, children: [run(` ${text}`, { bold: true, size: 25, color: 'FFFFFF' })] });

  // Header (repeated by Word on every page): logo, title, info block
  const logo = await logoBytes();
  const iw = pct([40, 14, 19, 27]);
  const info = table(iw, [
    new D.TableRow({ children: [cell(tt('momProject'), iw[0], { fill: MOM_GREY, italics: true, borders: black }), cell(M.info.project, iw[1] + iw[2] + iw[3], { span: 3, center: true, italics: true, borders: black })] }),
    new D.TableRow({ children: [cell(tt('momDate'), iw[0], { fill: MOM_GREY, italics: true, borders: black }), cell(M.info.date, iw[1], { italics: true, borders: black }), cell(tt('momTime'), iw[2], { fill: MOM_GREY, italics: true, borders: black }), cell(M.info.time, iw[3], { italics: true, borders: black })] }),
    new D.TableRow({ children: [cell(tt('momPrepared'), iw[0], { fill: MOM_GREY, italics: true, borders: black }), cell(M.info.preparedBy, iw[1], { italics: true, borders: black }), cell(tt('momLocation'), iw[2], { fill: MOM_GREY, italics: true, borders: black }), cell(M.info.location, iw[3], { italics: true, borders: black })] }),
  ]);
  const header = new D.Header({ children: [
    new D.Table({ width: { size: usable, type: D.WidthType.DXA }, layout: D.TableLayoutType.FIXED, columnWidths: pct([30, 70]), borders: D.TableBorders.NONE, rows: [new D.TableRow({ children: [
      new D.TableCell({ width: { size: pct([30])[0], type: D.WidthType.DXA }, borders: D.TableBorders.NONE, children: [logo ? new D.Paragraph({ children: [new D.ImageRun({ data: logo, transformation: { width: 130, height: 30 } })] }) : P('JESA', { bold: true, color: '253C8D', size: 32 })] }),
      new D.TableCell({ width: { size: pct([70])[0], type: D.WidthType.DXA }, borders: D.TableBorders.NONE, children: [
        new D.Paragraph({ alignment: D.AlignmentType.CENTER, children: [run(M.title, { size: 28 })] }),
        new D.Paragraph({ alignment: D.AlignmentType.CENTER, border: { bottom: { style: D.BorderStyle.SINGLE, size: 8, color: '000000', space: 4 } }, children: [run(`${tt('momTitle')}${M.draft ? ` (${tt('draft')})` : ''}`, { bold: true, size: 28 })] }),
      ] }),
    ] })] }),
    new D.Paragraph({ text: '' }),
    info,
  ] });
  const footer = new D.Footer({ children: [new D.Paragraph({
    border: { top: { style: D.BorderStyle.SINGLE, size: 6, color: '000000', space: 4 } }, tabStops: [{ type: D.TabStopType.RIGHT, position: usable }],
    children: [run(tt('submittedBy', { n: M.info.preparedBy || '—' }), { size: 16, color: '777777' }), new D.TextRun({ children: ['\t', D.PageNumber.CURRENT, ' / ', D.PageNumber.TOTAL_PAGES], size: 16, color: '777777', font: 'Arial' })],
  })] });

  const aw = pct([33, 15, 35, 17]);
  const attRows = (M.attendees.length ? M.attendees : [['—', '', '', '']]).map((r) => new D.TableRow({ cantSplit: true, children: r.map((v, i) => cell(v, aw[i], { center: i === 1, borders: thin })) }));
  const xw = pct([66, 17, 17]);
  const actRows = (M.actions.length ? M.actions : [['—', '', '']]).map((r) => new D.TableRow({ cantSplit: true, children: r.map((v, i) => cell(v, xw[i], { center: i > 0, borders: thin, size: 16 })) }));
  const nw = pct([17, 17, 12, 17, 12, 25]);
  const children = [
    bar(tt('sec1')), P(M.objective || '—'),
    bar(tt('sec2')),
    table(aw, [new D.TableRow({ tableHeader: true, children: [tt('colName'), tt('colPosition'), tt('colEmail'), tt('colPhone')].map((h, i) => cell(h, aw[i], { fill: MOM_GREY, italics: true, borders: thin, size: 19, center: i === 1 })) }), ...attRows]),
    ...(M.excused.length ? [P(`${tt('att_excused')}: ${M.excused.join(', ')}`, { size: 17 })] : []),
    ...(M.absent.length ? [P(`${tt('att_absent')}: ${M.absent.join(', ')}`, { size: 17 })] : []),
    bar(tt('sec3')),
    new D.Paragraph({ shading: { type: D.ShadingType.CLEAR, color: 'auto', fill: MOM_GREY }, spacing: { after: 80 }, children: [run(` ${tt('summary')}`)] }),
    ...(M.topics.length ? M.topics.flatMap((tp) => [P(`${tp.title}${tp.timing ? `  (${tp.timing})` : ''}`, { bold: true }), ...tp.lines.map((l) => P(l, { bullet: true }))]) : [P('—')]),
    bar(tt('sec4')),
    table(xw, [new D.TableRow({ tableHeader: true, children: [tt('colAction'), tt('colOwner'), tt('colDue')].map((h, i) => cell(h, xw[i], { fill: MOM_GREY, borders: thin, size: 19, center: i > 0 })) }), ...actRows]),
    table(nw, [
      new D.TableRow({ children: [cell(tt('nextMeetingLbl'), nw[0], { fill: MOM_GREY, borders: black, size: 19 }), cell(M.next.date, nw[1], { borders: black }), cell(tt('momTime'), nw[2], { fill: MOM_GREY, borders: black, size: 19 }), cell(M.next.time, nw[3], { borders: black }), cell(tt('momLocation'), nw[4], { fill: MOM_GREY, borders: black, size: 19 }), cell(M.next.location, nw[5], { borders: black })] }),
      new D.TableRow({ children: [cell(tt('objectiveLbl'), nw[0], { fill: MOM_GREY, borders: black, bold: true, size: 19 }), cell(M.next.objective, nw.slice(1).reduce((a, b) => a + b, 0), { span: 5, borders: black })] }),
    ]),
  ];
  await saveDocx(D, [{ properties: { page: { margin: { top: 2700, bottom: 1000, left: 850, right: 850, header: 450, footer: 450 } } }, headers: { default: header }, footers: { default: footer }, children }], name);
}
