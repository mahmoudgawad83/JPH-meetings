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

// ───────── Minutes ─────────
// data: { m, agenda, attendance, decisions, raised, reviews, project, followup }
function minutesModel(data) {
  const { m, agenda, attendance, decisions, raised, reviews, followup, project } = data;
  const byStatus = (s) => attendance.filter((a) => a.status === s).map((a) => personName(a.user_id));
  const reviewedIds = new Set(reviews.map((r) => r.action_id));
  const lastReview = (id) => [...reviews].reverse().find((r) => r.action_id === id);
  const fu = followup.filter((a) => reviewedIds.has(a.id)).map((a) => {
    const r = lastReview(a.id);
    return { a, outcome: statusLabel(a.status) + (r?.new_due && r.new_due !== r.old_due ? ` · ${t('newDue')} ${fmtDate(r.new_due)}` : ''), comment: r?.comment || '' };
  });
  return {
    title: m.title,
    sub: [`${project?.code || ''} · ${project?.name || ''}`, `${fmtDateLong(m.starts_at)} · ${fmtTime(m.starts_at)}${m.location ? ` · ${m.location}` : ''}`,
      `${t('chair')}: ${personName(m.chair_id)} · ${t(`mtg_${m.status}`)}${m.status !== 'closed' ? ` (${t('draft')})` : ''}`],
    present: byStatus('present'), absent: byStatus('absent'), excused: byStatus('excused'),
    agenda, decisions, raised, fu, notes: m.notes,
    itemTitle: (id) => agenda.find((x) => x.id === id)?.title || '',
    timing: (it) => {
      if (!it.actual_seconds) return it.duration_min ? ` (${it.duration_min} min)` : '';
      return ` (${it.duration_min ? t('plannedActual', { p: it.duration_min, a: fmtDur(it.actual_seconds) }) : t('actualShort', { t: fmtDur(it.actual_seconds) })})`;
    },
  };
}

export async function exportMinutes(data, fmt) {
  const M = minutesModel(data);
  const name = `${t('minutes')} ${M.title} ${data.m.starts_at.slice(0, 10)}`;
  if (fmt === 'docx') return minutesDocx(M, name);
  return minutesPdf(M, name);
}

async function minutesPdf(M, name) {
  const doc = await newPdf('portrait');
  let y = await pdfHeader(doc, `${t('minutes')} — ${M.title}`, M.sub);
  const W = doc.internal.pageSize.getWidth();
  const h2 = (txt) => {
    if (y > 260) { doc.addPage(); y = 16; }
    doc.setFont('helvetica', 'bold'); doc.setFontSize(12); doc.setTextColor(...hex(NAVY)); doc.text(txt, 12, y + 4);
    doc.setDrawColor(...hex(BORDER)); doc.line(12, y + 6, W - 12, y + 6); y += 9;
  };
  const para = (txt, opts = {}) => {
    doc.setFont('helvetica', opts.bold ? 'bold' : 'normal'); doc.setFontSize(opts.size || 9.5); doc.setTextColor(30, 41, 59);
    const lines = doc.splitTextToSize(txt, W - 24 - (opts.indent || 0));
    if (y + lines.length * 4.5 > 285) { doc.addPage(); y = 16; }
    doc.text(lines, 12 + (opts.indent || 0), y + 3.5); y += lines.length * 4.5 + 1;
  };
  const after = () => { y = doc.lastAutoTable.finalY + 6; };

  h2(t('attendance'));
  para(`${t('att_present')} (${M.present.length}): ${M.present.join(', ') || '—'}`);
  if (M.excused.length) para(`${t('att_excused')} (${M.excused.length}): ${M.excused.join(', ')}`);
  if (M.absent.length) para(`${t('att_absent')} (${M.absent.length}): ${M.absent.join(', ')}`);
  y += 2;

  h2(t('agenda'));
  M.agenda.forEach((it, i) => {
    para(`${i + 1}. ${it.title}${M.timing(it)}`, { bold: true });
    if (it.notes) para(it.notes, { indent: 5 });
  });
  if (M.notes) { y += 1; para(M.notes); }
  y += 2;

  h2(`${t('decisions')} (${M.decisions.length})`);
  if (M.decisions.length) M.decisions.forEach((d, i) => para(`${i + 1}. ${d.text}${d.agenda_item_id ? `  [${M.itemTitle(d.agenda_item_id)}]` : ''}`));
  else para('—');
  y += 2;

  h2(`${t('actionsRaised')} (${M.raised.length})`);
  if (M.raised.length) {
    doc.autoTable({ ...tableStyles, startY: y, head: [[t('ref'), t('description'), t('owner'), t('due'), t('priority')]],
      body: M.raised.map((a) => [a.ref, `${a.description}${a.equipment ? `\n${a.equipment}` : ''}${a.type === 'sap' ? '\nSAP' : ''}`, a.owner_name || '—', fmtDate(a.due_date), prioLabel(a.priority)]),
      columnStyles: { 0: { cellWidth: 22, fontStyle: 'bold' }, 2: { cellWidth: 34 }, 3: { cellWidth: 22 }, 4: { cellWidth: 20 } } });
    after();
  } else para('—');

  h2(`${t('followupDone')} (${M.fu.length})`);
  if (M.fu.length) {
    doc.autoTable({ ...tableStyles, startY: y, head: [[t('ref'), t('description'), t('owner'), t('outcome'), t('comment')]],
      body: M.fu.map(({ a, outcome, comment }) => [a.ref, a.description, a.owner_name || '—', outcome, comment]),
      columnStyles: { 0: { cellWidth: 22, fontStyle: 'bold' }, 2: { cellWidth: 30 }, 3: { cellWidth: 34 }, 4: { cellWidth: 40 } },
      didParseCell: (h) => { if (h.section === 'body' && h.column.index === 3) { const f = ST_FILL[M.fu[h.row.index].a.status]; h.cell.styles.fillColor = hex(f[0]); h.cell.styles.textColor = hex(f[1]); h.cell.styles.fontStyle = 'bold'; } } });
    after();
  } else para('—');

  pdfFooter(doc, `${t('appName')} · ${t('minutes')} · ${M.title}`);
  doc.save(`${baseName(name)}.pdf`);
}

async function minutesDocx(M, name) {
  const D = await docxLib();
  const P = (text, o = {}) => new D.Paragraph({ spacing: { after: 60 }, indent: o.indent ? { left: 360 } : undefined, children: [new D.TextRun({ text, bold: o.bold, size: o.size || 20, color: o.color, font: 'Calibri' })] });
  const H = (text) => new D.Paragraph({ spacing: { before: 240, after: 100 }, border: { bottom: { color: BORDER, style: D.BorderStyle.SINGLE, size: 6, space: 2 } }, children: [new D.TextRun({ text, bold: true, size: 24, color: NAVY, font: 'Calibri' })] });
  const usable = 11906 - 1800; // A4 portrait width minus margins, in twips
  const tbl = (head, body, widths, fillCol) => new D.Table({ width: { size: usable, type: D.WidthType.DXA }, layout: D.TableLayoutType.FIXED, columnWidths: widths.map((w) => Math.round((w / 100) * usable)), rows: [
    new D.TableRow({ tableHeader: true, children: head.map((h, i) => docxCell(D, h, { bold: true, fill: NAVY, color: 'FFFFFF', width: widths[i] })) }),
    ...body.map((r, ri) => new D.TableRow({ cantSplit: true, children: r.map((v, i) => { const f = fillCol && fillCol(ri, i); return docxCell(D, v, { width: widths[i], bold: i === 0 || !!f, fill: f ? f[0] : ri % 2 ? STRIPE : undefined, color: f ? f[1] : undefined }); }) })),
  ] });
  const children = [
    ...(await docxHeader(D, `${t('minutes')} — ${M.title}`, M.sub)),
    H(t('attendance')),
    P(`${t('att_present')} (${M.present.length}): ${M.present.join(', ') || '—'}`),
    ...(M.excused.length ? [P(`${t('att_excused')} (${M.excused.length}): ${M.excused.join(', ')}`)] : []),
    ...(M.absent.length ? [P(`${t('att_absent')} (${M.absent.length}): ${M.absent.join(', ')}`)] : []),
    H(t('agenda')),
    ...M.agenda.flatMap((it, i) => [P(`${i + 1}. ${it.title}${M.timing(it)}`, { bold: true }), ...(it.notes ? it.notes.split('\n').map((l) => P(l, { indent: true })) : [])]),
    ...(M.notes ? [P(M.notes)] : []),
    H(`${t('decisions')} (${M.decisions.length})`),
    ...(M.decisions.length ? M.decisions.map((d, i) => P(`${i + 1}. ${d.text}`)) : [P('—')]),
    H(`${t('actionsRaised')} (${M.raised.length})`),
    M.raised.length ? tbl([t('ref'), t('description'), t('owner'), t('due'), t('priority')],
      M.raised.map((a) => [a.ref, `${a.description}${a.equipment ? `\n${a.equipment}` : ''}`, a.owner_name || '—', fmtDate(a.due_date), prioLabel(a.priority)]), [12, 48, 18, 12, 10]) : P('—'),
    H(`${t('followupDone')} (${M.fu.length})`),
    M.fu.length ? tbl([t('ref'), t('description'), t('owner'), t('outcome'), t('comment')],
      M.fu.map(({ a, outcome, comment }) => [a.ref, a.description, a.owner_name || '—', outcome, comment]), [12, 36, 16, 16, 20],
      (ri, ci) => (ci === 3 ? ST_FILL[M.fu[ri].a.status] : null)) : P('—'),
  ];
  await saveDocx(D, [{ properties: { page: { margin: { top: 900, bottom: 900, left: 900, right: 900 } } }, children }], name);
}
