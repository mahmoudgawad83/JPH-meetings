// Exports: action plan (Excel, CSV, PDF, Word) and meeting minutes (PDF, Word).
// Libraries are loaded on demand from jsDelivr, only when someone exports.
import { t, getLang } from './i18n.js';
import { minutesModel, drawMinutesPdf, MOM_NAVY, MOM_GREY, MOM_LINE, KPI_FILL } from './mom.js';
import {
  fmtDur, loadScript, saveBlob, fileStamp, slug, fmtDate, fmtDateLong, fmtTime, fmtDateTime, today, daysLate,
  statusLabel, prioLabel, personName, state, levelText,
} from './core.js';

const LIB = {
  exceljs: 'https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js',
  jspdf: 'https://cdn.jsdelivr.net/npm/jspdf@2.5.2/dist/jspdf.umd.min.js',
  autotable: 'https://cdn.jsdelivr.net/npm/jspdf-autotable@3.8.4/dist/jspdf.plugin.autotable.min.js',
  docx: 'https://cdn.jsdelivr.net/npm/docx@8.5.0/+esm',
};
const NAVY = '253C8D', TEXT2 = '475569', BORDER = 'E2E8F0', STRIPE = 'F8FAFC';
// Status fills from design-system/MASTER.md §2
const ST_FILL = { open: ['E2E8F0', '334155'], in_progress: ['DBEAFE', '1E40AF'], waiting: ['EDE9FE', '5B21B6'], done: ['D1FAE5', '065F46'], cancelled: ['F1F5F9', '64748B'] };
const LATE = ['FFEDD5', '9A3412'];
const PR_FILL = { low: ['E2E8F0', '334155'], medium: ['FEF3C7', '92400E'], high: ['FFEDD5', '9A3412'], critical: ['FEE2E2', '991B1B'] };
const hex = (h) => [parseInt(h.slice(0, 2), 16), parseInt(h.slice(2, 4), 16), parseInt(h.slice(4, 6), 16)];

const isLate = (a) => a.overdue ?? (['open', 'in_progress', 'waiting'].includes(a.status) && a.due_date && a.due_date < today());
const statusText = (a) => statusLabel(a.status) + (isLate(a) ? ` · ${t('lateBy', { n: daysLate(a.due_date) })}` : '');

// Category column only when some exported action has one.
function columns(rows = []) {
  const withCat = rows.some((a) => a.category_name);
  return [
    { key: 'ref', h: t('ref'), w: 12, v: (a) => a.ref },
    { key: 'project', h: t('level'), w: 18, v: (a) => levelText(a) },
    { key: 'series', h: t('seriesOne'), w: 24, v: (a) => a.series_name || '' },
    ...(withCat ? [{ key: 'category', h: t('category'), w: 16, v: (a) => a.category_name || '' }] : []),
    { key: 'description', h: t('description'), w: 60, v: (a) => a.description },
    { key: 'equipment', h: t('equipment'), w: 18, v: (a) => a.equipment || '' },
    { key: 'owner', h: t('owner'), w: 20, v: (a) => a.owner_name || '' },
    { key: 'due', h: t('due'), w: 12, v: (a) => a.due_date || '' },
    { key: 'priority', h: t('priority'), w: 11, v: (a) => prioLabel(a.priority) },
    { key: 'status', h: t('status'), w: 18, v: (a) => statusText(a) },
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
  const cols = columns(rows);
  const cell = (v) => { const s = String(v ?? ''); return /[;"\n\r]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s; };
  const lines = [cols.map((c) => cell(c.h)).join(';'), ...rows.map((a) => cols.map((c) => cell(c.v(a))).join(';'))];
  saveBlob(new Blob(['﻿' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8' }), `${baseName(t('actionPlan'))}.csv`);
}

async function actionsXlsx(rows, title, meta) {
  await loadScript(LIB.exceljs);
  const wb = new window.ExcelJS.Workbook();
  wb.creator = t('appName'); wb.created = new Date();
  const ws = wb.addWorksheet(t('actions'), { views: [{ state: 'frozen', ySplit: 5 }], pageSetup: { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, paperSize: 9 } });
  const cols = columns(rows);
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
  const cols = columns(rows).filter((c) => !['created', 'closed', 'raised'].includes(c.key));
  const PDF_W = { ref: { cellWidth: 20, fontStyle: 'bold' }, project: { cellWidth: 24 }, series: { cellWidth: 30 }, category: { cellWidth: 24 }, description: { cellWidth: 'auto' }, equipment: { cellWidth: 26 }, owner: { cellWidth: 30 }, due: { cellWidth: 20 }, priority: { cellWidth: 18 }, status: { cellWidth: 28 } };
  doc.autoTable({
    ...tableStyles, startY: y,
    head: [cols.map((c) => c.h)],
    body: rows.map((a) => cols.map((c) => (c.key === 'due' ? fmtDate(a.due_date) : c.v(a)))),
    columnStyles: Object.fromEntries(cols.map((c, i) => [i, PDF_W[c.key] || { cellWidth: 'auto' }])), // by key: columns can be added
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
  const cols = columns(rows).filter((c) => !['created', 'closed', 'project', 'raised'].includes(c.key));
  const widths = cols.some((c) => c.key === 'category') // % of the width, sum 100
    ? { ref: 9, series: 11, category: 9, description: 24, equipment: 9, owner: 12, due: 9, priority: 7, status: 10 }
    : { ref: 9, series: 12, description: 28, equipment: 10, owner: 13, due: 9, priority: 8, status: 11 };
  const usable = 16838 - 1440; // A4 landscape width minus margins, in twips
  const table = new D.Table({
    width: { size: usable, type: D.WidthType.DXA }, layout: D.TableLayoutType.FIXED,
    columnWidths: cols.map((c) => Math.round((widths[c.key] / 100) * usable)),
    rows: [
      new D.TableRow({ tableHeader: true, children: cols.map((c) => docxCell(D, c.h, { bold: true, fill: NAVY, color: 'FFFFFF', width: widths[c.key] })) }),
      ...rows.map((a, i) => new D.TableRow({ cantSplit: true, children: cols.map((c) => {
        const fill = c.key === 'status' ? (isLate(a) ? LATE : ST_FILL[a.status]) : c.key === 'priority' ? PR_FILL[a.priority] : null;
        const v = c.key === 'due' ? fmtDate(a.due_date) : c.key === 'ref' ? `${a.ref}\n${levelText(a)}` : c.v(a);
        return docxCell(D, v, { bold: c.key === 'ref' || !!fill, fill: fill ? fill[0] : i % 2 ? STRIPE : undefined, color: fill ? fill[1] : undefined, width: widths[c.key] });
      }) })),
    ],
  });
  await saveDocx(D, [{ properties: { page: { size: { orientation: D.PageOrientation.LANDSCAPE }, margin: { top: 720, bottom: 720, left: 720, right: 720 } } }, children: [...(await docxHeader(D, title, meta)), table] }], title);
}


// ───────── Minutes ─────────

export async function exportMinutes(data, fmt) {
  const M = minutesModel(data, { people: state.people, tz: state.settings?.timezone || 'Africa/Casablanca' });
  const name = `MOM ${M.title} ${data.m.starts_at.slice(0, 10)}`;
  if (fmt === 'docx') return minutesDocx(M, name);
  const doc = await newPdf('portrait');
  drawMinutesPdf(doc, M, await logoDataUrl());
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
  const kw = pct([30, 15, 15, 15, 25]);
  const sw = pct([17, 13, 15, 13, 42]);
  const children = [
    bar(tt('sec1')), P(M.objective || '—'),
    bar(tt('sec2')),
    table(aw, [new D.TableRow({ tableHeader: true, children: [tt('colName'), tt('colPosition'), tt('colEmail'), tt('colPhone')].map((h, i) => cell(h, aw[i], { fill: MOM_GREY, italics: true, borders: thin, size: 19, center: i === 1 })) }), ...attRows]),
    ...(M.excused.length ? [P(`${tt('att_excused')}: ${M.excused.join(', ')}`, { size: 17 })] : []),
    ...(M.absent.length ? [P(`${tt('att_absent')}: ${M.absent.join(', ')}`, { size: 17 })] : []),
    bar(tt('sec3')),
    new D.Paragraph({ shading: { type: D.ShadingType.CLEAR, color: 'auto', fill: MOM_GREY }, spacing: { after: 80 }, children: [run(` ${tt('summary')}`)] }),
    ...(M.topics.length ? M.topics.flatMap((tp) => [P(`${tp.title}${tp.timing ? `  (${tp.timing})` : ''}`, { bold: true }), ...tp.lines.map((l) => P(l, { bullet: true }))]) : [P('—')]),
    ...(M.kpis.length ? [P(tt('kpiItem'), { bold: true }), table(kw, [
      new D.TableRow({ tableHeader: true, children: [tt('kpis'), tt('kpiValue'), tt('kpiTarget'), tt('status'), tt('comment')].map((h, i) => cell(h, kw[i], { fill: MOM_GREY, borders: thin, size: 18 })) }),
      ...M.kpis.map((k) => new D.TableRow({ cantSplit: true, children: k.cells.map((v, i) => { const f = i === 3 ? KPI_FILL[k.st] : null; return cell(v, kw[i], { borders: thin, center: i > 0 && i < 4, bold: !!f, fill: f ? f[0] : undefined, color: f ? f[1] : undefined }); }) })),
    ])] : []),
    ...(M.sap.length ? [P(tt('sapTitle'), { bold: true }), table(sw, [
      new D.TableRow({ tableHeader: true, children: [tt('bloc'), tt('day'), tt('sap_performance'), tt('sap_quality'), tt('sapOffTarget')].map((h, i) => cell(h, sw[i], { fill: MOM_GREY, borders: thin, size: 18 })) }),
      ...M.sap.map((x) => new D.TableRow({ cantSplit: true, children: x.cells.map((v, i) => { const f = i === 2 || i === 3 ? KPI_FILL[x.st[i - 2]] : null; return cell(v, sw[i], { borders: thin, center: i > 0 && i < 4, bold: !!f, fill: f ? f[0] : undefined, size: i === 4 ? 15 : 17 }); }) })),
    ])] : []),
    bar(tt('sec4')),
    table(xw, [new D.TableRow({ tableHeader: true, children: [tt('colAction'), tt('colOwner'), tt('colDue')].map((h, i) => cell(h, xw[i], { fill: MOM_GREY, borders: thin, size: 19, center: i > 0 })) }), ...actRows]),
    table(nw, [
      new D.TableRow({ children: [cell(tt('nextMeetingLbl'), nw[0], { fill: MOM_GREY, borders: black, size: 19 }), cell(M.next.date, nw[1], { borders: black }), cell(tt('momTime'), nw[2], { fill: MOM_GREY, borders: black, size: 19 }), cell(M.next.time, nw[3], { borders: black }), cell(tt('momLocation'), nw[4], { fill: MOM_GREY, borders: black, size: 19 }), cell(M.next.location, nw[5], { borders: black })] }),
      new D.TableRow({ children: [cell(tt('objectiveLbl'), nw[0], { fill: MOM_GREY, borders: black, bold: true, size: 19 }), cell(M.next.objective, nw.slice(1).reduce((a, b) => a + b, 0), { span: 5, borders: black })] }),
    ]),
  ];
  await saveDocx(D, [{ properties: { page: { margin: { top: 2700, bottom: 1000, left: 850, right: 850, header: 450, footer: 450 } } }, headers: { default: header }, footers: { default: footer }, children }], name);
}
