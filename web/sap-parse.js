// Reading the daily SAP KPI file (.xlsx or .csv). Shared by the upload dialog (browser, window.ExcelJS) and the
// automatic Google Drive import (jobs/run.mjs, exceljs from npm). No browser APIs here.
// File layout: one row per bloc (column with the bloc's "name in the SAP file"), one column per KPI whose header
// starts with the KPI code (P01…P14, Q01…Q08) or is the KPI's French / English name.

export const normName = (s) => String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().replace(/[^A-Z0-9]+/g, '');
export const cellText = (c) => {
  const v = c?.value;
  if (v === null || v === undefined) return '';
  if (typeof v === 'object') { if (v.richText) return v.richText.map((r) => r.text).join(''); if ('result' in v) return String(v.result ?? ''); if (v.text) return String(v.text); }
  return String(v);
};
export function cellNumber(c) {
  let v = c?.value;
  if (v && typeof v === 'object') v = 'result' in v ? v.result : v.richText ? v.richText.map((r) => r.text).join('') : v.text;
  if (v === null || v === undefined || v === '') return null;
  if (typeof v === 'number') return /%/.test(c.numFmt || '') ? Math.round(v * 10000) / 100 : v;
  const s = String(v).trim().replace(/\s/g, '').replace(',', '.');
  if (!s || /^(NA|N\/A|-|—)$/i.test(s)) return null;
  const n = parseFloat(s.replace('%', ''));
  return Number.isFinite(n) ? n : null;
}

// CSV → a worksheet in the given (empty) ExcelJS workbook. Separator ; , or tab (guessed from the first line); quotes allowed.
export function csvIntoWorkbook(text, wb) {
  const src = String(text).replace(/^﻿/, '');
  const first = src.split(/\r?\n/, 1)[0] || '';
  const sep = [';', '\t', ','].map((s) => [s, first.split(s).length]).sort((a, b) => b[1] - a[1])[0][0];
  const rows = []; let row = [], cur = '', q = false;
  for (let i = 0; i < src.length; i++) {
    const ch = src[i];
    if (q) { if (ch === '"') { if (src[i + 1] === '"') { cur += '"'; i++; } else q = false; } else cur += ch; continue; }
    if (ch === '"') q = true;
    else if (ch === sep) { row.push(cur); cur = ''; }
    else if (ch === '\n' || ch === '\r') { if (ch === '\r' && src[i + 1] === '\n') i++; row.push(cur); rows.push(row); row = []; cur = ''; }
    else cur += ch;
  }
  if (cur !== '' || row.length) { row.push(cur); rows.push(row); }
  const ws = wb.addWorksheet('CSV');
  for (const r of rows) ws.addRow(r.map((v) => v.trim()));
  return wb;
}

// kpis: the active SAP KPIs (all projects); blocs: blocs with a sap_entity.
// Returns { matched: [{ bloc, values: Map(code → value) }], unknownRows, columns, missingCodes, missingBlocs, sheet } or null.
export function parseSapSheet(wb, kpis, blocs) {
  const codes = [...new Set(kpis.map((k) => k.code))];
  const byName = new Map(kpis.flatMap((k) => [[normName(k.name_fr), k.code], [normName(k.name_en), k.code]]));
  const codeOf = (txt) => {
    const m = String(txt).trim().match(/^([A-Z]\d{2})\b/i);
    if (m && codes.includes(m[1].toUpperCase())) return m[1].toUpperCase();
    return byName.get(normName(txt)) || null;
  };
  let best = null;
  wb.eachSheet((ws) => {
    for (let r = 1; r <= Math.min(ws.rowCount, 15); r++) {
      const cols = new Map();
      ws.getRow(r).eachCell((c, ci) => { const code = codeOf(cellText(c)); if (code && ![...cols.values()].includes(code)) cols.set(ci, code); });
      if (cols.size >= 3 && (!best || cols.size > best.cols.size)) best = { ws, header: r, cols };
    }
  });
  if (!best) return null;
  const linked = blocs.filter((b) => b.active !== false && b.sap_entity);
  const entityCol = (() => { let ci = 1; best.ws.getRow(best.header).eachCell((c, i) => { if (/entit|entity|bloc/i.test(cellText(c)) && ci === 1) ci = i; }); return ci; })();
  const matched = [], unknownRows = [];
  for (let r = best.header + 1; r <= best.ws.rowCount; r++) {
    const row = best.ws.getRow(r);
    const name = cellText(row.getCell(entityCol)).trim();
    if (!name) continue;
    const bloc = linked.find((b) => normName(b.sap_entity) === normName(name));
    if (!bloc) { unknownRows.push(name); continue; }
    if (matched.some((m) => m.bloc.id === bloc.id)) continue; // first row wins
    const values = new Map();
    for (const [ci, code] of best.cols) values.set(code, cellNumber(row.getCell(ci)));
    matched.push({ bloc, values });
  }
  return { matched, unknownRows, columns: best.cols, missingCodes: codes.filter((c) => ![...best.cols.values()].includes(c)),
    missingBlocs: linked.filter((b) => !matched.some((m) => m.bloc.id === b.id)), sheet: best.ws.name };
}

// Rows to save: one per KPI of the bloc's project that has a column in the file.
export function sapRows(parsed, kpis, day) {
  const rows = [];
  for (const m of parsed.matched) {
    for (const k of kpis.filter((x) => x.project_id === m.bloc.project_id && x.active !== false)) {
      if (!m.values.has(k.code)) continue;
      rows.push({ sap_kpi_id: k.id, bloc_id: m.bloc.id, day, value: m.values.get(k.code) });
    }
  }
  return rows;
}
