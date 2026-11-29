// HTML e-mails (light theme, JESA navy accents, single column ≤ 640px — design-system/MASTER.md §10).
// Tables and inline styles only: e-mail clients ignore most CSS.
import { t } from '../../web/i18n.js';

const C = {
  bg: '#F8FAFC', card: '#FFFFFF', border: '#E2E8F0', text: '#1E293B', text2: '#475569', navy: '#253C8D',
  soft: '#EAF0FB', cyan: '#00BBED', lateBg: '#FFEDD5', lateFg: '#9A3412',
};
const ST = { open: ['#E2E8F0', '#334155'], in_progress: ['#DBEAFE', '#1E40AF'], waiting: ['#EDE9FE', '#5B21B6'], done: ['#D1FAE5', '#065F46'], cancelled: ['#F1F5F9', '#64748B'] };
export const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const font = 'font-family:Inter,Segoe UI,Arial,sans-serif;';

export function badge(text, [bg, fg]) {
  return `<span style="display:inline-block;padding:2px 8px;border-radius:999px;background:${bg};color:${fg};font-size:12px;font-weight:600;white-space:nowrap">${esc(text)}</span>`;
}
export const statusBadge = (a, lang) => badge(t(`st_${a.status}`, {}, lang), ST[a.status] || ST.open)
  + (a.overdue ? ` ${badge(t('lateBy', { n: a.days_late }, lang), [C.lateBg, C.lateFg])}` : '');
export function button(href, label) {
  return `<table role="presentation" cellpadding="0" cellspacing="0" style="margin:20px 0 4px"><tr><td style="background:${C.navy};border-radius:10px">
    <a href="${esc(href)}" style="display:inline-block;padding:12px 20px;color:#FFFFFF;text-decoration:none;font-weight:600;${font}font-size:15px">${esc(label)}</a></td></tr></table>`;
}
export function h2(text) { return `<h2 style="margin:24px 0 8px;font-size:16px;color:${C.navy};${font}">${esc(text)}</h2>`; }
export function p(html, muted = false) { return `<p style="margin:0 0 10px;font-size:14px;line-height:1.5;color:${muted ? C.text2 : C.text};${font}">${html}</p>`; }
export function list(items) { return items.length ? `<ul style="margin:0 0 10px;padding-left:20px;${font}font-size:14px;line-height:1.5;color:${C.text}">${items.map((i) => `<li style="margin:0 0 4px">${i}</li>`).join('')}</ul>` : p('—', true); }
export function table(head, rows, widths = []) {
  const th = head.map((h, i) => `<th align="left" style="padding:8px;background:${C.soft};color:${C.navy};font-size:12px;font-weight:600;border-bottom:1px solid ${C.border};${widths[i] ? `width:${widths[i]};` : ''}">${esc(h)}</th>`).join('');
  const tr = rows.map((r) => `<tr>${r.map((c) => `<td valign="top" style="padding:8px;border-bottom:1px solid ${C.border};font-size:13px;color:${C.text}">${c}</td>`).join('')}</tr>`).join('');
  return `<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse;border:1px solid ${C.border};border-radius:8px;${font}">${th ? `<tr>${th}</tr>` : ''}${tr}</table>`;
}
export function kpis(items) {
  return `<table role="presentation" width="100%" cellpadding="0" cellspacing="6" style="${font}"><tr>${items.map(([label, value, late]) => `
    <td style="background:${late ? C.lateBg : C.soft};border-radius:10px;padding:10px 12px" valign="top">
      <div style="font-size:12px;color:${late ? C.lateFg : C.text2};font-weight:600">${esc(label)}</div>
      <div style="font-size:22px;font-weight:700;color:${late ? C.lateFg : C.navy}">${esc(value)}</div></td>`).join('')}</tr></table>`;
}
// Full message: header, title, content, footer.
export function wrap({ title, preheader = '', body, lang, appName, footerNote = '' }) {
  return `<!doctype html><html lang="${lang}"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><meta name="color-scheme" content="light only"><title>${esc(title)}</title></head>
<body style="margin:0;padding:0;background:${C.bg}">
<span style="display:none;max-height:0;overflow:hidden;opacity:0">${esc(preheader)}</span>
<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:${C.bg}"><tr><td align="center" style="padding:24px 12px">
  <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:640px;background:${C.card};border:1px solid ${C.border};border-radius:14px;overflow:hidden">
    <tr><td style="height:4px;background:${C.cyan};font-size:0;line-height:0">&nbsp;</td></tr>
    <tr><td style="padding:18px 24px 6px;${font}"><span style="font-size:20px;font-weight:800;color:${C.navy};letter-spacing:.5px">JESA</span>
      <span style="color:#CBD5E1;padding:0 8px">|</span><span style="font-size:14px;font-weight:600;color:${C.navy}">${esc(appName)}</span></td></tr>
    <tr><td style="padding:6px 24px 24px">
      <h1 style="margin:8px 0 14px;font-size:20px;line-height:1.3;color:${C.text};${font}">${esc(title)}</h1>
      ${body}
    </td></tr>
    <tr><td style="padding:14px 24px;border-top:1px solid ${C.border};background:${C.bg};${font}font-size:12px;color:${C.text2}">${esc(footerNote || t('mailFooter', {}, lang))}</td></tr>
  </table>
</td></tr></table></body></html>`;
}
