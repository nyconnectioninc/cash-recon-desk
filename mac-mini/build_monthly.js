// Monthly Sales + Checks Summary builder (port of the v6 Python builder).
// usage: node build_monthly.js <Sales_By_Invoice.xlsx> <YYYY-MM> <outDir>
// Writes Monthly_Sales_Summary_YYYY-MM.html/.xlsx and Monthly_Checks_Summary_YYYY-MM.html/.xlsx into outDir.
const ExcelJS = require('exceljs');
const fs = require('fs'), path = require('path');
const CARD = ['Discover', 'Debit PIN', 'American Express', 'Pay Anywhere', 'Credit/Debit', 'RQM Off Line Rekey (non integrated)', 'Visa', 'MasterCard', 'Debit'];
const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];

// Python-style half-to-even rounding of a value already rounded to cents
function roundHalfEven(x) { const f = Math.floor(x), d = x - f; if (Math.abs(d - 0.5) < 1e-9) return f % 2 === 0 ? f : f + 1; return Math.round(x); }
const xlDate = (v) => (v instanceof Date ? v : typeof v === 'number' ? new Date(Math.round((v - 25569) * 86400000)) : new Date(v));   // Excel serial -> Date (wall-clock time as UTC)
const r2 = (n) => Math.round(n * 100) / 100;
const M = (n) => (n <= -0.5 ? '-$' : '$') + roundHalfEven(Math.abs(r2(n))).toLocaleString('en-US');
const pct = (a, b) => (!b ? 0 : roundHalfEven(100 * a / b));

async function readInvoices(file) {
  const wb = new ExcelJS.stream.xlsx.WorkbookReader(file, { sharedStrings: 'cache', hyperlinks: 'ignore', styles: 'ignore', worksheets: 'emit' });
  let header = null; const rows = []; let sheetNo = 0;
  for await (const ws of wb) {
    sheetNo++;
    if (sheetNo > 1) { for await (const _ of ws) {} continue; }   // only the first sheet ("Sales By Invoice")
    for await (const row of ws) {
      const v = row.values.slice(1).map(c => (c && typeof c === 'object' && !(c instanceof Date)) ? (c.result !== undefined ? c.result : c.text !== undefined ? c.text : c) : c);
      if (!header) { header = v.map(x => String(x == null ? '' : x)); continue; }
      if (v[0] == null) continue;
      rows.push(v);
    }
  }
  if (!header || !header.includes('Invoiced At')) throw new Error('Not a Sales By Invoice export (no "Invoiced At" column)');
  return { header, rows };
}

function compute({ header, rows }) {
  const ix = Object.fromEntries(header.map((k, i) => [k, i]));
  const g = (r, k) => (k in ix ? Number(r[ix[k]]) || 0 : 0);
  const S = new Map(), co = {}, C = new Map(), det = [], allst = new Set();
  for (const r of rows) {
    const st = String(r[ix['Invoiced At']]).trim().replace(/^Wireless Zone /, ''); allst.add(st);
    co[st] = String(r[ix['District']]).trim();
    const cash = g(r, 'Cash'), card = CARD.reduce((s, k) => s + g(r, k), 0), chk = g(r, 'Check'), nr = g(r, 'Non-Revenue Sales');
    const paid = cash + card, p = paid === 0 ? 0 : Math.max(0, Math.min(1, nr / paid));
    if (!S.has(st)) S.set(st, { tc: 0, tk: 0, chk: 0, nr: 0, cnr: 0, knr: 0 });
    const d = S.get(st); d.tc += cash; d.tk += card; d.chk += chk; d.nr += nr; d.cnr += cash * p; d.knr += card * p;
    if (chk) {
      if (!C.has(st)) C.set(st, { net: 0, n: 0, gross: 0, rn: 0, ramt: 0 });
      const c = C.get(st); c.net += chk;
      if (chk > 0) { c.n++; c.gross += chk; } else { c.rn++; c.ramt += chk; }
      det.push([xlDate(r[ix['Created On']]), co[st], st, r[ix['Invoice #']], String(r[ix['Tendered By']] || ''), chk, g(r, 'Non-Revenue Sales'), g(r, 'Invoice Total')]);
    }
  }
  const st = new Map();
  for (const [k, d] of S) st.set(k, { co: co[k], rc: d.tc - d.cnr, rk: d.tk - d.knr, nr: d.nr, cnr: d.cnr, knr: d.knr, tc: d.tc, tk: d.tk, chk: d.chk, rev: (d.tc - d.cnr) + (d.tk - d.knr), in: d.tc + d.tk });
  return { st, co, C, det, allst };
}
const agg = (items) => { const a = {}; for (const v of items) for (const [k, x] of Object.entries(v)) if (k !== 'co') a[k] = (a[k] || 0) + x; return a; };
const groupBy = (m, fn) => { const o = new Map(); for (const [k, v] of m) { const c = fn(k, v); if (!o.has(c)) o.set(c, []); o.get(c).push([k, v]); } return o; };

const F = 'Arial,sans-serif';
function three(a, b, c, size, color, bold = true) {
  const w = bold ? 'font-weight:bold;' : '';
  return `<table width="100%" cellpadding="0" cellspacing="0" style="font-family:${F}"><tr>` +
    `<td width="33%" align="left" style="font-size:${size}px;${w}color:${color}">${M(a)}</td>` +
    `<td width="33%" align="center" style="font-size:${size}px;${w}color:${color}">${M(b)}</td>` +
    `<td width="33%" align="right" style="font-size:${size}px;${w}color:${color}">${M(c)}</td></tr></table>`;
}
const HDR3 = '<table width="100%" cellpadding="0" cellspacing="0"><tr><td width="33%" align="left" style="font:bold 11px Arial,sans-serif;color:#1E8E3E">① Revenue</td>' +
  '<td width="33%" align="center" style="font:bold 11px Arial,sans-serif;color:#0A58CA">② Non-rev</td><td width="33%" align="right" style="font:bold 11px Arial,sans-serif;color:#C25E00">③ Cash non-rev</td></tr></table>';
const bar = (cp, h) => `<table width="100%" cellpadding="0" cellspacing="0" style="margin-top:4px"><tr><td width="${cp}%" bgcolor="#0F7B3F" style="height:${h}px;font-size:1px;line-height:1px">&nbsp;</td>` +
  `<td width="${100 - cp}%" bgcolor="#3B5BDB" style="height:${h}px;font-size:1px;line-height:1px">&nbsp;</td></tr></table>`;
const cardRow = (label, sub, val, border, bg = '#FFFFFF', fg = '#16181D', subc = '#5B6070') =>
  `<tr><td bgcolor="${bg}" style="padding:12px 14px;border-left:5px solid ${border};border-bottom:1px solid #E3E5EA"><table width="100%" cellpadding="0" cellspacing="0"><tr>` +
  `<td style="font:bold 14px Arial,sans-serif;color:${fg}">${label}<br><span style="font:12px Arial,sans-serif;color:${subc}">${sub}</span></td>` +
  `<td align="right" style="font:bold 22px Arial,sans-serif;color:${fg};white-space:nowrap">${val}</td></tr></table></td></tr>`;
const section = (title, sub = '') => `<tr><td bgcolor="#FFFFFF" style="padding:22px 14px 6px;font:bold 17px Arial,sans-serif;color:#16181D">${title}${sub ? `<br><span style="font:12px Arial,sans-serif;color:#5B6070">${sub}</span>` : ''}</td></tr>`;
const HEAD = '<!doctype html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><meta name="color-scheme" content="light"><meta name="supported-color-schemes" content="light"></head>' +
  '<body style="margin:0;padding:0;background:#EEF0F3"><table width="100%" cellpadding="0" cellspacing="0" bgcolor="#EEF0F3"><tr><td align="center" style="padding:12px 6px"><table width="100%" cellpadding="0" cellspacing="0" bgcolor="#FFFFFF" style="max-width:640px">';
const TAIL = '</table></td></tr></table></body></html>';
const plural = (n) => `${n} store${n !== 1 ? 's' : ''}`;

function salesHtml(st, ym) {
  const [y, m] = ym.split('-').map(Number), mon = MONTHS[m - 1], ab = mon.slice(0, 3), last = new Date(y, m, 0).getDate();
  const T = agg(st.values()), cos = groupBy(st, (k, v) => v.co);
  const CT = new Map([...cos].map(([c, L]) => [c, agg(L.map(x => x[1]))]));
  const order = [...cos.keys()].sort((a, b) => CT.get(b).rev - CT.get(a).rev);
  const o = [HEAD,
    `<tr><td bgcolor="#16181D" style="padding:18px 16px;font:bold 11px Arial,sans-serif;color:#B9BDC7;letter-spacing:1px">NY CONNECTION · MONTHLY SALES<br><span style="font:bold 24px Arial,sans-serif;color:#FFFFFF;letter-spacing:0">${mon} ${y}</span><br><span style="font:13px Arial,sans-serif;color:#B9BDC7;letter-spacing:0">${ab} 1–${last} · ${st.size} stores · ${cos.size} companies</span></td></tr>`,
    section('All stores'),
    cardRow('① Revenue (cash + card)', `Cash ${M(T.rc)} · Card ${M(T.rk)}`, M(T.rev), '#1E8E3E'),
    cardRow('② Non-revenue', 'Bill payments + buyouts', M(T.nr), '#0A58CA'),
    cardRow('③ Cash on non-revenue', `${pct(T.cnr, T.nr)}% of non-revenue paid in cash · part of ②`, M(T.cnr), '#C25E00'),
    cardRow('Total collected (cash + card)', `Revenue + non-revenue · <b style='color:#FFFFFF'>Total cash ${M(T.tc)}</b> (should reach Brinks)`, M(T.in), '#16181D', '#16181D', '#FFFFFF', '#B9BDC7'),
    section('Money coming in: cash vs card', `Everything customers paid in ${mon}, sales and bill pay combined`)];
  const cp = pct(T.tc, T.in), td = 'padding:6px 0;border-bottom:1px solid #EEF0F3';
  o.push(`<tr><td bgcolor="#FFFFFF" style="padding:6px 14px 14px"><table width="100%" cellpadding="0" cellspacing="0"><tr><td width="50%" style="font:bold 12px Arial,sans-serif;color:#0F7B3F">CASH</td><td width="50%" align="right" style="font:bold 12px Arial,sans-serif;color:#3B5BDB">CARD</td></tr>` +
    `<tr><td style="font:bold 24px Arial,sans-serif;color:#16181D">${M(T.tc)}<br><span style="font:13px Arial,sans-serif;color:#5B6070">${cp}% of money in</span></td><td align="right" style="font:bold 24px Arial,sans-serif;color:#16181D">${M(T.tk)}<br><span style="font:13px Arial,sans-serif;color:#5B6070">${100 - cp}% of money in</span></td></tr></table>` +
    bar(cp, 14) +
    `<table width="100%" cellpadding="0" cellspacing="0" style="margin-top:12px;font:13px Arial,sans-serif;color:#16181D"><tr><td style="padding:6px 0;border-bottom:1px solid #E3E5EA;color:#5B6070">Where it came from</td><td align="right" style="padding:6px 0;border-bottom:1px solid #E3E5EA;color:#0F7B3F;font-weight:bold">Cash</td><td align="right" style="padding:6px 0;border-bottom:1px solid #E3E5EA;color:#3B5BDB;font-weight:bold">Card</td></tr>` +
    `<tr><td style="${td}">Sales (revenue)</td><td align="right" style="${td}">${M(T.rc)}</td><td align="right" style="${td}">${M(T.rk)}</td></tr>` +
    `<tr><td style="${td}">Bill pay + buyouts</td><td align="right" style="${td}">${M(T.cnr)}</td><td align="right" style="${td}">${M(T.knr)}</td></tr>` +
    `<tr><td style="padding:6px 0;font-weight:bold">Total</td><td align="right" style="padding:6px 0;font-weight:bold">${M(T.tc)}</td><td align="right" style="padding:6px 0;font-weight:bold">${M(T.tk)}</td></tr></table>` +
    `<div style="font:12px/17px Arial,sans-serif;color:#5B6070;padding-top:8px"><b style="color:#16181D">${pct(T.cnr, T.tc)}% of all cash came from bill payments</b>, not sales. Sales are ${pct(T.rk, T.rev)}% card. Plus ${M(T.chk)} in checks (not included).</div></td></tr>`);
  o.push(section('By company', 'Highest revenue first'));
  o.push(`<tr><td bgcolor="#FFFFFF" style="padding:4px 14px 6px;border-bottom:2px solid #16181D">${HDR3}</td></tr>`);
  for (const c of order) {
    const a = CT.get(c), n = cos.get(c).length, p = pct(a.tc, a.in);
    o.push(`<tr><td bgcolor="#FFFFFF" style="padding:10px 14px;border-bottom:1px solid #E3E5EA;font:bold 14px Arial,sans-serif;color:#16181D">${c}<br><span style="font:12px Arial,sans-serif;color:#5B6070">${plural(n)} · money in ${M(a.in)}</span><br>` +
      `<span style="font:bold 12px Arial,sans-serif;color:#0F7B3F">Cash ${M(a.tc)} (${p}%)</span><span style="font:12px Arial,sans-serif;color:#5B6070"> · </span><span style="font:bold 12px Arial,sans-serif;color:#3B5BDB">Card ${M(a.tk)} (${100 - p}%)</span>` +
      bar(p, 6) + three(a.rev, a.nr, a.cnr, 15, '#16181D') + '</td></tr>');
  }
  o.push(`<tr><td bgcolor="#16181D" style="padding:10px 14px;font:bold 14px Arial,sans-serif;color:#FFFFFF">All companies${three(T.rev, T.nr, T.cnr, 15, '#FFFFFF')}</td></tr>`);
  o.push(section('By store', "Each company's stores, highest revenue first, with the company total underneath"));
  for (const c of order) {
    const n = cos.get(c).length, a = CT.get(c);
    o.push(`<tr><td bgcolor="#F2F3F5" style="padding:16px 14px 6px;border-top:3px solid #16181D;font:bold 15px Arial,sans-serif;color:#16181D">${c} <span style="font:12px Arial,sans-serif;color:#5B6070">· ${plural(n)}</span><div style="padding-top:6px">${HDR3}</div></td></tr>`);
    for (const [k, v] of [...cos.get(c)].sort((x, z) => z[1].rev - x[1].rev)) {
      o.push(`<tr><td style="padding:8px 14px;border-bottom:1px solid #eee;font:bold 13px Arial">${k}<br><span style="font:11px Arial;color:#888">cash ${M(v.tc)} (${pct(v.tc, v.in)}%) · card ${M(v.tk)}</span>` +
        `<table width="100%" cellpadding="0" cellspacing="0"><tr><td width="33%" align="left" style="font:14px Arial;color:#16181D">${M(v.rev)}</td><td width="33%" align="center" style="font:14px Arial;color:#16181D">${M(v.nr)}</td><td width="33%" align="right" style="font:14px Arial;color:#16181D">${M(v.cnr)}</td></tr></table></td></tr>`);
    }
    o.push(`<tr><td bgcolor="#E9EBEF" style="padding:8px 14px;font:bold 13px Arial,sans-serif;color:#16181D">${c} total${three(a.rev, a.nr, a.cnr, 14, '#16181D')}</td></tr>`);
  }
  o.push(`<tr><td bgcolor="#FFFFFF" style="padding:16px 14px;font:12px/18px Arial,sans-serif;color:#5B6070"><b style="color:#16181D">What the numbers mean</b><br><b style="color:#1E8E3E">① Revenue</b> — what customers paid by cash or card for products and services (tax included).<br><b style="color:#0A58CA">② Non-rev</b> — bill payments, buyouts and other non-revenue items.<br><b style="color:#C25E00">③ Cash non-rev</b> — the part of ② paid in cash (already inside ②).<br><b style="color:#16181D">Money in</b> = everything customers paid by cash or card (sales + bill pay). <b style="color:#16181D">Cash</b> should match Brinks deposits for the month.<br>Checks (${M(T.chk)}) are not included. Source: RQ Sales by Invoice, every invoice for the month.<br><br>📎 Excel attached with cents and the cash/card split for every store.</td></tr>` + TAIL);
  return { html: o.join(''), T };
}

function checksHtml(D, ym) {
  const [y, m] = ym.split('-').map(Number), mon = MONTHS[m - 1], ab = mon.slice(0, 3), last = new Date(y, m, 0).getDate();
  const S = D.C, T = { net: 0, n: 0, gross: 0, rn: 0, ramt: 0 };
  for (const v of S.values()) for (const k in T) T[k] += v[k];
  const cos = groupBy(S, (k) => D.co[k]);
  const CT = new Map([...cos].map(([c, L]) => [c, { net: L.reduce((s, x) => s + x[1].net, 0), n: L.reduce((s, x) => s + x[1].n, 0), rn: L.reduce((s, x) => s + x[1].rn, 0), ramt: L.reduce((s, x) => s + x[1].ramt, 0), stores: L.length }]));
  const order = [...cos.keys()].sort((a, b) => CT.get(b).net - CT.get(a).net);
  const two = (a, b, c, size, color, bold = true) => { const w = bold ? 'font-weight:bold;' : ''; return `<table width="100%" cellpadding="0" cellspacing="0" style="font-family:Arial,sans-serif"><tr>` +
    `<td width="40%" align="left" style="font-size:${size}px;${w}color:${color}">${a}</td><td width="30%" align="center" style="font-size:${size}px;${w}color:${color}">${b}</td>` +
    `<td width="30%" align="right" style="font-size:${size}px;${w}color:${color}">${c}</td></tr></table>`; };
  const HDR = '<table width="100%" cellpadding="0" cellspacing="0"><tr><td width="40%" align="left" style="font:bold 11px Arial,sans-serif;color:#6741D9">Checks (net)</td>' +
    '<td width="30%" align="center" style="font:bold 11px Arial,sans-serif;color:#16181D"># check payments</td><td width="30%" align="right" style="font:bold 11px Arial,sans-serif;color:#C92A2A">Check refunds</td></tr></table>';
  const rf = (n, a) => (n ? `${n} · ${M(Math.abs(a))}` : '—');
  const num = (n) => n.toLocaleString('en-US');
  const o = [HEAD,
    `<tr><td bgcolor="#16181D" style="padding:18px 16px;font:bold 11px Arial,sans-serif;color:#B9BDC7;letter-spacing:1px">NY CONNECTION · MONTHLY CHECKS<br><span style="font:bold 24px Arial,sans-serif;color:#FFFFFF;letter-spacing:0">${mon} ${y}</span><br><span style="font:13px Arial,sans-serif;color:#B9BDC7;letter-spacing:0">${ab} 1–${last} · ${S.size} of ${D.allst.size} stores took checks</span></td></tr>`,
    section('All stores'),
    cardRow('Paid by check (net)', `${M(T.gross)} in checks taken − ${M(-T.ramt)} refunded by check`, M(T.net), '#6741D9'),
    cardRow('Check payments', `Average check ${M(T.gross / Math.max(1, T.n))}`, num(T.n), '#16181D'),
    cardRow('Check refunds', `${M(-T.ramt)} given back by check`, num(T.rn), '#C92A2A'),
    section('By company', 'Highest check total first'),
    `<tr><td bgcolor="#FFFFFF" style="padding:4px 14px 6px;border-bottom:2px solid #16181D">${HDR}</td></tr>`];
  for (const c of order) { const a = CT.get(c);
    o.push(`<tr><td bgcolor="#FFFFFF" style="padding:10px 14px;border-bottom:1px solid #E3E5EA;font:bold 14px Arial,sans-serif;color:#16181D">${c}<br><span style="font:12px Arial,sans-serif;color:#5B6070">${plural(a.stores)} took checks</span>` + two(M(a.net), num(a.n), rf(a.rn, a.ramt), 15, '#16181D') + '</td></tr>'); }
  o.push(`<tr><td bgcolor="#16181D" style="padding:10px 14px;font:bold 14px Arial,sans-serif;color:#FFFFFF">All companies${two(M(T.net), num(T.n), rf(T.rn, T.ramt), 15, '#FFFFFF')}</td></tr>`);
  o.push(section('By store', 'Every store that took a check, highest total first'));
  for (const c of order) {
    o.push(`<tr><td bgcolor="#F2F3F5" style="padding:16px 14px 6px;border-top:3px solid #16181D;font:bold 15px Arial,sans-serif;color:#16181D">${c}<div style="padding-top:6px">${HDR}</div></td></tr>`);
    for (const [k, v] of [...cos.get(c)].sort((x, z) => z[1].net - x[1].net))
      o.push(`<tr><td style="padding:8px 14px;border-bottom:1px solid #eee;font:bold 13px Arial">${k}` + two(M(v.net), num(v.n), rf(v.rn, v.ramt), 14, '#16181D', false) + '</td></tr>');
  }
  o.push(`<tr><td bgcolor="#FFFFFF" style="padding:16px 14px;font:12px/18px Arial,sans-serif;color:#5B6070"><b style="color:#16181D">What the numbers mean</b><br><b style="color:#6741D9">Checks (net)</b> — money taken by check, minus refunds given back by check.<br><b style="color:#16181D"># check payments</b> — invoices paid (fully or partly) by check.<br><b style="color:#C92A2A">Check refunds</b> — invoices where a check payment was reversed or refunded.<br>Stores with no checks are not listed. Source: RQ Sales by Invoice, every invoice for the month.<br><br>📎 Excel attached with every check transaction (date, store, invoice #, employee, amount).</td></tr>` + TAIL);
  return { html: o.join(''), T, cos };
}

function styleSheet(ws, widths, moneyCols, { pctCol, dateCol, freeze } = {}) {
  ws.views = [{ state: 'frozen', xSplit: freeze || 0, ySplit: 1 }];
  widths.forEach((w, i) => { ws.getColumn(i + 1).width = w; });
  ws.getRow(1).height = 45;
  ws.getRow(1).eachCell(c => { c.font = { name: 'Arial', bold: true, color: { argb: 'FFFFFFFF' } }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF16181D' } }; c.alignment = { wrapText: true, vertical: 'middle' }; });
  ws.eachRow((row, i) => {
    if (i === 1) return;
    const tot = String(row.getCell(2).value || '').endsWith(' total') || row.getCell(1).value === 'All companies';
    row.eachCell({ includeEmpty: true }, (c, col) => {
      c.font = { name: 'Arial', bold: tot };
      if (tot) c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE9EBEF' } };
      if (moneyCols.includes(col)) c.numFmt = '$#,##0.00;[Red]-$#,##0.00';
      if (col === pctCol) c.numFmt = '0%';
      if (col === dateCol) c.numFmt = 'm/d/yyyy h:mm AM/PM';
    });
  });
}

async function salesXlsx(st, ym, file) {
  const [y, m] = ym.split('-').map(Number), mon = `${MONTHS[m - 1]} ${y}`;
  const H = ['Company', 'Stores', '① Revenue (cash + card)', 'Revenue — cash', 'Revenue — card', '② Non-revenue (bill pay, buyouts)', '③ Cash on non-revenue', 'Total cash in (sales + bill pay)', 'Total card in (sales + bill pay)', 'Cash % of money in', 'Total money in (cash + card)', 'Checks (not in columns)'];
  const row = (a) => [a.rev, a.rc, a.rk, a.nr, a.cnr, a.tc, a.tk, a.in ? a.tc / a.in : 0, a.in, a.chk];
  const cos = groupBy(st, (k, v) => v.co), names = [...cos.keys()].sort();
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('By company'); ws.addRow(H);
  for (const c of names) ws.addRow([c, cos.get(c).length, ...row(agg(cos.get(c).map(x => x[1])))]);
  ws.addRow(['All companies', st.size, ...row(agg(st.values()))]);
  const ws2 = wb.addWorksheet('By store'); ws2.addRow(['Company', 'Store', ...H.slice(2)]);
  for (const c of names) {
    for (const [k, v] of [...cos.get(c)].sort((x, z) => (x[0] < z[0] ? -1 : 1))) ws2.addRow([c, k, ...row(v)]);
    ws2.addRow([c, `${c} total`, ...row(agg(cos.get(c).map(x => x[1])))]);
  }
  styleSheet(ws, [32, 8, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16], [3, 4, 5, 6, 7, 8, 9, 11, 12], { pctCol: 10, freeze: 1 });
  styleSheet(ws2, [28, 40, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16], [3, 4, 5, 6, 7, 8, 9, 11, 12], { pctCol: 10, freeze: 2 });
  const ws3 = wb.addWorksheet('How it works'); ws3.getColumn(1).width = 120;
  [`Monthly Sales Summary — ${mon}`, '', `Source: RQ "Sales by Invoice" report, Last Month, all ${st.size} stores, every invoice.`,
    '① Revenue (cash + card): money customers paid by cash or card on revenue items, including sales tax.',
    '② Non-revenue: RQ "Non-Revenue Sales" — bill payments, device buyouts/trade-in payoffs and other non-revenue SKUs.',
    '③ Cash on non-revenue: the cash part of ②. On invoices mixing revenue and non-revenue, cash is split in proportion.',
    'Total cash taken in = revenue cash + non-revenue cash — this is what should reach the Brinks safe. Total collected = all cash + card customers paid.',
    'Checks are shown separately and are not in any of the three columns. Verizon rebates (Ven Reb Act) are not customer payments and are excluded.']
    .forEach((t, i) => { const r = ws3.addRow([t]); r.getCell(1).font = { name: 'Arial', bold: i === 0, size: i === 0 ? 14 : 10 }; });
  await wb.xlsx.writeFile(file);
}

async function checksXlsx(D, ym, file) {
  const S = D.C, cos = groupBy(S, (k) => D.co[k]), names = [...cos.keys()].sort();
  const wb = new ExcelJS.Workbook(); const ws = wb.addWorksheet('By store');
  ws.addRow(['Company', 'Store', 'Checks (net)', '# check payments', 'Checks taken (gross)', '# check refunds', 'Refunded by check']);
  const T = { net: 0, n: 0, gross: 0, rn: 0, ramt: 0 };
  for (const c of names) for (const [k, v] of [...cos.get(c)].sort((x, z) => (x[0] < z[0] ? -1 : 1))) { ws.addRow([c, k, v.net, v.n, v.gross, v.rn, v.ramt]); for (const q in T) T[q] += v[q]; }
  ws.addRow(['All companies', '', T.net, T.n, T.gross, T.rn, T.ramt]);
  const ws2 = wb.addWorksheet('Check transactions');
  ws2.addRow(['Date', 'Company', 'Store', 'Invoice #', 'Tendered by', 'Check amount', 'Non-revenue on invoice', 'Invoice total']);
  for (const d of [...D.det].sort((a, b) => (a[2] < b[2] ? -1 : a[2] > b[2] ? 1 : a[0] - b[0]))) ws2.addRow(d);
  styleSheet(ws, [30, 40, 16, 12, 16, 12, 16], [3, 5, 7]);
  styleSheet(ws2, [20, 30, 40, 16, 24, 14, 16, 14], [6, 7, 8], { dateCol: 1 });
  await wb.xlsx.writeFile(file);
}

(async () => {
  const [file, ym, outDir] = process.argv.slice(2);
  if (!file || !/^\d{4}-\d{2}$/.test(ym || '') || !outDir) { console.error('usage: node build_monthly.js <invoices.xlsx> <YYYY-MM> <outDir>'); process.exit(2); }
  const data = await readInvoices(file);
  const D = compute(data);
  // Guard: the report must be for the month we're labelling (most invoices dated in that month)
  const ixC = data.header.indexOf('Created On'), inMonth = data.rows.filter(r => { const d = xlDate(r[ixC]); return !isNaN(d) && d.toISOString().slice(0, 7) === ym; }).length;
  if (inMonth < data.rows.length * 0.9) throw new Error(`Report is not for ${ym}: only ${inMonth} of ${data.rows.length} invoices are dated in that month`);
  fs.mkdirSync(outDir, { recursive: true });
  const s = salesHtml(D.st, ym), c = checksHtml(D, ym);
  fs.writeFileSync(path.join(outDir, `Monthly_Sales_Summary_${ym}.html`), s.html);
  fs.writeFileSync(path.join(outDir, `Monthly_Checks_Summary_${ym}.html`), c.html);
  await salesXlsx(D.st, ym, path.join(outDir, `Monthly_Sales_Summary_${ym}.xlsx`));
  await checksXlsx(D, ym, path.join(outDir, `Monthly_Checks_Summary_${ym}.xlsx`));
  console.log(`BUILT ${ym}: ${data.rows.length} invoices, ${D.st.size} stores, revenue ${M(s.T.rev)}, cash ${M(s.T.tc)}, checks ${M(c.T.net)} (${c.T.n} payments)`);
})().catch(e => { console.error('BUILD ERROR ' + e.message); process.exit(1); });
