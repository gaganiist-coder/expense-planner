// Builds one Excel workbook for one project. Works in the browser and in Node (for the sample).
(function (root) {
  const CATS = ['Hotel', 'Taxi', 'Flight', 'Food', 'Entertainment', 'Other'];
  const G = 'FF00A86B', Y = 'FFFFF2A8', NF = '#,##0.00', EF = '€#,##0.00';
  const safe = s => String(s).replace(/[^\p{L}\p{N} ._-]/gu, '').replace(/\s+/g, ' ').trim() || 'Project';
  const dt = s => s ? new Date(s + 'T00:00:00Z') : '';
  const setRow = (x, v) => { v.forEach((val, i) => { if (val !== undefined && val !== null && val !== '') x.getCell(i + 1).value = val; }); return x; };
  const hdr = x => x.eachCell(c => { c.font = { bold: true, color: { argb: 'FFFFFFFF' } }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: G } }; });
  function head(ws, cols) { ws.columns = cols.map(c => ({ header: c[0], width: c[1] })); hdr(ws.getRow(1)); ws.getRow(1).height = 32; ws.views = [{ state: 'frozen', ySplit: 1 }]; }
  function finish(ws) {
    ws.eachRow(r => r.eachCell(c => {
      const n = typeof c.value === 'number' || (c.value && c.value.formula);
      c.alignment = { wrapText: true, vertical: 'top', horizontal: n ? 'right' : 'left' };
      c.border = { bottom: { style: 'thin', color: { argb: 'FFDDDDDD' } } };
    }));
  }
  const today = () => { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; };

  async function build(ExcelJS, project, allBills, ratesDate) {
    const bills = allBills.filter(b => b.project === project).sort((a, b) => (a.date || '').localeCompare(b.date || ''));
    const pre = safe(project).replace(/[^A-Za-z]/g, '').slice(0, 3).toUpperCase() || 'EXP';
    const wb = new ExcelJS.Workbook(); wb.creator = 'Expense planner'; wb.calcProperties.fullCalcOnLoad = true;
    const sm = wb.addWorksheet('Summary'), ex = wb.addWorksheet('Expenses'), tx = wb.addWorksheet('Taxes'), fx = wb.addWorksheet('FX rates'), nt = wb.addWorksheet('Notes');
    const R = r => `IFERROR(VLOOKUP(${r},'FX rates'!$A$2:$B$60,2,FALSE),"")`, E = (a, r) => `IF(OR(${r}="",${r}=0),"",${a}/${r})`;
    head(ex, [['Ref', 11], ['Date', 12], ['Vendor', 26], ['Category', 13], ['Country', 16], ['City', 14], ['Invoice no.', 16], ['Tax invoice?', 10], ['Supplier tax ID', 18], ['Currency', 9], ['Net excl. tax', 14], ['Tax', 12], ['Total paid', 14], ['Units per €1', 11], ['Net (EUR)', 14], ['Tax (EUR)', 13], ['Total (EUR)', 14], ['Taxes on bill', 30], ['Tax estimated?', 10], ['Note for finance', 40], ['Source file', 24]]);
    head(tx, [['Ref', 11], ['Date', 12], ['Vendor', 26], ['Country', 16], ['Tax as printed', 22], ['Tax type', 16], ['Rate %', 9], ['Taxable base', 14], ['Tax amount', 13], ['Currency', 9], ['Units per €1', 11], ['Tax (EUR)', 13], ['Tax invoice?', 10], ['Supplier tax ID', 18], ['Note for finance', 40]]);
    let tr = 2;
    bills.forEach((b, i) => {
      const r = i + 2, ref = `${pre}-${String(i + 1).padStart(3, '0')}`;
      const x = setRow(ex.getRow(r), [ref, dt(b.date), b.vendor, b.category, b.country, b.city, b.invoice, b.taxInvoice, b.taxId, b.ccy, b.net, b.tax, b.total, { formula: R('J' + r) }, { formula: E('K' + r, 'N' + r) }, { formula: E('L' + r, 'N' + r) }, { formula: E('M' + r, 'N' + r) }, b.lines.map(t => `${t.name}${t.rate != null && !/%/.test(t.name) ? ' ' + t.rate + '%' : ''}: ${t.amount.toFixed(2)}`).join('\n') || 'None shown', b.est ? 'Yes' : 'No', b.note, b.file]);
      x.getCell(2).numFmt = 'dd mmm yyyy'; [11, 12, 13].forEach(k => x.getCell(k).numFmt = NF); [15, 16, 17].forEach(k => x.getCell(k).numFmt = EF); x.getCell(14).numFmt = '0.0000';
      for (const t of b.lines) {
        const y = setRow(tx.getRow(tr), [ref, dt(b.date), b.vendor, b.country, t.name, t.kind, t.rate, t.base, t.amount, b.ccy, { formula: R('J' + tr) }, { formula: E('I' + tr, 'K' + tr) }, b.taxInvoice, b.taxId, b.note]);
        y.getCell(2).numFmt = 'dd mmm yyyy'; [8, 9].forEach(k => y.getCell(k).numFmt = NF); y.getCell(12).numFmt = EF; y.getCell(11).numFmt = '0.0000'; tr++;
      }
    });
    const last = bills.length + 1, tl = Math.max(tr - 1, 2);
    const tot = ex.getRow(last + 1); tot.getCell(1).value = 'Total';
    ['O', 'P', 'Q'].forEach((L, j) => { const c = tot.getCell(15 + j); c.value = { formula: `SUM(${L}2:${L}${last})` }; c.numFmt = EF; }); tot.font = { bold: true };
    if (tr > 2) { const t = tx.getRow(tr); t.getCell(1).value = 'Total'; t.getCell(12).value = { formula: `SUM(L2:L${tr - 1})` }; t.getCell(12).numFmt = EF; t.font = { bold: true }; tx.autoFilter = { from: 'A1', to: { row: tr - 1, column: 15 } }; }
    ex.autoFilter = { from: 'A1', to: { row: last, column: 21 } };

    head(fx, [['Currency', 12], ['Units per €1', 14], ['Source', 60]]);
    const cur = [...new Set(bills.map(b => b.ccy).filter(Boolean))].sort();
    cur.forEach((k, i) => {
      const b = bills.find(x => x.ccy === k);
      const y = setRow(fx.getRow(i + 2), [k, b.rate, b.rateSrc || 'Rate unknown: please enter it']); y.getCell(2).numFmt = '0.0000';
      if (!b.rate || /Claude/.test(b.rateSrc)) y.getCell(2).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: Y } };
    });

    sm.columns = [{ width: 26 }, { width: 18 }, { width: 16 }, { width: 16 }, { width: 16 }];
    const ds = bills.map(b => b.date).filter(Boolean).sort(), per = ds.length ? `${ds[0]} to ${ds[ds.length - 1]}` : '';
    let r = 1;
    const put = (v, o = {}) => { const x = setRow(sm.getRow(r++), v); if (o.b) x.font = { bold: true, size: o.s || 11 }; if (o.h) hdr(x); (o.n || []).forEach(k => x.getCell(k).numFmt = EF); return x; };
    put([`Expense report: ${project}`], { b: 1, s: 16 }); put(['Currency', 'EUR']); put(['Period', per]); put(['Bills', bills.length]); put(['Prepared', today()]);
    r++; put(['Grand total (EUR)', 'Net excl. tax', 'Tax', 'Total paid'], { h: 1 });
    put(['All bills', { formula: `Expenses!O${last + 1}` }, { formula: `Expenses!P${last + 1}` }, { formula: `Expenses!Q${last + 1}` }], { b: 1, n: [2, 3, 4] }); r++;
    const block = (title, kh, keys, col) => {
      put([title], { b: 1, s: 13 }); put([kh, 'Bills', 'Net excl. tax (EUR)', 'Tax (EUR)', 'Total (EUR)'], { h: 1 }); const s = r;
      keys.forEach(k => put([k, { formula: `COUNTIF(Expenses!${col}$2:${col}$${last},A${r})` }, ...['O', 'P', 'Q'].map(L => ({ formula: `SUMIF(Expenses!${col}$2:${col}$${last},A${r},Expenses!${L}$2:${L}$${last})` }))], { n: [3, 4, 5] }));
      put(['Total', ...['B', 'C', 'D', 'E'].map(L => ({ formula: `SUM(${L}${s}:${L}${r - 1})` }))], { b: 1, n: [3, 4, 5] }); r++;
    };
    block('By category', 'Category', CATS.filter(k => bills.some(b => b.category === k)), 'D');
    block('By country', 'Country', [...new Set(bills.map(b => b.country))].sort(), 'E');
    const pairs = [...new Set(bills.flatMap(b => b.lines.map(t => `${b.country}|${t.kind}`)))].sort();
    put(['Taxes by country and type'], { b: 1, s: 13 }); put(['Country', 'Tax type', 'Lines', 'Tax (EUR)'], { h: 1 }); const s2 = r;
    pairs.forEach(q => { const [co, k] = q.split('|'); put([co, k, { formula: `COUNTIFS(Taxes!D$2:D$${tl},A${r},Taxes!F$2:F$${tl},B${r})` }, { formula: `SUMIFS(Taxes!L$2:L$${tl},Taxes!D$2:D$${tl},A${r},Taxes!F$2:F$${tl},B${r})` }], { n: [4] }); });
    if (pairs.length) put(['Total', '', { formula: `SUM(C${s2}:C${r - 1})` }, { formula: `SUM(D${s2}:D${r - 1})` }], { b: 1, n: [4] }); else put(['No taxes shown on any bill']);

    nt.columns = [{ width: 22 }, { width: 90 }];
    [['Item', 'Meaning'],
     ['Expenses', 'One row per bill, in its original currency and in euros. Net excl. tax = total paid minus all taxes and levies. Service charges and tips count as expense, not tax.'],
     ['Taxes', 'One row per tax line (VAT, GST incl. CGST/SGST/IGST, sales tax, city/tourism tax, municipality fee, other levies such as airport charges). Use it for VAT/GST recovery or refund claims.'],
     ['Euro conversion', `ECB euro reference rates of ${ratesDate}; Saudi riyal, UAE dirham and other pegged Gulf currencies via their fixed US-dollar peg. One rate per currency for the whole file. To use rates on each bill date or your own policy, change them on the FX rates sheet; every total updates. Yellow cells are estimates to confirm.`],
     ['Tax invoice?', 'Yes = supplier VAT/GST/TRN number and invoice number are on the bill, which most tax authorities require before tax can be reclaimed.'],
     ['Tax estimated?', 'Yes = the receipt included tax without showing it, so it was worked out from the standard rate. Confirm before claiming.'],
     ['Note for finance', 'Automated note on likely tax treatment, not tax advice.'],
     ['Source', 'Figures read from the original bills by AI and checked by the uploader. Keep the bills as support.']
    ].forEach((v, i) => { const x = setRow(nt.getRow(i + 1), v); if (!i) hdr(x); });
    [sm, ex, tx, fx, nt].forEach(finish);
    return { name: `${safe(project)} expenses${per ? ' ' + per : ''}.xlsx`, buf: await wb.xlsx.writeBuffer() };
  }
  const api = { build, CATS };
  root.ExpenseExcel = api;
  if (typeof module !== 'undefined') module.exports = api;
})(typeof window !== 'undefined' ? window : globalThis);
