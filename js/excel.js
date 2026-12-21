// Excel export (a tidy workbook plus a hidden full backup) and import.
// ExcelJS is loaded only when one of these is used.
const EXCELJS = 'https://cdnjs.cloudflare.com/ajax/libs/exceljs/4.4.0/exceljs.min.js';
let loading;
function lib() {
  if (window.ExcelJS) return Promise.resolve(window.ExcelJS);
  loading ??= new Promise((ok, no) => {
    const s = document.createElement('script');
    s.src = EXCELJS; s.onload = () => ok(window.ExcelJS); s.onerror = () => { loading = null; no(new Error('Excel 工具載入失敗，請檢查網路')); };
    document.head.appendChild(s);
  });
  return loading;
}

const GREEN = 'FF1D6A50', SOFT = 'FFE8F1EC', LINE = 'FFDDE3DD';
const FONT = 'Arial';
const DATE = 'yyyy/mm/dd';
const BACKUP = '_app';
const utc = s => { const [y, m, d] = s.split('-').map(Number); return new Date(Date.UTC(y, m - 1, d)); };
const isoOf = v => {
  if (v instanceof Date) return v.toISOString().slice(0, 10);
  if (typeof v === 'number') return new Date(Math.round((v - 25569) * 864e5)).toISOString().slice(0, 10);
  if (typeof v === 'string' && /^\d{4}[/-]\d{1,2}[/-]\d{1,2}$/.test(v.trim())) { const [y, m, d] = v.trim().split(/[/-]/).map(Number); return `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`; }
  return '';
};
const val = c => { const v = c?.value; if (v && typeof v === 'object' && !(v instanceof Date)) return 'result' in v ? v.result : v.text ?? (v.richText ? v.richText.map(r => r.text).join('') : ''); return v ?? ''; };
const txt = c => String(val(c) ?? '').trim();
const r2 = n => Math.round(n * 100) / 100;
const q = t => String(t).replace(/"/g, '""');

/* ---------- one look for every sheet ---------- */
const C = { head: 'FF1D6A50', headInk: 'FFFFFFFF', band: 'FFF4F8F5', line: 'FFDCE4DE', total: 'FFE4EFE8', ink: 'FF1F2A24', muted: 'FF6B7570', section: 'FF1D6A50' };
const fill = argb => ({ type: 'pattern', pattern: 'solid', fgColor: { argb } });
const font = (o = {}) => ({ name: FONT, size: o.size || 10.5, bold: !!o.bold, italic: !!o.italic, color: { argb: o.color || C.ink } });
const thin = { style: 'thin', color: { argb: C.line } };
// keep these for exportMonthReport
function header(ws, row, cols) {
  cols.forEach(([h, w], i) => {
    const c = ws.getCell(row, i + 1);
    c.value = h; c.font = font({ bold: true, color: C.headInk }); c.fill = fill(C.head);
    c.alignment = { vertical: 'middle', horizontal: i ? 'center' : 'left' };
    ws.getColumn(i + 1).width = w;
  });
  ws.getRow(row).height = 22;
}
const cellStyle = (c, fmt, opts = {}) => {
  c.font = font({ bold: opts.bold });
  c.border = { bottom: thin };
  if (fmt) c.numFmt = fmt;
  if (opts.center) c.alignment = { horizontal: 'center' };
  if (opts.soft) c.fill = fill(C.total);
};
const titleCell = (c, text) => { c.value = text; c.font = font({ size: 16, bold: true }); };
const note = (c, text) => { c.value = text; c.font = font({ size: 9.5, color: C.muted }); };

// a new sheet with a title, a grey line under it, print setup (A4, fit to width, page numbers)
function newSheet(wb, name, { title, sub, landscape, freeze, ledger }) {
  const ws = wb.addWorksheet(name, {
    views: [{ showGridLines: false, ...(freeze ? { state: 'frozen', ySplit: freeze.y || 0, xSplit: freeze.x || 0 } : {}) }],
    pageSetup: { paperSize: 9, orientation: landscape ? 'landscape' : 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0, margins: { left: 0.5, right: 0.5, top: 0.6, bottom: 0.6, header: 0.3, footer: 0.3 } },
    headerFooter: { oddFooter: `&L&8${ledger}・${name}&R&8第 &P 頁，共 &N 頁` },
  });
  ws.getCell('A1').value = title; ws.getCell('A1').font = font({ size: 16, bold: true });
  ws.getRow(1).height = 26;
  if (sub) { ws.getCell('A2').value = sub; ws.getCell('A2').font = font({ size: 9.5, color: C.muted }); }
  return ws;
}
// section heading inside a sheet
function section(ws, row, text, hint) {
  const c = ws.getCell(row, 1); c.value = text; c.font = font({ size: 12, bold: true, color: C.section });
  if (hint) { const h = ws.getCell(row + 1, 1); h.value = hint; h.font = font({ size: 9.5, color: C.muted }); }
  ws.getRow(row).height = 20;
}
// header row of a table: cols = [{h, w, align}]
function headRow(ws, row, cols, startCol = 1) {
  cols.forEach((col, i) => {
    const c = ws.getCell(row, startCol + i);
    c.value = col.h; c.font = font({ bold: true, color: C.headInk }); c.fill = fill(C.head);
    c.alignment = { vertical: 'middle', horizontal: col.align || (col.fmt === 'money' || col.fmt === 'pct' ? 'right' : col.fmt === 'date' ? 'center' : 'left'), wrapText: true };
    if (col.w) ws.getColumn(startCol + i).width = Math.max(ws.getColumn(startCol + i).width || 0, col.w);
  });
  ws.getRow(row).height = 22;
}
// one body row; v = plain values or {formula, result}; banded every other row
function bodyRow(ws, row, cols, vals, k, fmts, startCol = 1, opts = {}) {
  vals.forEach((v, i) => {
    const c = ws.getCell(row, startCol + i), col = cols[i] || {};
    c.value = v === '' ? null : v ?? null;
    c.font = font({ bold: opts.bold || col.bold, color: col.muted ? C.muted : undefined });
    c.border = { bottom: thin };
    if (opts.total) { c.fill = fill(C.total); c.border = { top: { style: 'thin', color: { argb: C.head } }, bottom: { style: 'double', color: { argb: C.head } } }; c.font = font({ bold: true }); }
    else if (k % 2) c.fill = fill(C.band);
    const f = fmts[col.fmt]; if (f) c.numFmt = f;
    c.alignment = { vertical: 'top', horizontal: col.align || (col.fmt === 'date' ? 'center' : undefined), wrapText: !!col.wrap, indent: opts.indent && i === 0 ? 1 : 0 };
  });
}

export async function exportWorkbook(X) {
  const ExcelJS = await lib();
  const { S, NONE, NONE_LABEL } = X;
  const [, , dp] = X.cur, n0 = `#,##0${dp ? '.' + '0'.repeat(dp) : ''}`;
  const FMT = { money: `${n0};[Red]-${n0};"–"`, date: DATE, pct: '0%;-0%;"–"' };
  const BUY = X.buyName, ledger = X.ledgerName || 'Biledger', curCode = X.currencyCode || '';
  const today = new Date().toISOString().slice(0, 10).replace(/-/g, '/');
  const wb = new ExcelJS.Workbook(); wb.creator = 'Biledger'; wb.created = new Date();

  const fs = +X.fyStart || 1, fyOf = d => (+d.slice(5, 7) >= fs ? +d.slice(0, 4) : +d.slice(0, 4) - 1);
  const fyName = fy => fs === 1 ? `${fy} 年` : `${fy}–${String(fy + 1).slice(2)} 財年`;
  const fyRange = fy => fs === 1 ? `${fy}/01/01 – ${fy}/12/31` : `${fy}/${String(fs).padStart(2, '0')}/01 – ${fy + 1}/${String(fs - 1).padStart(2, '0')}/${new Date(Date.UTC(fy + 1, fs - 1, 0)).getUTCDate()}`;
  const paid = S.expenses.filter(e => e.status === 'paid' && !e.rb && !e.nc); // 報銷 is not your own spending; 不記入收支 is a record only
  // jar balances count every paid record, 報銷 and 不記入收支 included: the money still left or entered the jar (same as jarLedger / paidAll in the app)
  const paidJar = S.expenses.filter(e => e.status === 'paid');
  const years = [...new Set(paid.map(e => fyOf(e.date)))].sort().reverse();
  const L = n => { let t = ''; for (n += 1; n > 0; n = Math.floor((n - 1) / 26)) t = String.fromCharCode(65 + (n - 1) % 26) + t; return t; }; // 0 -> A
  const cName = sub => X.catOf(sub)?.name || '';
  const isBuy = e => cName(e.sub) === BUY;
  const sumOf = list => r2(list.reduce((t, e) => t + +e.amount, 0));
  const inc = list => sumOf(list.filter(X.isIn)), out = list => sumOf(list.filter(e => !X.isIn(e)));
  // short, unique asset names for columns (nickname for places)
  const aLabel = {}; { const seen = {}; S.assets.forEach(a => { const s = X.assetShort(a.id); seen[s] = (seen[s] || 0) + 1; });
    S.assets.forEach(a => { const s = X.assetShort(a.id); aLabel[a.id] = seen[s] > 1 ? a.name : s; }); }
  const aName = id => id ? (aLabel[id] || X.assetOf(id).name) : '';
  const jarName = e => e.src === NONE ? '' : (X.jarOf(e.src)?.name || '');
  const subLine = (extra = '') => `${ledger}・金額單位 ${curCode}・${fs === 1 ? '年度從 1 月開始' : `財年從 ${fs} 月 1 日開始`}・匯出日期 ${today}${extra}`;

  const ov = newSheet(wb, '總覽', { title: `${ledger}・財務報表`, sub: subLine(), ledger });

  /* ---------- 收支明細 ---------- */
  const hasPeriod = S.expenses.some(e => e.ps && e.pe), hasRcpt = S.expenses.some(e => e.receipt), fields = (S.fields || []).filter(f => S.expenses.some(e => e.extra?.[f]));
  const DC = [{ h: '日期', w: 11.5, fmt: 'date' }, { h: '收支', w: 6, align: 'center' }, { h: '大類', w: 11 }, { h: '類別', w: 15 }, { h: '說明', w: 22, wrap: true }, { h: '資產', w: 14 },
    { h: '收入', w: 12.5, fmt: 'money' }, { h: '支出', w: 12.5, fmt: 'money' }, { h: '存錢罐', w: 11, align: 'center' }, { h: '狀態', w: 6.5, align: 'center' }, { h: '備註', w: 30, wrap: true },
    ...(hasPeriod ? [{ h: '使用期間', w: 21, align: 'center' }] : []), ...fields.map(f => ({ h: f, w: 14 })), ...(hasRcpt ? [{ h: '收據', w: 6, align: 'center' }] : [])];
  const ws = newSheet(wb, '收支明細', { title: '收支明細', sub: subLine('・依日期排列・用表頭的 ▼ 可以篩選・第 3 列只合計狀態「已付」的（不含待繳、報銷、不記入收支，和 App 的總額相同），篩選後會跟著變'), landscape: true, freeze: { y: 4, x: 1 }, ledger });
  const ex = [...S.expenses].sort((a, b) => a.date < b.date ? -1 : a.date > b.date ? 1 : 0);
  const first = 5, last = 4 + Math.max(ex.length, 1);
  headRow(ws, 4, DC);
  ex.forEach((e, i) => {
    const income = X.isIn(e), per = e.ps && e.pe ? `${e.ps.replace(/-/g, '/')} – ${e.pe.slice(5).replace('-', '/')}` : '';
    bodyRow(ws, first + i, DC, [utc(e.date), income ? '收入' : '支出', cName(e.sub), X.subName(e.sub), e.name || '', aName(e.asset), income ? +e.amount : null, income ? null : +e.amount,
      jarName(e), e.rb ? (e.rb.done ? '已報銷' : e.rb.got ? '部分收回' : '待收回報銷') : e.nc ? '不記入收支' : e.status === 'paid' ? '已付' : '待繳', e.note || '', ...(hasPeriod ? [per] : []), ...fields.map(f => e.extra?.[f] || ''), ...(hasRcpt ? [e.files?.length > 1 ? e.files.length + ' 個' : e.receipt ? '有' : ''] : [])], i, FMT);
  });
  // totals count only 已付 rows (as paid() in the app); SUBTOTAL over OFFSET keeps them following the filter
  const exP = ex.filter(e => e.status === 'paid' && !e.rb && !e.nc);
  const shown = c => `SUMPRODUCT(SUBTOTAL(109,OFFSET(${c}${first},ROW(${c}${first}:${c}${last})-ROW(${c}${first}),0)),--(J${first}:J${last}="已付"))`;
  ws.getCell('F3').value = '已付合計'; ws.getRow(3).height = 20; ws.getCell('F3').font = font({ bold: true }); ws.getCell('F3').alignment = { horizontal: 'right' };
  [['G3', shown('G'), inc(exP)], ['H3', shown('H'), out(exP)]].forEach(([a, f, v]) => { const c = ws.getCell(a); c.value = { formula: f, result: v }; c.font = font({ bold: true }); c.numFmt = FMT.money; c.border = { bottom: { style: 'thin', color: { argb: C.head } } }; });
  ws.mergeCells('I3:J3'); const nI = ws.getCell('I3'); nI.value = { formula: 'G3-H3', result: r2(inc(exP) - out(exP)) }; nI.numFmt = `"淨額 "${FMT.money}`; nI.font = font({ bold: true }); nI.alignment = { horizontal: 'center' };
  ws.autoFilter = { from: { row: 4, column: 1 }, to: { row: last, column: DC.length } };
  ws.pageSetup.printTitlesRow = '4:4';
  const R = c => `'收支明細'!$${c}$${first}:$${c}$${last}`;
  const DT = R('A'), CAT = R('C'), AS = R('F'), INC = R('G'), OUT = R('H'), ST = R('J');
  const inFy = (yy, m0 = 0, m1 = 12) => { const a = new Date(Date.UTC(yy, fs - 1 + m0, 1)), b = new Date(Date.UTC(yy, fs - 1 + m1, 1));
    return `${DT},">="&DATE(${a.getUTCFullYear()},${a.getUTCMonth() + 1},1),${DT},"<"&DATE(${b.getUTCFullYear()},${b.getUTCMonth() + 1},1),${ST},"已付"`; };
  const monthKey = (yy, m) => { const d = new Date(Date.UTC(yy, fs - 1 + m, 1)); return d.toISOString().slice(0, 7); };

  /* ---------- 月度損益: one block per year, months across ---------- */
  const incCats = S.cats.filter(c => c.kind === 'in'), outCats = S.cats.filter(c => c.kind !== 'in' && c.name !== BUY);
  const pl = newSheet(wb, '月度損益', { title: '月度損益表', sub: subLine(`・只算已付・${BUY}另外列出，不算在支出合計裡`), landscape: true, freeze: { x: 1 }, ledger });
  pl.getColumn(1).width = 20;
  let row = 4;
  for (const yy of years) {
    const inY = paid.filter(e => fyOf(e.date) === yy);
    if (yy !== years[0]) pl.getRow(row - 1).addPageBreak();
    section(pl, row, `${fyName(yy)}`, fyRange(yy)); row += 2;
    const cols = [{ h: '項目', w: 20 }, ...Array.from({ length: 12 }, (_, m) => { const k = monthKey(yy, m); return { h: `${+k.slice(5)}月`, w: 10.5, fmt: 'money' }; }), { h: '全年合計', w: 13, fmt: 'money', bold: true }];
    headRow(pl, row, cols); row++;
    const line = (label, list, catName, colKey, k, opts = {}) => {
      const vals = [label, ...Array.from({ length: 12 }, (_, m) => { const mk = monthKey(yy, m), v = sumOf(list.filter(e => e.date.startsWith(mk)));
        return { formula: `SUMIFS(${colKey},${inFy(yy, m, m + 1)}${catName ? `,${CAT},"${q(catName)}"` : ''})`, result: v }; }),
        { formula: `SUM(B${row}:M${row})`, result: sumOf(list) }];
      bodyRow(pl, row, cols, vals, k, FMT, 1, opts); return row++;
    };
    const sumLine = (label, rows, k, opts) => { const vals = [label, ...Array.from({ length: 13 }, (_, m) => { const col = L(m + 1);
      return { formula: rows.length ? rows.map(r => `${col}${r}`).join('+') : '0', result: 0 }; })];
      // results: recompute from the rows' cached values
      vals.slice(1).forEach((v, m) => { v.result = r2(rows.reduce((t, r) => t + (pl.getCell(r, m + 2).value?.result || 0), 0)); });
      bodyRow(pl, row, cols, vals, k, FMT, 1, opts); return row++; };
    // categories with nothing this year are left out
    const incRows = incCats.filter(c => inY.some(e => cName(e.sub) === c.name)).map((c, i) => line(c.name, inY.filter(e => cName(e.sub) === c.name), c.name, INC, i, { indent: true }));
    const tIn = sumLine('收入合計', incRows, 0, { total: true }); row++;
    const outRows = outCats.filter(c => inY.some(e => cName(e.sub) === c.name && !X.isIn(e))).map((c, i) => line(c.name, inY.filter(e => cName(e.sub) === c.name && !X.isIn(e)), c.name, OUT, i, { indent: true }));
    const tOut = sumLine('支出合計', outRows, 0, { total: true }); row++;
    const netVals = ['淨額（收入 − 支出）', ...Array.from({ length: 13 }, (_, m) => { const col = L(m + 1);
      return { formula: `${col}${tIn}-${col}${tOut}`, result: r2((pl.getCell(tIn, m + 2).value?.result || 0) - (pl.getCell(tOut, m + 2).value?.result || 0)) }; })];
    bodyRow(pl, row, cols, netVals, 0, FMT, 1, { total: true }); row += 2;
    if (inY.some(isBuy)) { line(`${BUY}（資本支出）`, inY.filter(isBuy), BUY, OUT, 1); row++; }
    row += 1;
  }
  if (!years.length) note(pl.getCell(4, 1), '還沒有已付的紀錄');

  /* ---------- 年度類別: every sub-category per year ---------- */
  const yc = newSheet(wb, '年度類別', { title: '年度類別統計', sub: subLine('・只算已付・最新的年度在左邊'), freeze: { y: 4, x: 2 }, ledger });
  const ycCols = [{ h: '大類', w: 12 }, { h: '類別', w: 18 }, ...years.map(yy => ({ h: fyName(yy), w: 14, fmt: 'money' }))];
  headRow(yc, 4, ycCols);
  row = 5;
  const catBlock = (cats, income) => {
    cats.forEach(c => {
      const subs = c.subs.filter(s => paid.some(e => e.sub === s.id)); if (!subs.length) return;
      const start = row;
      subs.forEach((s, i) => { bodyRow(yc, row, ycCols, [i ? '' : c.name, s.name, ...years.map(yy => sumOf(paid.filter(e => e.sub === s.id && fyOf(e.date) === yy)))], i, FMT); yc.getCell(row, 1).font = font({ bold: true }); row++; });
      bodyRow(yc, row, ycCols, ['', `${c.name}小計`, ...years.map((yy, j) => ({ formula: `SUM(${L(j + 2)}${start}:${L(j + 2)}${row - 1})`, result: sumOf(paid.filter(e => cName(e.sub) === c.name && fyOf(e.date) === yy)) }))], 0, FMT, 1, { total: true }); row += 2;
    });
  };
  section(yc, row, '收入'); row++; catBlock(incCats, true);
  section(yc, row, '支出'); row++; catBlock(S.cats.filter(c => c.kind !== 'in'), false);

  /* ---------- 資產收支 ---------- */
  const assets = [...S.assets.filter(a => paid.some(e => e.asset === a.id)), ...(paid.some(e => !e.asset) ? [{ id: '', name: '未指定資產' }] : [])];
  const ac = newSheet(wb, '資產收支', { title: '各資產收支', sub: subLine('・只算已付・支出不含' + BUY), ledger });
  const acCols = [{ h: '資產', w: 30, wrap: true }, { h: '收入', w: 14, fmt: 'money' }, { h: '支出', w: 14, fmt: 'money' }, { h: '淨額', w: 14, fmt: 'money', bold: true }, { h: BUY, w: 14, fmt: 'money' }];
  row = 4;
  for (const yy of years) {
    if (yy !== years[0]) ac.getRow(row - 1).addPageBreak();
    section(ac, row, fyName(yy), fyRange(yy)); row += 2; headRow(ac, row, acCols); row++; const st = row;
    assets.forEach((a, i) => {
      const crit = `${inFy(yy)},${AS},"${a.id ? q(aName(a.id)) : '='}"`, mine = paid.filter(e => fyOf(e.date) === yy && (e.asset || '') === a.id);
      bodyRow(ac, row, acCols, [a.id ? (aName(a.id) !== a.name ? `${aName(a.id)}（${a.name}）` : a.name) : a.name,
        { formula: `SUMIFS(${INC},${crit})`, result: inc(mine) }, { formula: `SUMIFS(${OUT},${crit},${CAT},"<>${q(BUY)}")`, result: out(mine.filter(e => !isBuy(e))) },
        { formula: `B${row}-C${row}`, result: r2(inc(mine) - out(mine.filter(e => !isBuy(e)))) }, { formula: `SUMIFS(${OUT},${crit},${CAT},"${q(BUY)}")`, result: out(mine.filter(isBuy)) }], i, FMT); row++;
    });
    const all = paid.filter(e => fyOf(e.date) === yy);
    bodyRow(ac, row, acCols, ['合計', ...['B', 'C', 'D', 'E'].map((col, j) => ({ formula: `SUM(${col}${st}:${col}${row - 1})`, result: [inc(all), out(all.filter(e => !isBuy(e))), r2(inc(all) - out(all.filter(e => !isBuy(e)))), out(all.filter(isBuy))][j] }))], 0, FMT, 1, { total: true });
    row += 3;
  }

  /* ---------- 存錢罐: one sheet each ---------- */
  const jarRows = [];
  for (const j of S.jars) {
    const name = `存錢罐-${j.name}`.slice(0, 31).replace(/[\\/?*[\]:]/g, '');
    const w = newSheet(wb, name, { title: `存錢罐：${j.name}`, sub: `${j.desc ? j.desc + '・' : ''}${subLine('・負數代表餘額不足')}`, freeze: { y: 7 }, ledger });
    const rows = [
      ...S.moves.filter(m => m.jar === j.id).map(m => ({ d: m.date, lab: X.moveLabel(m), a: '', i: m.kind === 'in' ? +m.amount : null, o: m.kind === 'in' ? null : +m.amount })),
      ...paidJar.filter(e => e.src === j.id).map(e => ({ d: e.date, lab: e.name || X.subName(e.sub), a: aName(e.asset), i: X.isIn(e) ? +e.amount : null, o: X.isIn(e) ? null : +e.amount })),
    ].sort((a, b) => a.d < b.d ? -1 : a.d > b.d ? 1 : (a.i == null) - (b.i == null));
    const cols = [{ h: '日期', w: 11.5, fmt: 'date' }, { h: '說明', w: 30, wrap: true }, { h: '資產', w: 16 }, { h: '存入', w: 13, fmt: 'money' }, { h: '扣除', w: 13, fmt: 'money' }, { h: '餘額', w: 14, fmt: 'money', bold: true }];
    headRow(w, 7, cols);
    let bal = 0;
    rows.forEach((x, k) => { const r = 8 + k; bal = r2(bal + (x.i || 0) - (x.o || 0));
      bodyRow(w, r, cols, [utc(x.d), x.lab, x.a, x.i, x.o, { formula: k ? `F${r - 1}+D${r}-E${r}` : `D${r}-E${r}`, result: bal }], k, FMT); });
    const lastR = 7 + Math.max(rows.length, 1);
    // summary boxes
    const box = (col, label, f, v) => { const a = w.getCell(4, col), b = w.getCell(5, col); a.value = label; a.font = font({ size: 9.5, color: C.muted });
      b.value = { formula: f, result: v }; b.numFmt = FMT.money; b.font = font({ size: 14, bold: true, color: v < 0 ? 'FFB3392F' : C.ink }); };
    const sIn = r2(rows.reduce((t, x) => t + (x.i || 0), 0)), sOut = r2(rows.reduce((t, x) => t + (x.o || 0), 0));
    w.mergeCells('A5:B5'); w.mergeCells('A4:B4');
    box(1, '目前餘額', rows.length ? `F${lastR}` : '0', bal); box(4, '存入合計', `SUM(D8:D${lastR})`, sIn); box(5, '扣除合計', `SUM(E8:E${lastR})`, sOut);
    w.pageSetup.printTitlesRow = '7:7';
    jarRows.push({ name: j.name, ref: `'${name}'!A5`, bal });
  }

  /* ---------- 預算 ---------- */
  const BG = X.budget;
  if (BG) {
    const b = newSheet(wb, '預算', { title: `${BG.yearName}預算`, sub: `${BG.range}・${subLine('・依固定帳單和過去紀錄計算（不是 AI），每一列寫了預估方法')}`, ledger });
    const kv = [['年度預算', BG.budget, 'money'], ['預估全年（已付＋預估剩餘）', BG.projected, 'money'], ['已付', BG.actual, 'money'], ['預估剩餘', BG.remaining, 'money'],
      ['預算差異（正數＝在預算內）', BG.variance, 'money'], ['每月平均', BG.monthly, 'money'], ['緩衝比例', `${BG.buffer}%`], ['預算來源', BG.locked ? '已鎖定' : '自動計算']];
    const kc = [{ h: '項目', w: 30 }, { h: '金額', w: 16, fmt: 'money' }];
    section(b, 4, '摘要'); headRow(b, 5, kc); kv.forEach(([k, v, f], i) => { bodyRow(b, 6 + i, [kc[0], { ...kc[1], fmt: f }], [k, v], i, FMT); if (!i) { b.getCell(6, 1).font = font({ bold: true }); b.getCell(6, 2).font = font({ bold: true }); } });
    let r = 6 + kv.length + 2;
    section(b, r, '固定帳單'); r++;
    const bc = [{ h: '帳單', w: 30 }, { h: '資產', w: 16 }, { h: '週期', w: 11, align: 'center' }, { h: '預估方法', w: 34, wrap: true }, { h: '本年度已付', w: 13, fmt: 'money' }, { h: '剩餘次數', w: 9, align: 'center' }, { h: '預估剩餘', w: 13, fmt: 'money' }, { h: '全年', w: 13, fmt: 'money', bold: true }];
    headRow(b, r, bc); r++; const s0 = r;
    BG.items.forEach((it, k) => { bodyRow(b, r, bc, [it.name, it.asset, it.cycle, it.method, it.actual, it.n, it.remaining, { formula: `E${r}+G${r}`, result: r2(it.actual + it.remaining) }], k, FMT); r++; });
    bodyRow(b, r, bc, ['合計', '', '', '', ...[5, 6, 7, 8].map(c => c === 6 ? '' : { formula: `SUM(${L(c - 1)}${s0}:${L(c - 1)}${r - 1})`, result: r2(BG.items.reduce((t, it) => t + (c === 5 ? it.actual : c === 7 ? it.remaining : it.actual + it.remaining), 0)) })], 0, FMT, 1, { total: true });
    r += 3;
    section(b, r, '存錢計畫（未來 12 個月）'); r++;
    const sv = [['帳單帳戶', BG.savings.jar || '未指定'], ['存錢週期', BG.savings.every], ['建議每期存入', BG.savings.per, 'money'], ['平均每期', BG.savings.avg, 'money'], ['未來 12 個月帳單（含緩衝）', BG.savings.need, 'money'], ['帳戶目前餘額', BG.savings.bal, 'money'], ['還需要存', BG.savings.toSave, 'money']];
    headRow(b, r, kc); r++; sv.forEach(([k, v, f], i) => { bodyRow(b, r, [kc[0], { ...kc[1], fmt: f }], [k, v], i, FMT); r++; });
    r += 1;
    const mc = [{ h: '月份', w: 30 }, { h: '帳單', w: 16, fmt: 'money' }, { h: '存入', w: 11, fmt: 'money' }, { h: '月底餘額', w: 34, fmt: 'money' }];
    headRow(b, r, mc); r++; BG.savings.months.forEach((x, k) => { bodyRow(b, r, mc, [x.m, x.out, x.inn, x.bal], k, FMT); r++; });
  }

  /* ---------- 總覽 (first sheet) ---------- */
  [24, 15, 15, 15, 15].forEach((w, i) => { ov.getColumn(i + 1).width = w; });
  const fy0 = years[0], cur0 = fy0 != null ? paid.filter(e => fyOf(e.date) === fy0) : [];
  row = 4;
  if (fy0 != null) {
    section(ov, row, `${fyName(fy0)}重點`, fyRange(fy0)); row += 2;
    const kpi = [['收入', inc(cur0)], ['支出', out(cur0.filter(e => !isBuy(e)))], ['淨額', r2(inc(cur0) - out(cur0.filter(e => !isBuy(e))))], [BUY, out(cur0.filter(isBuy))]];
    kpi.forEach(([k, v], i) => { const a = ov.getCell(row, i + 1), b = ov.getCell(row + 1, i + 1); a.value = k; a.font = font({ size: 9.5, color: C.muted }); a.alignment = { horizontal: i ? 'right' : 'left' };
      b.value = v; b.numFmt = FMT.money; b.font = font({ size: 15, bold: true, color: v < 0 ? 'FFB3392F' : C.ink }); b.border = { bottom: { style: 'medium', color: { argb: C.head } } }; });
    row += 4;
  }
  section(ov, row, '各年度收支', `只算已付・支出不含${BUY}`); row += 2;
  const yCols = [{ h: '年度', w: 24 }, { h: '收入', fmt: 'money' }, { h: '支出', fmt: 'money' }, { h: '淨額', fmt: 'money', bold: true }, { h: BUY, fmt: 'money' }];
  headRow(ov, row, yCols); row++; const ys = row;
  years.forEach((yy, k) => { const inY = paid.filter(e => fyOf(e.date) === yy), o = out(inY.filter(e => !isBuy(e)));
    bodyRow(ov, row, yCols, [fyName(yy), { formula: `SUMIFS(${INC},${inFy(yy)})`, result: inc(inY) }, { formula: `SUMIFS(${OUT},${inFy(yy)},${CAT},"<>${q(BUY)}")`, result: o },
      { formula: `B${row}-C${row}`, result: r2(inc(inY) - o) }, { formula: `SUMIFS(${OUT},${inFy(yy)},${CAT},"${q(BUY)}")`, result: out(inY.filter(isBuy)) }], k, FMT); row++; });
  if (years.length > 1) { const o = out(paid.filter(e => !isBuy(e))), tv = [inc(paid), o, r2(inc(paid) - o), out(paid.filter(isBuy))];
    bodyRow(ov, row, yCols, ['全部', ...['B', 'C', 'D', 'E'].map((col, j) => ({ formula: `SUM(${col}${ys}:${col}${row - 1})`, result: tv[j] }))], 0, FMT, 1, { total: true }); row++; }
  row += 2;
  if (fy0 != null) {
    const top = outCats.map(c => ({ name: c.name, v: out(cur0.filter(e => cName(e.sub) === c.name)) })).filter(x => x.v > 0).sort((a, b) => b.v - a.v);
    if (top.length) {
      const tot = top.reduce((t, x) => t + x.v, 0);
      section(ov, row, `${fyName(fy0)}支出分佈`); row++;
      const tc = [{ h: '大類', w: 24 }, { h: '金額', fmt: 'money' }, { h: '佔比', fmt: 'pct' }];
      headRow(ov, row, tc); row++;
      top.forEach((x, k) => { bodyRow(ov, row, tc, [x.name, x.v, tot ? x.v / tot : 0], k, FMT); row++; });
      row += 2;
    }
  }
  if (jarRows.length) {
    section(ov, row, '存錢罐餘額', `截至 ${today}`); row += 2;
    const jc = [{ h: '存錢罐', w: 24 }, { h: '目前餘額', fmt: 'money', bold: true }];
    headRow(ov, row, jc); row++;
    jarRows.forEach((j, k) => { bodyRow(ov, row, jc, [j.name, { formula: j.ref, result: j.bal }], k, FMT); row++; });
    row += 2;
  }
  if (BG) { section(ov, row, `${BG.yearName}預算`); row++; const pc = [{ h: '項目', w: 24 }, { h: '金額', fmt: 'money' }]; headRow(ov, row, pc); row++;
    [['年度預算', BG.budget], ['預估全年', BG.projected], ['已付', BG.actual]].forEach(([k, v], i) => { bodyRow(ov, row, pc, [k, v], i, FMT); row++; }); }
  // what each sheet is for
  row += 2;
  const guide = [['總覽', '這一頁：年度重點、各年度收支、存錢罐餘額'], ['收支明細', '每一筆收入和支出，可以用表頭的 ▼ 篩選'], ['月度損益', '每年 12 個月的收入、支出和淨額'], ['年度類別', '每個類別每年的金額'], ['資產收支', '每個資產（房子、車子…）每年的收支'],
    ...(S.jars.length ? [['存錢罐-…', '每個存錢罐的存入、扣除和餘額']] : []), ...(BG ? [['預算', '今年的預算和存錢計畫']] : [])];
  section(ov, row, '各分頁說明'); row++;
  const gc = [{ h: '分頁', w: 24 }, { h: '內容' }]; headRow(ov, row, gc); ov.mergeCells(row, 2, row, 5); row++;
  guide.forEach(([a, b], k) => { bodyRow(ov, row, gc, [a, b], k, FMT); ov.mergeCells(row, 2, row, 5); ov.getCell(row, 1).font = font({ bold: true }); row++; });

  /* hidden full backup, read back by import: settings, records, 最近刪除, comments, icons and (if they fit) receipts */
  const bk = wb.addWorksheet(BACKUP, { state: 'veryHidden' });
  const cfg = { v: S.v || 3 }; (X.CFG_KEYS || Object.keys(pick(S))).forEach(k => { if (S[k] !== undefined) cfg[k] = S[k]; });
  const data = { app: 'house-car-ledger', v: cfg.v, cfg, expenses: S.expenses, moves: S.moves, trash: S.trash || [], movesTrash: S.movesTrash || [], comments: S.comments || [], icons: S.icons || [] };
  // receipts of the records in this file; left out when together they are too big for a workbook
  const keys = new Set([...data.expenses, ...data.trash].flatMap(e => e.files?.length ? e.files.map(f => f.k) : e.receipt ? [e.id] : []));
  const info = X.backupInfo = { receipts: keys.size, omitted: false, mb: 0, why: '' };
  if (keys.size) {
    let rc = null; try { rc = (await X.receipts()).filter(r => keys.has(r.k)); } catch (e) { info.why = '讀不到收據（' + (e.code || e.message) + '）'; }
    const size = rc ? rc.reduce((t, r) => t + (r.data?.length || 0), 0) : 0; info.mb = Math.round(size / 1e5) / 10;
    if (rc && size <= RC_CAP) data.receipts = rc;
    else { info.omitted = true; info.why ||= `收據共 ${info.mb} MB，太大放不進 Excel`; data.receiptsOmitted = { n: keys.size, why: info.why }; }
  }
  const json = JSON.stringify(data);
  for (let i = 0, k = 1; i < json.length; i += 30000, k++) bk.getCell(k, 1).value = json.slice(i, i + 30000);
  const buf = await wb.xlsx.writeBuffer();
  return new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}

export async function parseWorkbook(file, X) {
  const ExcelJS = await lib();
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(await file.arrayBuffer());

  const bk = wb.getWorksheet(BACKUP);
  if (bk) {
    let s = ''; for (let k = 1; k <= bk.rowCount; k++) s += txt(bk.getCell(k, 1)) ? String(val(bk.getCell(k, 1))) : '';
    let d; try { d = JSON.parse(s); } catch (e) { throw new Error('備份資料損壞，讀不出來'); }
    if (!isObj(d) || d.app !== 'house-car-ledger') throw new Error('不是 Biledger 匯出的備份');
    return checkBackup(d, X);
  }

  // No backup sheet: read the visible tables, matching names to the current setup.
  const ws = wb.getWorksheet('收支明細') || wb.getWorksheet('開銷明細');
  if (!ws) throw new Error('找不到「收支明細」分頁');
  // find the header row (row 2 in older files, row 4 now) and read columns by their names
  let hr = 0; for (let r = 1; r <= 8 && !hr; r++) if (txt(ws.getCell(r, 1)) === '日期') hr = r;
  if (!hr) throw new Error('「收支明細」分頁裡找不到表頭');
  const col = {}; ws.getRow(hr).eachCell((cl, i) => { const h = txt(cl); if (h && !(h in col)) col[h] = i; });
  const get = (r, ...names) => { for (const n of names) if (col[n]) return ws.getCell(r, col[n]); return null; };
  const cfg = JSON.parse(JSON.stringify({ ...X.defaultConfig(), ...pick(X.S) }));
  const folderFor = name => { let f = cfg.folders.find(f => f.name === name); if (!f) { f = { id: X.uid('f'), name }; cfg.folders.push(f); } return f; };
  const assetFor = (name, folder, nick) => {
    let a = cfg.assets.find(a => a.name === name);
    if (!a) { a = { id: X.uid('a'), name, nick: nick || '', folder: (folder ? folderFor(folder) : cfg.folders[0] || folderFor('個人')).id, kind: /mazda|toyota|honda|tesla|car|車/i.test(name) ? 'car' : 'house' }; cfg.assets.push(a); }
    return a;
  };
  const subFor = (catName, subName, income) => {
    let c = cfg.cats.find(c => c.name === catName) || cfg.cats.find(c => c.subs.some(s => s.name === subName));
    if (!c) { c = { id: X.uid('c'), name: catName || (income ? '收入' : '其他'), subs: [], ...(income ? { kind: 'in' } : {}) }; cfg.cats.push(c); }
    let s = c.subs.find(s => s.name === subName);
    if (!s) { s = { id: X.uid('s'), name: subName || '其他' }; c.subs.push(s); }
    return s;
  };
  const jarFor = name => { if (!name || name === X.NONE_LABEL) return X.NONE; let j = cfg.jars.find(j => j.name === name); if (!j) { j = { id: X.uid('jar'), name, desc: '', alert: 500, pin: true }; cfg.jars.push(j); } return j.id; };
  const cycOf = label => Object.entries(X.CYC).find(([, [l]]) => l === label)?.[0] || 'once';

  const list = wb.getWorksheet('清單');
  if (list) for (let r = 3; r <= list.rowCount; r++) {
    const f = txt(list.getCell(r, 1)), a = txt(list.getCell(r, 2));
    if (a) { const x = assetFor(a, f, txt(list.getCell(r, 3))); if (txt(list.getCell(r, 4)) === '封存') x.archived = true; }
    const c = txt(list.getCell(r, 6)), s = txt(list.getCell(r, 7)); if (c && s) subFor(c, s);
    const m = txt(list.getCell(r, 9)); if (m && !cfg.methods.includes(m)) cfg.methods.push(m);
  }

  const expenses = [];
  for (let r = hr + 1; r <= ws.rowCount; r++) {
    const date = isoOf(val(ws.getCell(r, 1)));
    const inc = +val(get(r, '收入')) || 0, outv = +val(get(r, '支出')) || 0, amt = Math.abs(+val(get(r, '金額')) || 0);
    const income = col['收入'] ? inc > 0 : ['收入'].includes(txt(get(r, '收支', '類型')) || txt(ws.getCell(r, 15)));
    const amount = col['收入'] ? (inc || outv) : amt;
    if (!date || !amount) continue;
    const sub = subFor(txt(get(r, '大類')), txt(get(r, '類別')), income);
    const name = txt(get(r, '說明', '名稱')), method = txt(get(r, '付款方式'));
    if (method && !cfg.methods.includes(method)) cfg.methods.push(method);
    const due = txt(get(r, '狀態')) === '待繳';
    let ps = isoOf(val(get(r, '使用期間（起）'))) || '', pe = isoOf(val(get(r, '使用期間（迄）'))) || '';
    const per = txt(get(r, '使用期間')).match(/^(\d{4})\/(\d{2})\/(\d{2})\s*–\s*(\d{2})\/(\d{2})$/);
    if (per) { ps = `${per[1]}-${per[2]}-${per[3]}`; pe = `${+per[4] < +per[2] ? +per[1] + 1 : per[1]}-${per[4]}-${per[5]}`; }
    const asset = txt(get(r, '資產'));
    const assetId = asset ? (cfg.assets.find(a => a.name === asset || (a.nick && a.nick === asset)) || assetFor(asset)).id : '';
    expenses.push({ _in: income, id: X.uid('e'), date, asset: assetId, sub: sub.id, name: name === sub.name ? '' : name,
      amount: r2(amount), ps, pe, src: jarFor(txt(get(r, '存錢罐'))), method,
      cycle: cycOf(txt(get(r, '週期'))), status: due ? 'due' : 'paid', due: due ? date : '', note: txt(get(r, '備註')), extra: {} });
  }

  const moves = [];
  wb.eachSheet(w => {
    if (!/^存錢罐[-・]/.test(w.name)) return;
    const jid = jarFor(w.name.slice(4));
    let h = 0; for (let r = 1; r <= 10 && !h; r++) if (txt(w.getCell(r, 1)) === '日期') h = r;
    for (let r = (h || 4) + 1; r <= w.rowCount; r++) {
      const date = isoOf(val(w.getCell(r, 1))), inn = +val(w.getCell(r, 4)) || 0, out = +val(w.getCell(r, 5)) || 0, lab = txt(w.getCell(r, 2));
      if (!date || !(inn || out)) continue;
      const own = (amt, inc) => expenses.find(e => e.src === jid && e.date === date && Math.abs(e.amount - amt) < 0.005 && !!e._in === inc && !e._jar);
      if (inn) { const hit = own(inn, true); if (hit) hit._jar = true; else moves.push({ id: X.uid('m'), jar: jid, date, kind: 'in', amount: r2(inn), note: lab }); continue; }
      const hit = own(out, false);
      if (hit) hit._jar = true; else moves.push({ id: X.uid('m'), jar: jid, date, kind: 'out', amount: r2(out), note: lab });
    }
  });
  expenses.forEach(e => { delete e._jar; delete e._in; });
  const seenE = new Set(), seenM = new Set(), [ex, b1] = sift(expenses, okExpense, seenE), [mv, b2] = sift(moves, okMove, seenM);
  return { cfg, expenses: ex, moves: mv, skipped: b1 + b2, backup: false };
}

/* ---------- checking a backup before it is written: the file could have been edited, so every record is checked
   and the ones that are not right are left out (and counted) instead of being written to the cloud ---------- */
const RC_CAP = 30e6; // receipts above this (characters of base64) are left out of the workbook
const ID_RE = /^[A-Za-z0-9_-]+$/;
const IMG_RE = /^data:image\/(png|jpeg|webp|svg\+xml);base64,[A-Za-z0-9+/]+=*$/, PDF_RE = /^data:application\/pdf;base64,[A-Za-z0-9+/]+=*$/;
const isObj = o => !!o && typeof o === 'object' && !Array.isArray(o);
const okId = id => typeof id === 'string' && id.length <= 128 && ID_RE.test(id);
const realDate = s => { if (typeof s !== 'string' || !/^\d{4}-\d{2}-\d{2}$/.test(s)) return false; const [y, m, d] = s.split('-').map(Number), t = new Date(Date.UTC(y, m - 1, d));
  return t.getUTCFullYear() === y && t.getUTCMonth() === m - 1 && t.getUTCDate() === d; };
const strs = (o, ks, n = 20000) => ks.every(k => o[k] == null || (typeof o[k] === 'string' && o[k].length <= n));
// amount must be a positive number (a number written as text is accepted and turned into a number)
const posAmount = o => { const a = typeof o.amount === 'string' && o.amount.trim() ? Number(o.amount) : o.amount; if (typeof a !== 'number' || !Number.isFinite(a) || !(a > 0)) return false; o.amount = a; return true; };
const okRecord = o => isObj(o) && okId(o.id) && realDate(o.date) && posAmount(o) && (o.deleted == null || typeof o.deleted === 'number')
  && strs(o, ['name'], 500) && strs(o, ['note'], 5000) && strs(o, ['sub', 'asset', 'src', 'jar'], 100) // same limits as firestore.rules
  && strs(o, ['status', 'due', 'ps', 'pe', 'kind', 'peer', 'xfer', 'imp', 'bankRef', 'orig', 'method', 'cycle']);
const okExpense = e => okRecord(e) && (e.extra == null || isObj(e.extra)) && (e.files == null || (Array.isArray(e.files) && e.files.every(f => isObj(f) && okId(f.k))));
const okMove = m => okRecord(m) && (m.kind === 'in' || m.kind === 'out');
const okComment = c => isObj(c) && okId(c.id) && typeof c.exp === 'string' && typeof c.text === 'string' && c.text.length <= 20000 && strs(c, ['uid', 'name', 'email']) && (c.at == null || typeof c.at === 'number');
const okIcon = i => isObj(i) && okId(i.id) && typeof i.data === 'string' && IMG_RE.test(i.data) && strs(i, ['name']);
const okReceipt = r => isObj(r) && okId(r.k) && typeof r.data === 'string' && (IMG_RE.test(r.data) || PDF_RE.test(r.data)) && strs(r, ['name', 'type']);
// keep the good ones, count the rest (an id seen before counts as bad too)
function sift(list, ok, seen, key = 'id') {
  const out = []; let bad = 0;
  for (const x of Array.isArray(list) ? list : []) { if (ok(x) && !seen.has(x[key])) { seen.add(x[key]); out.push(x); } else bad++; }
  return [out, bad];
}
function checkBackup(d, X) {
  const def = X.defaultConfig(), c = isObj(d.cfg) ? d.cfg : {}, cfg = { ...def };
  for (const [k, v] of Object.entries(c)) {
    if (!(k in def) && !['v', 'lastBackup', 'bankRules', 'bankImports', 'defAsset'].includes(k)) continue;
    const want = def[k];
    if (Array.isArray(want) ? Array.isArray(v) : want === undefined || want === null ? true : typeof v === typeof want) cfg[k] = v;
  }
  ['folders', 'assets', 'cats', 'jars', 'bills'].forEach(k => { cfg[k] = (cfg[k] || []).filter(x => isObj(x) && okId(x.id)); });
  cfg.cats.forEach(x => { x.subs = Array.isArray(x.subs) ? x.subs.filter(s => isObj(s) && okId(s.id)) : []; });
  if (cfg.bankImports != null && !Array.isArray(cfg.bankImports)) delete cfg.bankImports;
  if (cfg.bankRules != null && !isObj(cfg.bankRules)) delete cfg.bankRules;
  if (cfg.defAsset != null && typeof cfg.defAsset !== 'string') delete cfg.defAsset;
  const seenE = new Set(), seenM = new Set();
  const [expenses, b1] = sift(d.expenses, e => okExpense(e) && !e.deleted, seenE), [trash, b2] = sift(d.trash, e => okExpense(e) && !!e.deleted, seenE);
  const [moves, b3] = sift(d.moves, m => okMove(m) && !m.deleted, seenM), [movesTrash, b4] = sift(d.movesTrash, m => okMove(m) && !!m.deleted, seenM);
  const [comments, b5] = sift(d.comments, okComment, new Set()), [icons, b6] = sift(d.icons, okIcon, new Set()), [receipts, b7] = sift(d.receipts, okReceipt, new Set(), 'k');
  return { cfg, expenses, moves, trash, movesTrash, comments, icons, receipts, full: Array.isArray(d.comments), receiptsOmitted: d.receiptsOmitted || null,
    skipped: b1 + b2 + b3 + b4, skippedOther: b5 + b6 + b7, backup: true };
}

function pick(S) { const c = {}; ['folders', 'assets', 'cats', 'methods', 'fields', 'jars', 'bills', 'buffer', 'currency', 'fyStart', 'budget'].forEach(k => c[k] = S[k]); return c; }

// One month of one ledger for family or an accountant: 月報 (summary, accounts, categories, assets, bills), 明細, and 收據.
export async function exportMonthReport(X, R) {
  const ExcelJS = await lib();
  const [, sym, dp] = X.cur, num = `#,##0${dp ? '.' + '0'.repeat(dp) : ''}`, MONEY = `${num};[Red]-${num};"–"`, PCT = '0%';
  const wb = new ExcelJS.Workbook(); wb.creator = 'Biledger';
  const ws = wb.addWorksheet('月報', { views: [{ showGridLines: false }], pageSetup: { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0 } });
  [24, 16, 16, 16, 16].forEach((w, i) => { ws.getColumn(i + 1).width = w; });
  titleCell(ws.getCell('A1'), `${X.ledgerName || 'Biledger'}・${R.label}月報`);
  ws.pageSetup.margins = { left: 0.5, right: 0.5, top: 0.6, bottom: 0.6, header: 0.3, footer: 0.3 }; ws.headerFooter = { oddFooter: `&L&8${X.ledgerName || 'Biledger'}・${R.label}月報&R&8第 &P 頁，共 &N 頁` };
  note(ws.getCell('A2'), `${R.assetLabel}・${R.ms.replace(/-/g, '/')} – ${R.me.replace(/-/g, '/')}・金額單位 ${X.currencyCode || ''}・匯出日期 ${new Date().toISOString().slice(0, 10).replace(/-/g, '/')}・只算已付`);
  let r = 4;
  const section = (t, hint) => { ws.getCell(r, 1).value = t; ws.getCell(r, 1).font = { name: FONT, size: 12, bold: true }; if (hint) note(ws.getCell(r, 2), hint); r++; };
  const put = (row, vals, fmts = [], opts = {}) => vals.forEach((v, i) => { const c = ws.getCell(row, i + 1); c.value = v; cellStyle(c, fmts[i] || null, opts); });
  const head = cols => { cols.forEach((h, i) => { const c = ws.getCell(r, i + 1); c.value = h; c.font = { name: FONT, bold: true, color: { argb: 'FFFFFFFF' } }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: GREEN } }; c.alignment = { horizontal: i ? 'right' : 'left' }; }); r++; };

  section('摘要');
  head(['項目', '本月', '上個月', R.ytdLabel.replace(/（.*/, '')]);
  const s0 = r;
  put(r++, ['收入', R.cur.income, R.prev.income, R.ytd.income], [null, MONEY, MONEY, MONEY]);
  put(r++, ['支出', R.cur.spend, R.prev.spend, R.ytd.spend], [null, MONEY, MONEY, MONEY]);
  ['B', 'C', 'D'].forEach((col, i) => { const c = ws.getCell(r, i + 2); c.value = { formula: `${col}${s0}-${col}${s0 + 1}`, result: r2([R.cur, R.prev, R.ytd][i].net) }; cellStyle(c, MONEY, { bold: true, soft: true }); });
  const nl = ws.getCell(r, 1); nl.value = '淨額（收入−支出）'; cellStyle(nl, null, { bold: true, soft: true }); r += 2;

  if (R.jars.length) {
    section('帳戶', '期末餘額應該和銀行對帳單一致');
    head(['帳戶', '期初餘額', '存入', '扣除', '期末餘額']);
    R.jars.forEach(j => { put(r, [j.name, j.open, j.inn, j.out], [null, MONEY, MONEY, MONEY]);
      const c = ws.getCell(r, 5); c.value = { formula: `B${r}+C${r}-D${r}`, result: r2(j.close) }; cellStyle(c, MONEY, { bold: true }); r++; });
    r++;
  }
  const cats = (title, list, total) => {
    section(title);
    head(['類別', '金額', '佔比']);
    list.forEach(k => {
      put(r, [k.name, k.amount, total ? k.amount / total : 0], [null, MONEY, PCT], { bold: true, soft: true }); r++;
      k.subs.forEach(x => { put(r, [`　${x.name}`, x.amount, total ? x.amount / total : 0], [null, MONEY, PCT]); r++; });
    });
    put(r, ['合計', total, list.length ? 1 : 0], [null, MONEY, PCT], { bold: true }); r += 2;
  };
  if (R.spendCats.length) cats('支出（依類別）', R.spendCats, R.cur.spend);
  if (R.incomeCats.length) cats('收入（依類別）', R.incomeCats, R.cur.income);
  if (R.assets.length) {
    section('依資產');
    head(['資產', '收入', '支出', '淨額']);
    R.assets.forEach(a => { put(r, [(a.group ? a.group + '・' : '') + a.name, a.income, a.spend], [null, MONEY, MONEY]);
      const c = ws.getCell(r, 4); c.value = { formula: `B${r}-C${r}`, result: r2(a.net) }; cellStyle(c, MONEY, { bold: true }); r++; });
    r++;
  }
  if (R.due.length || R.next.length) {
    section('待繳和下個月預計');
    head(['日期', '項目', '金額', '狀態']);
    R.due.forEach(d => { put(r++, [utc(d.date), d.name, d.amount, '待繳'], [DATE, null, MONEY]); });
    R.next.forEach(d => { put(r++, [utc(d.date), d.name, r2(d.amount), d.inc ? '預計收入' : '預計（估算）'], [DATE, null, MONEY]); });
  }

  // 明細
  const d = wb.addWorksheet('明細', { views: [{ state: 'frozen', ySplit: 2, showGridLines: false }] });
  const cols = [['日期', 12], ['資產', 22], ['大類', 11], ['類別', 14], ['名稱', 22], ['收入', 13], ['支出', 13], ['存錢罐', 12], ['備註', 30], ['收據', 7], ['留言', 30]];
  const first = 3, last = 2 + Math.max(R.rows.length, 1);
  d.getCell('A1').value = '合計'; d.getCell('A1').font = { name: FONT, bold: true };
  [['F1', `SUBTOTAL(109,F${first}:F${last})`, R.cur.income], ['G1', `SUBTOTAL(109,G${first}:G${last})`, R.cur.spend], ['I1', 'F1-G1', R.cur.net]].forEach(([a, f, v]) => { const c = d.getCell(a); c.value = { formula: f, result: r2(v) }; c.font = { name: FONT, bold: true }; c.numFmt = MONEY; });
  d.getCell('H1').value = '淨額'; d.getCell('H1').font = { name: FONT, bold: true }; d.getCell('H1').alignment = { horizontal: 'right' };
  header(d, 2, cols);
  R.rows.forEach((e, i) => { const row = first + i;
    [utc(e.date), e.asset, e.cat, e.sub, e.name, e.inc ? e.amount : null, e.inc ? null : e.amount, e.jar, e.note, e.receipt > 1 ? e.receipt + ' 個' : e.receipt ? '有' : '', e.comments].forEach((v, j) => {
      const c = d.getCell(row, j + 1); c.value = v; cellStyle(c, j === 0 ? DATE : (j === 5 || j === 6) ? MONEY : null, { center: [0, 9].includes(j) }); if (i % 2) c.fill = fill(C.band); if (j === 10 || j === 8) c.alignment = { wrapText: true, vertical: 'top' }; }); });
  d.autoFilter = { from: { row: 2, column: 1 }, to: { row: last, column: cols.length } };

  // 收據: each photo under a caption, scaled to 360 px wide
  if (R.photos?.length) {
    const p = wb.addWorksheet('收據', { views: [{ showGridLines: false }] });
    p.getColumn(1).width = 60;
    let row = 1;
    for (const ph of R.photos) {
      const cap = p.getCell(row, 1); cap.value = `${ph.date.replace(/-/g, '/')}　${ph.name}　${ph.amount < 0 ? '-' : ''}${sym}${Math.abs(ph.amount).toFixed(dp)}`; cap.font = { name: FONT, bold: true };
      row++;
      if (ph.pdf) { const c = p.getCell(row, 1); c.value = `PDF 收據：${ph.pdf}（請在 App 內查看）`; c.font = { name: FONT, color: { argb: 'FF6B7570' } }; row += 2; continue; }
      const w = 360, h = Math.round(w * (ph.h || 1) / (ph.w || 1));
      const id = wb.addImage({ base64: ph.data, extension: 'jpeg' });
      p.addImage(id, { tl: { col: 0, row: row - 1 }, ext: { width: w, height: h } });
      row += Math.ceil(h / 20) + 2;
    }
  }
  const buf = await wb.xlsx.writeBuffer();
  return new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}
