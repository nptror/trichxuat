// Run with ExcelJS 4.4.0 installed, or set EXCELJS_MODULE. Checks parseCbm finds columns by header in both CBM layouts.
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const ExcelJS = require(process.env.EXCELJS_MODULE || 'exceljs');
const html = fs.readFileSync(process.argv[2] || path.join(__dirname, 'DongCont.html'), 'utf8');
const context = vm.createContext({ ExcelJS, Uint8Array, ArrayBuffer, Date });
for (const id of ['embedded-template', 'core']) {
  const start = html.indexOf(`<script id="${id}">`) + `<script id="${id}">`.length;
  vm.runInContext(html.slice(start, html.indexOf('</script>', start)), context);
}
// JSON round-trip: arrays from the vm realm fail deepStrictEqual against this realm's arrays.
const parse = wb => { context.wb = wb; return JSON.parse(vm.runInContext('JSON.stringify(parseCbm(wb))', context)); };
const book = rows => { const wb = new ExcelJS.Workbook(), ws = wb.addWorksheet('CBM'); rows.forEach(r => ws.addRow(r)); return [wb, ws]; };

// Cont layout: Sets/Carton pair per cont, label row ("TOTAL", "CONT 1") under the Sets headers, PO heading rows.
{
  const [wb] = book([
    ['CBM PO# 65395 SV + 65116 NHAT HUY'],
    ['ARTICLE NAME', 'CODE', 'L', 'W', 'H', 'SETS', 'CARTON', 'SETS', 'CARTON'],
    [null, null, null, null, null, 'TOTAL', null, 'CONT 1\nEBKG123', null],
    ['PO# 65395'],
    ['Chair', 'C1', 100, 200, 300, 2, 2, 1, 1],
    ['BOX 2/2', null, 50, 60, 70, null, 2, null, 1],
    ['PO# 65116'],
    ['Crate', 'Q1', 10, 20, 30, 1, 1, 0, 0],
    ['TOTAL'],
  ]);
  const p = parse(wb);
  assert.deepEqual(p.conts.map(c => c.name), ['TOTAL', 'CONT 1']);
  assert.deepEqual(p.rows.map(r => [r.po, r.group, r.code, r.qty, r.pkgs, r.auxiliary]),
    [['65395', 0, 'C1', 2, 2, false], ['65395', 0, '', null, 2, true], ['65116', 1, 'Q1', 1, 1, false]]);
}

// Flat layout of one container: columns reordered, PO column, "CTN SIZE" merged over L/W/H, merged name/code.
{
  const [wb, ws] = book([
    ['CBM PO# 65144 NHF + 65789 SKVN'],
    ['FAC', 'PO NO:', 'Qty\nPCS', 'PART', 'Description', 'No of carton', 'unit/pack', 'CTN SIZE(mm)\n (WxDxH)', null, null, 'CBM'],
    ['NHF', 65144, 2, 'LC5491-A', 'Privacy Chair', 2, 1, 1030, 1030, 1300],
    ['SKVN', '65789 Knoxville', 120, '86P801XC', 'Vanity Base', 60, 2, 1134, 366, 582],
    [null, '65789 Knoxville', 2, null, null, 1, 2, 1134, 366, 582],
    ['TOTAL', null, null, null, null, 63],
  ]);
  ws.mergeCells('H2:J2'); ws.mergeCells('D4:D5'); ws.mergeCells('E4:E5');
  const p = parse(wb);
  assert.deepEqual(p.conts, [{ name: 'TOTAL', sets: 'C', carton: 'F', booking: '', seal: '' }]);
  assert.deepEqual(p.rows.map(r => [r.po, r.group, r.code, r.name, r.qty, r.pkgs, r.L, r.W, r.H]), [
    ['65144', 0, 'LC5491-A', 'Privacy Chair', 2, 2, 1030, 1030, 1300],
    ['65789', 1, '86P801XC', 'Vanity Base', 120, 60, 1134, 366, 582],
    // Name/code merged down from the row above: an extra carton of the same item (one INV line, 120 + 2), not a second item.
    ['65789', 1, '', '', 2, 1, 1134, 366, 582],
  ]);
  assert.deepEqual(p.totals, { qty: 124, pkgs: 63 });
  assert.deepEqual(p.rows.map(r => r.fac), ['NHF', 'SKVN', 'SKVN'], 'FAC is written once per block and carried down');
  assert.deepEqual(p.rows.map(r => r.auxiliary), [false, false, true]);
  // An unmerged size header must not silently read the neighbouring columns as dimensions.
  ws.unMergeCells('H2:J2');
  assert.throws(() => parse(wb), /gộp đúng 3 cột/);
}
// Flat layout with a "PCS" quantity header, ended by an unlabeled =SUM row instead of TOTAL.
{
  const [wb, ws] = book([
    ['PO# 66153 NGX + 66144 SKVN HWS SEATTLE'],
    ['No.', 'PO NO.', 'PART', 'Description', 'PCS', 'NO OF CARTON', 'CTN SIZE(mm)\n (WxDxH)'],
    [1, 66153, 'PA-103-C', 'Swivel Chair', 6, 6, 990, 990, 930],
    [2, 66144, 'PA-106-C', 'Dining Chair', 10, 5, 596, 757, 1006],
    [null, null, null, null, null, { formula: 'SUM(F3:F4)', result: 11 }],
    [null, null, null, 'Ghi chú không phải hàng'],
  ]);
  ws.mergeCells('G2:I2');
  const p = parse(wb);
  assert.deepEqual(p.rows.map(r => [r.po, r.code, r.qty, r.pkgs]), [['66153', 'PA-103-C', 6, 6], ['66144', 'PA-106-C', 10, 5]]);
  assert.equal(p.totalRow, 5);
}
// Per-PO "TOTAL PO …" subtotals and "Total …" notes do not end the table; 6-digit PO; "6 pcs" / "1,030";
// alternate headers (ITEM NAME, CODE beats PART, Q'TY, CTNS, W/D/H with "(mm)"); GRAND TOTAL ends it.
{
  const sum = (f, result) => ({ formula: f, result });
  const [wb] = book([
    ['PO# 100001 + 66144'],
    ['PART', 'CODE', 'ITEM NAME', "Q'TY", 'CTNS', 'W (mm)', 'D (mm)', 'H (mm)', 'NOTE'],
    ['p1', 'A1', 'Chair', '6 pcs', 6, '1,030', 500, 900, 'Total 2 boxes per set'],
    [null, null, null, null, sum('SUM(E3)', 6)],
    ['TOTAL PO 100001', null, null, 6, 6],
    ['PO# 66144'],
    ['p2', 'B1', 'Table', 2, 1, 800, 800, 750],
    ['GRAND TOTAL', null, null, 8, 7],
  ]);
  const p = parse(wb);
  assert.deepEqual(p.rows.map(r => [r.po, r.group, r.code, r.name, r.qty, r.pkgs, r.L, r.W, r.H]), [
    ['100001', 0, 'A1', 'Chair', 6, 6, 1030, 500, 900],
    ['66144', 1, 'B1', 'Table', 2, 1, 800, 800, 750],
  ]);
  assert.equal(p.totalRow, 8);
}
// PO# / CODE / Description / QTY / "NO OF PKGS" / "DIMENSION OF CARTONS" merged over L, W, H.
{
  const [wb, ws] = book([
    ['PO#', 'CODE', 'Description', 'QTY', 'NO OF\nPKGS', 'DIMENSION OF CARTONS'],
    ['65144', 'LC5491-A', 'Chair', 2, 2, 1030, 1030, 1300],
    ['65529', 'QZ1', 'Crate', 1, 1, 1543, 730, 835],
    ['TOTAL', null, null, 3, 3],
  ]);
  ws.mergeCells('F1:H1');
  const p = parse(wb);
  assert.deepEqual(p.rows.map(r => [r.po, r.code, r.name, r.qty, r.pkgs, r.L, r.W, r.H]), [
    ['65144', 'LC5491-A', 'Chair', 2, 2, 1030, 1030, 1300],
    ['65529', 'QZ1', 'Crate', 1, 1, 1543, 730, 835],
  ]);
}
// Any quantity column keeps only rows with a number above 0: blank, "-" and 0 rows are dropped.
{
  const [wb] = book([
    ['PO# 65001'],
    ['DESCRIPTION', 'CODE', 'L', 'W', 'H', 'SETS', 'CARTON', 'SETS 2', 'CARTON 2'],
    ['Chair', 'C1', 5, 5, 9, 4, 2, 4, 2],
    ['Table', 'T1', 8, 8, 7, null, null, 1, 1],
    ['Stool', 'S1', 3, 3, 4, 0, 0, null, null],
    ['Bench', 'B1', 3, 3, 4, '-', '-', null, null],
    ['Desk', 'D1', 3, 3, 4, 2, '-', null, null],
  ]);
  assert.deepEqual(parse(wb).rows.map(r => [r.code, r.qty, r.pkgs]), [['C1', 4, 2], ['D1', 2, null]]);
  context.wb = wb;
  const p = JSON.parse(vm.runInContext(`JSON.stringify(parseCbm(wb,{map:{row:2,name:'A',code:'B',L:'C',W:'D',H:'E',sets:'H',carton:'I'}}))`, context));
  assert.deepEqual(p.rows.map(r => [r.code, r.qty]), [['C1', 4], ['T1', 1]]);
}
// "TOTAL ( Set ) :" ends the table; footer below (a stray "A" in Sets, "9x40HC" under CODE) is never read.
{
  const [wb] = book([
    ['PO# 65565'],
    ['DESCRIPTION', 'CODE', 'L', 'W', 'H', 'SETS', 'CARTON'],
    ['Chair', 'C1', 500, 500, 900, 4, 2],
    ['TOTAL  ( Set ) :', null, null, null, null, 4, 2],
    [null, null, null, null, null, 'A'],
    [null, '9x40HC'],
  ]);
  const p = parse(wb);
  assert.deepEqual(p.rows.map(r => [r.code, r.qty, r.pkgs]), [['C1', 4, 2]]);
  assert.equal(p.totalRow, 4);
}
// Headers split over two rows; no TOTAL label, sums only in the CBM column via SUBTOTAL.
{
  const [wb] = book([
    ['PO# 65000'],
    ['Description', 'CODE', 'L', 'W', 'H', null, 'CBM'],
    [null, null, null, null, null, 'PCS', 'NO OF CARTON'],
    ['Sofa', 'S1', 2000, 900, 800, 3, 3],
    [null, null, null, null, null, null, { formula: 'SUBTOTAL(9,G3)', result: 3 }],
  ]);
  // CBM and NO OF CARTON share column G here only to keep the fixture small.
  const p = parse(wb);
  assert.deepEqual(p.rows.map(r => [r.code, r.qty, r.pkgs]), [['S1', 3, 3]]);
  assert.equal(p.totalRow, 5);
}
// User-renamed headers: "PO#", "NO OF\nPKGS", "DIMENSION OF CARTONS" merged over three columns.
{
  const [wb, ws] = book([
    ['PO# 66153 NGX + 66144 SKVN'],
    ['PO#', 'CODE', 'Description', 'QTY', 'NO OF\nPKGS', 'DIMENSION OF CARTONS'],
    [66153, 'PA-103-C', 'Swivel Chair', 6, 6, 990, 990, 930],
    [66144, 'PA-106-C', 'Dining Chair', 10, 5, 596, 757, 1006],
    ['TOTAL', null, null, 16, 11],
  ]);
  ws.mergeCells('F2:H2');
  const p = parse(wb);
  assert.deepEqual(p.rows.map(r => [r.po, r.group, r.code, r.qty, r.pkgs, r.L, r.W, r.H]), [
    ['66153', 0, 'PA-103-C', 6, 6, 990, 990, 930], ['66144', 1, 'PA-106-C', 10, 5, 596, 757, 1006]]);
}
// A row with quantities but no name, code or size is an error, not a silent skip.
{
  const [wb] = book([
    ['PO# 65000'],
    ['Description', 'CODE', 'L', 'W', 'H', 'PCS', 'CARTON'],
    ['Sofa', 'S1', 2000, 900, 800, 3, 3],
    [null, null, null, null, null, 2, 2],
    ['TOTAL', null, null, null, null, 5, 5],
  ]);
  assert.throws(() => parse(wb), /dòng 4: có số lượng nhưng thiếu/);
}
// Table end by structure, whatever the label says: the first sums row after the last item; footer below is ignored
// (formula rows with #REF!, "% Cont 40 HQ", a stray "A" in the quantity column).
{
const [wb] = book([
['PO# 65395'],
['Description', 'CODE', 'L', 'W', 'H', 'PCS', 'CARTON'],
['Sofa', 'S1', 2000, 900, 800, 3, 3],
['Chair', 'C1', 500, 500, 900, 2, 1],
['Cộng hàng ( Set ) :', null, null, null, null, {formula: 'SUM(F3:F4)', result: 5}, {formula: 'SUM(G3:G4)', result: 4}],
['% Cont 40 HQ', null, null, null, null, {formula: 'SUMPRODUCT(#REF!,F3:F4)', result: {error: '#REF!'}}],
[null, null, null, null, null, 'A'],
]);
const p = parse(wb);
assert.equal(p.totalRow, 5);
assert.deepEqual(p.rows.map(r => [r.code, r.qty, r.pkgs]), [['S1', 3, 3], ['C1', 2, 1]]);
assert.deepEqual(p.fileTotals, { qty: 5, pkgs: 4 }, 'total row figures are read for the cross-check');
}
// No TOTAL row at all: the table ends after the last item.
{
const [wb] = book([
['PO# 65395'],
['Description', 'CODE', 'L', 'W', 'H', 'PCS', 'CARTON'],
['Sofa', 'S1', 2000, 900, 800, 3, 3],
]);
assert.deepEqual(parse(wb).rows.map(r => r.code), ['S1']);
assert.deepEqual(parse(wb).fileTotals, { qty: null, pkgs: null }, 'no total row: nothing to cross-check');
}
// "HOME 2" layout: PO# / DESCRIPTION / CODE, "Dimension OF CARTONS" over L/W/H, TOTAL as Q'ty Set + Q'ty Cart, the cont as
// QTY + NO OF PKGS with "BKG …" above and "Cont 17 KNQ / seal" in the label row, "-" for zero. Header text in one cell or split over two rows.
for (const split of [false, true]) {
  const head = (a, b) => split ? [a, b] : [`${a}\n${b}`, null];
  const [q1, q2] = head("Q'ty", 'Set'), [c1, c2] = head("Q'ty", 'Cart');
  const [wb, ws] = book([
    ['', 'PO 65407 SV + 65414 NHAT HUY'],
    [],
    ['PO#', 'DESCRIPTION', 'CODE', 'Dimension OF CARTONS', null, null, 'KG', q1, c1, 'QTY', 'NO OF PKGS', q1, c1],
    [null, null, null, 'L', 'W', 'H', null, q2, c2, null, null, q2, c2],
    [null, null, null, null, null, null, null, null, null, 'BKG 281522050'],
    ['R9', 'SO# 65407 Home 2', null, null, null, null, null, 'TOTAL', null, 'Cont 17 KNQ\nMRSU5765067 / ML-VN1136120', null, 'the remaining'],
    [1, 'GR-301(CU) KING HEADBOARD\nBOX 1/2 Cụm center HB', '86Y002XB146', 1910, 1535, 140, 60, 133, 133, 5, 5, '-', '-'],
    [null, 'BOX 2/2 Cụm L-R Panel', null, 1520, 695, 175, 37, null, 133, null, 5, null, '-'],
    [2, 'GR-331(CU) King Platform Bed Base', '86A016XB137', 2160, 1065, 175, 112, 128, 128, '-', '-', '-', '-'],
    ['TOTAL', null, null, null, null, null, null, 261, 394, 5, 10],
  ]);
  if (!split) for (const c of ['A', 'B', 'C', 'G', 'H', 'I', 'J', 'K', 'L', 'M']) ws.mergeCells(`${c}3:${c}4`);
  ws.mergeCells('D3:F3'); ws.mergeCells('H6:I6'); ws.mergeCells('J5:K5'); ws.mergeCells('J6:K6'); ws.mergeCells('L6:M6');
  const p = parse(wb);
  assert.deepEqual(p.conts.map(c => [c.name, c.sets, c.carton, c.booking, c.seal]), [
    ['TOTAL', 'H', 'I', '', ''], ['Cont 17 KNQ', 'J', 'K', '281522050', 'MRSU5765067 / ML-VN1136120'], ['the remaining', 'L', 'M', '', '']], `split=${split}`);
  assert.deepEqual(p.rows.map(r => r.fac), ['', '', ''], 'no FAC column: factory stays empty');
  assert.deepEqual(p.rows.map(r => r.kgCbm), [60, 37, 112], 'optional KG column is read per row, boxes included');
  assert.deepEqual(p.rows.map(r => [r.po, r.code, r.qty, r.pkgs, r.auxiliary]), [['65407', '86Y002XB146', 133, 133, false], ['65407', '', null, 133, true], ['65407', '86A016XB137', 128, 128, false]]);
  context.wb = wb;
  const cont = JSON.parse(vm.runInContext('JSON.stringify(parseCbm(wb,{cont:1}))', context));
  assert.deepEqual(cont.rows.map(r => [r.code, r.qty, r.pkgs]), [['86Y002XB146', 5, 5], ['', null, 5]], 'cont column: "-" means none, the bed base is not in this cont');
}
// Unknown header names: auto detection fails; the manual column picker (opts.map) reads them, carton left of sets, no TOTAL row.
{
const [wb] = book([
['PO# 65001'],
['Mô tả', 'Mã', 'Kiện', 'SL', 'Dài', 'Rộng', 'Cao'],
['Sofa', 'S1', 2, 3, 2000, 900, 800],
['Chair', 'C1', 4, 8, 500, 500, 900],
]);
assert.throws(() => parse(wb), /không tìm thấy dòng tiêu đề/);
context.wb = wb;
const p = JSON.parse(vm.runInContext(`JSON.stringify(parseCbm(wb,{map:{row:2,name:'A',code:'B',carton:'C',sets:'D',L:'E',W:'F',H:'G'}}))`, context));
assert.deepEqual(p.rows.map(r => [r.po, r.code, r.qty, r.pkgs, r.L, r.W, r.H]), [['65001', 'S1', 3, 2, 2000, 900, 800], ['65001', 'C1', 8, 4, 500, 500, 900]]);
assert.throws(() => vm.runInContext(`parseCbm(wb,{map:{row:2,name:'A',code:'A',carton:'C',sets:'D',L:'E',W:'F',H:'G'}})`, context), /Mỗi cột chỉ được chọn/);
}
console.log('PASS: cont layout (label row, PO headings, BOX 2/2); flat layout (header-only, PO column, merged CTN SIZE); unmerged size rejected; PCS header + unlabeled SUM row; subtotals/notes, 6-digit PO, text numbers, alternate headers, W/D/H, GRAND TOTAL; two-row headers + SUBTOTAL end; unnamed quantity row rejected.');
// The boss's two reference CBMs in ../format (multi-cont, and flat with FAC / PO NO / PART): rows and totals must match their TOTAL rows.
// shortcut: format/ is not in git (customer data), so on a machine without it this part is skipped and says so.
const formatDir = path.join(__dirname, '..', 'format');
const reference = [
  ['PO 65565 SV + 65881, 65882, 65883 NHAT HUY + 65556 NHF Queens Creek AZ HWS.xlsx', { rows: 52, qty: 1067, pkgs: 1253, fileTotals: { qty: 1067, pkgs: 1253 } }],
  ['list hàng nhập kho thang 12- cont 1 đi SAL- đóng hàng ngày 03 rev.xlsx', { rows: 26, qty: 136, pkgs: 113, fileTotals: { qty: 136, pkgs: 113 } }],
];
(async () => {
  for (const [name, want] of reference) {
    const file = path.join(formatDir, name);
    if (!fs.existsSync(file)) { console.log(`SKIP (không có file): format/${name}`); continue; }
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(file);
    const p = parse(wb);
    assert.deepEqual({ rows: p.rows.length, ...p.totals, fileTotals: p.fileTotals }, want, name);
  }
  console.log('PASS: boss reference formats in format/ (rows and totals match their TOTAL rows).');
})().catch(error => { console.error(error); process.exitCode = 1; });
