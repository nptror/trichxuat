// Run with ExcelJS 4.4.0 and JSZip 3.10.1 installed, or set their module paths.
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const ExcelJS = require(process.env.EXCELJS_MODULE || 'exceljs');
const JSZip = require(process.env.JSZIP_MODULE || 'jszip');
const XLSX = require(process.env.XLSX_MODULE || 'xlsx');
const html = fs.readFileSync(process.argv[2] || path.join(__dirname, 'DongCont.html'), 'utf8');
const context = vm.createContext({ ExcelJS, JSZip, XLSX, Uint8Array, ArrayBuffer, Date });
for (const id of ['embedded-template', 'core']) {
  vm.runInContext(html.match(new RegExp(`<script id="${id}">([\\s\\S]*?)</script>`))[1], context);
}
async function main() {
  const template = new ExcelJS.Workbook();
  await template.xlsx.load(Buffer.from(vm.runInContext('TEMPLATE_B64', context), 'base64'));
  context.template = template;
  const wb = vm.runInContext(`fillTemplate(template, [{id:1,group:0,po:'65395',name:'Regression item',code:'TEST',qty:2,pkgs:2,L:100,W:200,H:300}], readHeader(template))`, context);
  const raw = await wb.xlsx.writeBuffer();
  const rawZip = await JSZip.loadAsync(raw);
  const names = Object.keys(rawZip.files).filter(n => /^xl\/worksheets\/sheet\d+\.xml$/.test(n));
  assert.equal(names.length, 3);
  let reproduced = 0;
  for (const name of names) {
    if (/<pageSetUpPr\b[^>]*\/>\s*<outlinePr\b/.test(await rawZip.file(name).async('string'))) reproduced++;
  }
  assert.equal(reproduced, 3, 'Pinned ExcelJS must reproduce the defect on all three export sheets');
  context.wb = wb;
  // Before the fix, inspect the actual raw export so this test fails on its bad order.
  const fixed = vm.runInContext('typeof writeExcelCompatibleBuffer', context) === 'function'
    ? await vm.runInContext('writeExcelCompatibleBuffer(wb)', context) : raw;
  const fixedZip = await JSZip.loadAsync(fixed);
  assert.deepEqual(Object.keys(fixedZip.files).sort(), Object.keys(rawZip.files).sort());
  for (const name of names) {
    const xml = await fixedZip.file(name).async('string');
    assert.match(xml, /<outlinePr\b[^>]*\/>\s*<pageSetUpPr\b/, `${name}: outlinePr must precede pageSetUpPr`);
  }
  for (const name of Object.keys(rawZip.files)) {
    if (rawZip.files[name].dir) continue;
    const before = await rawZip.file(name).async('string');
    const after = await fixedZip.file(name).async('string');
    if (names.includes(name)) {
      const expected = before.replace(/(<pageSetUpPr\b[^>]*\/>)(\s*)(<outlinePr\b[^>]*\/>)/g, '$3$2$1');
      assert.equal(after, expected, `${name}: only property order may change`);
    } else {
      // Core timestamps can differ between the two independent ExcelJS serializations.
      if (name !== 'docProps/core.xml') assert.equal(after, before, `${name}: unrelated part changed`);
    }
  }
  const reloaded = new ExcelJS.Workbook();
  await reloaded.xlsx.load(fixed);
  assert.equal(reloaded.getWorksheet('DO').getCell('B17').value, 'Regression item');
  assert.equal(reloaded.getWorksheet('DO').getCell('K17').formula, '(H17*I17*J17)/10^9');
  // Non-default outline settings must survive; a workaround must not drop them.
  const custom = new ExcelJS.Workbook();
  custom.addWorksheet('Custom', {properties:{outlineProperties:{summaryBelow:false,summaryRight:false}},pageSetup:{fitToPage:true}});
  context.custom = custom;
  const customZip = await JSZip.loadAsync(await vm.runInContext('writeExcelCompatibleBuffer(custom)', context));
  assert.match(await customZip.file('xl/worksheets/sheet1.xml').async('string'), /<outlinePr summaryBelow="0" summaryRight="0"\/><pageSetUpPr/);
  assert.match(html, /buffer=await writeExcelCompatibleBuffer\(wb\)/, 'Download handler must use the corrected writer');
  // Catalog: the embedded template is itself a finished DO-PKL-INV file; CODE → unit/KG/HS from DO, price from INV.
  vm.runInContext('catalog=readCatalog(template)', context);
  assert.equal(vm.runInContext(`catalog.get('SC545-A - F').hs`, context), '94039990', 'HS text is trimmed');
  const out = vm.runInContext(`fillTemplate(template, catalogRows([
    {id:'a',group:0,po:'65395',name:'Vanity',code:'19A814LA065',qty:2,pkgs:3},
    {id:'b',group:0,po:'65395',name:'',code:'',auxiliary:true,parentId:'a',qty:null,pkgs:3},
    {id:'c',group:0,po:'64834',name:'Wardrobe',code:'S4606A501RA064',qty:4,pkgs:4},
    {id:'d',group:0,po:'64834',name:'New item',code:'UNKNOWN',qty:1,pkgs:1}], catalog), readHeader(template))`, context);
  const DO = out.getWorksheet('DO'), PKL = out.getWorksheet('PKL'), INV = out.getWorksheet('INV');
  assert.deepEqual([DO.getCell('F17').value, DO.getCell('L17').value, DO.getCell('P17').value, DO.getCell('M17').value.result], ['SET', 130, 94035000, 390]);
  assert.equal(DO.getCell('L18').value, null, 'box 2 has no KG in the catalog: stays blank, not the main box KG');
  assert.equal(DO.getCell('P18').value, 94035000, 'box row takes its main item HS');
  assert.deepEqual([PKL.getCell('F17').value, PKL.getCell('L17').value, PKL.getCell('P17').value], ['SET', 130, null]);
  assert.deepEqual([INV.getCell('E25').value, INV.getCell('F25').value, INV.getCell('G25').value.result], ['SET', 325, 1300]);
  assert.deepEqual([INV.getCell('E26').value, INV.getCell('F26').value], [null, null], 'unknown code stays blank');
  assert.equal(INV.getCell('G27').value.result, 1300, 'INV total amount');
  // Customs declaration (VNACCS layout): labels with values to their right, goods lines marked <01>, <02>; VN numbers.
  const line = (r, rows) => rows.map(([c, v]) => [r, c, v]);
  const declaration = (soTK, items, gross = '') => {
    const cells = [[0, 2, 'Số tờ khai'], [0, 5, soTK], [3, 2, 'Tổng trọng lượng hàng (Gross)'], [3, 8, gross], [3, 12, 'KGM'],
      [4, 2, 'Mã loại hình'], [4, 5, 'B11 Xuất kinh doanh'], [5, 2, 'Ngày đăng ký'], [5, 5, '9/11/2026 10:00:00'],
      [6, 2, 'Tên cơ quan Hải quan tiếp nhận tờ khai'], [6, 5, 'HQTTHUAN'], [7, 2, 'Địa điểm lưu kho'], [7, 5, '02PJW02']];
    items.forEach(([hs, desc, qty, unit, price], i) => {
      const r = 10 + i * 8;
      cells.push(...line(r, [[2, `<0${i + 1}>`]]), ...line(r + 2, [[2, 'Mã số hàng hóa'], [5, hs], [11, 'Mã quản lý riêng']]), ...line(r + 3, [[2, 'Mô tả hàng hóa'], [5, desc]]),
        ...line(r + 4, [[14, 'Số lượng (1)'], [16, qty], [24, unit]]), ...line(r + 5, [[14, 'Đơn giá hóa đơn'], [17, price], [21, '-'], [22, 'USD'], [24, unit]]));
    });
    const ws = {};
    for (const [r, c, v] of cells) ws[XLSX.utils.encode_cell({ r, c })] = { t: 's', v };
    ws['!ref'] = 'A1:Z60';
    const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'TKX'); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['x']]), 'HANG');
    return XLSX.read(XLSX.write(wb, { type: 'buffer', bookType: 'xls' }));
  };
  context.d1 = declaration('309154371210', [['94016100', 'Ghế sofa Stool, QC: 47*42*64 cm. Hàng mới 100% BS541-CH-A#&VN', '4', 'PCE', '156,4'],
    ['94016100', 'Ghế sofa Lounge, Hàng mới 100% LC5481-A2#&VN', '2', 'PCE', '270'],
    ['68109900', 'NH8069_Đá thạch anh nhân tạo#&VN', '108,19', 'MTK', '307,65'],
    ['83024290', 'Khung chân bàn, P/N: 54P304XA-03-003, KT:19', '100', 'PCE', '10']], '2.403,5');
  context.d2 = declaration('309168535600', [['94039990', 'Chân trong bằng sắt, P/N: 54P304XA-03-003, KT:19', '125', 'PCE', '12']]);
  const decl = vm.runInContext('decl=new Map([readDeclaration(d1),readDeclaration(d2)].map(d=>[d.soTK,d]))', context);
  assert.deepEqual(JSON.parse(vm.runInContext('JSON.stringify(decl.get("309154371210").items[2])', context)),
    { soTK: '309154371210', desc: 'NH8069_Đá thạch anh nhân tạo#&VN', hs: 68109900, qty: 108.19, unit: 'M2', price: 307.65 }, 'VN numbers, MTK → M2');
  const rowsWithDecl = JSON.parse(vm.runInContext(`JSON.stringify(catalogRows([
    {id:'a',code:'LC5481-A',qty:2},{id:'b',code:'BS541-CH-A',qty:4},{id:'c',code:'',auxiliary:true,qty:null},
    {id:'d',code:'54P304XA-03-003',qty:125},{id:'e',code:'54P304XA-03-003',qty:100},{id:'f',code:'19A814LA065',qty:1}], catalog, decl))`, context));
  assert.equal(rowsWithDecl[0].desc, null, 'LC5481-A must not match LC5481-A2');
  assert.deepEqual([rowsWithDecl[1].desc.slice(0, 14), rowsWithDecl[1].unit, rowsWithDecl[1].price, rowsWithDecl[1].hs], ['Ghế sofa Stool', 'PCS', 156.4, 94016100]);
  assert.equal(rowsWithDecl[2].desc, null, 'box row gets no description');
  assert.deepEqual([rowsWithDecl[3].price, rowsWithDecl[4].price], [12, 10], 'same code on two declarations: matched by quantity');
  assert.deepEqual([rowsWithDecl[5].desc, rowsWithDecl[5].unit, rowsWithDecl[5].hs], [null, 'SET', 94035000], 'no declaration: falls back to the DO-PKL-INV catalog');
  const declOut = vm.runInContext(`fillTemplate(template, catalogRows([{id:'b',group:0,po:'65144',name:'Stool',code:'BS541-CH-A',qty:4,pkgs:4}], catalog, decl), readHeader(template))`, context);
  assert.match(declOut.getWorksheet('DO').getCell('C17').value, /^Ghế sofa Stool/, 'DO column C: Vietnamese description');
  assert.match(declOut.getWorksheet('PKL').getCell('C17').value, /^Ghế sofa Stool/, 'PKL column C: Vietnamese description');
  assert.deepEqual([declOut.getWorksheet('DO').getCell('P17').value, declOut.getWorksheet('INV').getCell('E24').value, declOut.getWorksheet('INV').getCell('F24').value], [94016100, 'PCS', 156.4]);
  assert.throws(() => vm.runInContext('readDeclaration(XLSX.read(XLSX.write(XLSX.utils.book_new(),{type:"buffer",bookType:"xls"})))', context), /./);
  // A finished file with an extra notes column in front of DO still reads: columns are found by header.
  const shifted = vm.runInContext('cloneWorkbook(template)', context);
  // ExcelJS spliceColumns corrupts merged cells, so unmerge before inserting the notes column.
  for (const m of [...shifted.getWorksheet('DO').model.merges]) shifted.getWorksheet('DO').unMergeCells(m);
  shifted.getWorksheet('DO').spliceColumns(1, 0, []);
  context.shifted = shifted;
  assert.deepEqual(JSON.parse(vm.runInContext('JSON.stringify(readCatalog(shifted).get("19A814LA065"))', context)), JSON.parse(vm.runInContext('JSON.stringify(catalog.get("19A814LA065"))', context)));
  // INV QTY is written (G = F*D recalculates in Excel) and includes an extra carton's own quantity; DO keeps it on its row.
  const extraOut = vm.runInContext(`fillTemplate(template, [
    {id:'m',group:0,po:'65789',name:'Vanity Base',code:'86P801XC',qty:120,pkgs:30,price:18.55},
    {id:'x',group:0,po:'65789',name:'',code:'',auxiliary:true,parentId:'m',qty:2,pkgs:1}], readHeader(template))`, context);
  const inv = extraOut.getWorksheet('INV'), doWs = extraOut.getWorksheet('DO');
  assert.deepEqual([inv.getCell('D24').value, inv.getCell('G24').value.result, inv.getCell('D25').value.result], [122, 2263.1, 122]);
  assert.deepEqual([doWs.getCell('E17').value, doWs.getCell('E18').value, doWs.getCell('E19').value.result], [120, 2, 122]);
  assert.ok(doWs.getCell('B18').isMerged && doWs.getCell('D18').isMerged && !doWs.getCell('E18').isMerged, 'name/code shared, QTY own');
  // UNIT and HSCODE merge over consecutive equal values within a group; a different value starts a new cell.
  const runOut = vm.runInContext(`fillTemplate(template, [
    {id:'a',group:0,po:'1',name:'A',code:'A',qty:1,pkgs:1,unit:'PCS',hs:94016100},
    {id:'a2',group:0,po:'1',name:'BOX 2/2',code:'',auxiliary:true,parentId:'a',qty:null,pkgs:1,hs:94016100},
    {id:'b',group:0,po:'1',name:'B',code:'B',qty:1,pkgs:1,unit:'PCS',hs:94016100},
    {id:'c',group:0,po:'2',name:'C',code:'C',qty:1,pkgs:1,unit:'PCS',hs:83024290}], readHeader(template))`, context);
  const runDo = runOut.getWorksheet('DO'), merges = runDo.model.merges;
  assert.ok(merges.includes('F17:F20'), 'UNIT PCS over all four rows, box row included');
  assert.ok(merges.includes('P17:P19') && !merges.some(m => /^P20:/.test(m)), 'HSCODE splits where the code changes');
  assert.deepEqual([runDo.getCell('F17').value, runDo.getCell('P17').value, runDo.getCell('P20').value], ['PCS', 94016100, 83024290]);
  assert.ok(runOut.getWorksheet('PKL').model.merges.includes('F17:F20'), 'PKL UNIT merged too');
  assert.ok(runOut.getWorksheet('INV').model.merges.includes('E24:E26') && runOut.getWorksheet('INV').getCell('E24').value === 'PCS', 'INV UNIT merged over its three items');
  // Gross check: KG × cartons of the matched goods vs the declaration's Gross; skipped when part of the declaration is not in this cont.
  assert.equal(vm.runInContext('decl.get("309154371210").gross', context), 2403.5, 'Gross read with VN number format');
  context.d3 = declaration('309000000001', [['94016100', 'Ghế A, Hàng mới 100% AAA-1#&VN', '4', 'PCE', '10'], ['94016100', 'Ghế B, Hàng mới 100% BBB-2#&VN', '2', 'PCE', '10']], '600');
  const grossOf = (kgA, kgB, rowsJs = null) => JSON.parse(vm.runInContext(`(() => { const decls = new Map([readDeclaration(d3)].map(d => [d.soTK, d]));
    return JSON.stringify(grossCheck(catalogRows(${rowsJs ?? `[
      {id:'a',code:'AAA-1',qty:4,pkgs:4,kgCbm:${kgA}},{id:'a2',code:'',auxiliary:true,parentId:'a',qty:null,pkgs:1,kgCbm:${kgA}},
      {id:'b',code:'BBB-2',qty:2,pkgs:2,kgCbm:${kgB}}]`}, new Map(), decls), decls)); })()`, context));
  assert.deepEqual(grossOf(100, 50), [], '4×100 + 1×100 + 2×50 = 600 = Gross');
  assert.deepEqual(grossOf(100, 60).map(g => [g.soTK, g.tool, g.gross]), [['309000000001', 620, 600]], 'lệch → báo');
  assert.deepEqual(grossOf(100, null), [], 'a matched row without KG: nothing to compare');
  assert.deepEqual(grossOf(0, 0, `[{id:'a',code:'AAA-1',qty:4,pkgs:4,kgCbm:999}]`), [], 'BBB-2 of the declaration is not in this cont: skipped');
  // DO Remark: "FROM {factory}" (CBM FAC column) + declaration block, merged over the rows of one declaration; no FAC → no FROM line.
  const remarkOut = vm.runInContext(`fillTemplate(template, catalogRows([
    {id:'a',group:0,po:'1',name:'A',code:'BS541-CH-A',qty:4,pkgs:4,fac:'NHF'},
    {id:'b',group:0,po:'1',name:'B',code:'LC5481-A2',qty:2,pkgs:2,fac:'NHF'},
    {id:'c',group:0,po:'2',name:'C',code:'54P304XA-03-003',qty:100,pkgs:10,fac:''}], new Map(), decl), readHeader(template))`, context);
  const remarkDo = remarkOut.getWorksheet('DO');
  assert.equal(remarkDo.getCell('O17').value, 'FROM NHF\nTK 309154371210 - B11\nDATE: 09/11/2026\nHQTTHUAN / 02PJW02');
  assert.ok(remarkDo.model.merges.includes('O17:O18'), 'one Remark block over both rows of the declaration');
  assert.equal(remarkDo.getCell('O19').value, 'TK 309154371210 - B11\nDATE: 09/11/2026\nHQTTHUAN / 02PJW02');
  assert.ok(remarkDo.getRow(19).height >= 3 * 34 + 12, 'a single-row Remark is tall enough for its 3 lines');
  console.log('PASS: declarations (VN numbers, units, code boundaries, quantity tie-break, fallback, DO/PKL column C); shifted DO columns;');
  console.log('PASS: real template export; three sheet orders; content preservation; reload; non-default outline settings; download wiring.');
}
main().catch(error => { console.error(error.message); process.exitCode = 1; });
