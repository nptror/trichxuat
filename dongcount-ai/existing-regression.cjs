const assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const ExcelJS=require('exceljs'),XLSX=require('xlsx'),JSZip=require('jszip');
const dir=__dirname, html=fs.readFileSync(path.join(dir,'DongCont.html'),'utf8');
const context=vm.createContext({ExcelJS,XLSX,JSZip,Uint8Array,ArrayBuffer,Date,console});
for(const id of ['embedded-template','core'])vm.runInContext(html.match(new RegExp(`<script id="${id}">([\\s\\S]*?)</script>`))[1],context);
vm.runInContext(fs.readFileSync(path.join(dir,'existing.js'),'utf8').split('let existingWorkbook=')[0],context);
(async()=>{
 const wb=new ExcelJS.Workbook(),doSheet=wb.addWorksheet('DO'),inv=wb.addWorksheet('INV');
 doSheet.getCell('D15').value='CODE';doSheet.getCell('E15').value='QTY';doSheet.getCell('D17').value='ITEM-1';doSheet.getCell('E17').value=2;doSheet.getCell('B17').value='Item';doSheet.getCell('O17').value='Existing';doSheet.getCell('F17').value='PCS';doSheet.getCell('A18').value='FINAL TOTAL';
 inv.getCell('C19').value='CODE';inv.getCell('D19').value='QTY';inv.getCell('A24').value='TOTAL';wb.addWorksheet('PKL').getCell('A1').value='keep';
 context.wb=wb;context.declarations=new Map([['123',{info:'TK 123',items:[{soTK:'123',desc:'ITEM-1 product',qty:2,unit:'PCS',hs:940100,price:12,stt:1}]}]]);
 const result=vm.runInContext('existingChanges(wb,declarations)',context);context.result=result;
 vm.runInContext('applyExistingChanges(result)',context);
 assert.equal(doSheet.getCell('O17').value,'Existing');assert.match(doSheet.getCell('O17').note,/TK 123/);
 assert.equal(doSheet.getCell('F17').value,'PCS');assert.match(doSheet.getCell('F17').note,/PCS/);
 assert.equal(doSheet.getCell('C17').value,'ITEM-1 product');assert.equal(inv.getCell('C21').value,'ITEM-1');assert.equal(inv.getCell('D21').value,2);assert.equal(inv.getCell('F21').value,12);assert.equal(wb.getWorksheet('PKL').getCell('A1').value,'keep');
 const folder=process.argv[2];if(folder){
  const names=fs.readdirSync(folder),file=names.find(n=>n.startsWith('DO -')&&n.endsWith('.xlsx'));
  const sample=new ExcelJS.Workbook();await sample.xlsx.readFile(path.join(folder,file));
  const declarations=new Map();for(const name of names.filter(n=>/\.xls$/i.test(n))){context.data=XLSX.read(fs.readFileSync(path.join(folder,name)));const decl=vm.runInContext('readDeclaration(data)',context);declarations.set(decl.soTK,decl);}
  context.sample=sample;context.declarations=declarations;
  const original=sample.getWorksheet('DO').getCell('O17').value;
  const sampleResult=vm.runInContext('existingChanges(sample,declarations)',context);context.result=sampleResult;vm.runInContext('applyExistingChanges(result)',context);
  assert.equal(sample.getWorksheet('DO').getCell('O17').value,original);assert.equal(sample.getWorksheet('INV').getCell('C21').value,'LC 8301-01');assert.equal(sample.getWorksheet('INV').getCell('D23').value,400);
  const saved=await sample.xlsx.writeBuffer(),reload=new ExcelJS.Workbook();await reload.xlsx.load(saved);assert.equal(reload.getWorksheet('PKL').name,'PKL');assert.equal(reload.getWorksheet('INV').getCell('D23').value,400);
  console.log('Sample:',sampleResult.report.length,'rows,',sampleResult.report.filter(r=>r.tk).length,'matched');
 }
 console.log('PASS existing DO/INV declaration merge');
})().catch(e=>{console.error(e);process.exitCode=1});
