// Ghép vào bản sao, không sửa các sheet hoặc ô khác một cách có chủ ý.
function existingChanges(wb, declarations) {
 const changes=new Map(), report=[];
 const collect=(cell,value,tk)=>{
  if(blank(value))return;
  cell=cell.master;
  const key=`${cell.worksheet.name}!${cell.address}`;
  if(!changes.has(key))changes.set(key,{cell,values:[]});
  const values=changes.get(key).values;
  if(!values.some(v=>String(v.value)===String(value)&&v.tk===tk))values.push({value,tk});
 };
 const sheet=(name,codeCol,qtyCol)=>{
  const ws=wb.getWorksheet(name);
  if(!ws)throw new Error(`Không tìm thấy sheet ${name}.`);
  const header=Array.from({length:Math.min(ws.rowCount,40)},(_,i)=>i+1).find(r=>norm(ws.getCell(`${codeCol}${r}`).text).toUpperCase()==='CODE'&&norm(ws.getCell(`${qtyCol}${r}`).text).toUpperCase()==='QTY');
  if(!header)throw new Error(`Không tìm thấy tiêu đề CODE và QTY trên sheet ${name}.`);
  return {ws,start:header+2};
 };
 const d=sheet('DO','D','E'), inv=sheet('INV','C','D');
 const sttHeader=d.ws.getCell('Q15');
 if(!blank(sttHeader.value)&&!/STT/i.test(sttHeader.text))throw new Error('DO!Q15 đã được dùng cho cột khác; không thể điền STT tờ khai an toàn.');
 if(blank(sttHeader.value))sttHeader.value='STT trên tờ khai';
 const source=[];
 for(let r=d.start;r<=d.ws.rowCount;r++){
  const a=norm(d.ws.getCell(`A${r}`).text).toUpperCase();
  if(a==='FINAL TOTAL')break;
  if(a==='TOTAL')continue;
  const codeCell=d.ws.getCell(`D${r}`), name=d.ws.getCell(`B${r}`).text;
  const rawQty=d.ws.getCell(`E${r}`).value,qty=blank(rawQty)?null:Number(rawQty);
  const originalCode=cleanCode(codeCell.text),code=originalCode||codeFromArticle(name,Number.isFinite(qty)?qty:null,declarations);
  if(!code&&!name)continue;
  if(codeCell.master.address!==codeCell.address){
   const parent=source.find(x=>x.row===codeCell.master.row);
   if(parent&&d.ws.getCell(`E${r}`).master.address===d.ws.getCell(`E${r}`).address&&Number.isFinite(qty))parent.qty=(parent.qty??0)+qty;
  }else source.push({row:r,code,originalCode,qty:Number.isFinite(qty)?qty:null,po:d.ws.getCell(`A${r}`).text,name});
 }
 const end=Array.from({length:Math.max(0,inv.ws.rowCount-inv.start+1)},(_,i)=>inv.start+i).find(r=>norm(inv.ws.getCell(`A${r}`).text).toUpperCase()==='TOTAL');
 if(!end)throw new Error('Không tìm thấy dòng TOTAL trên sheet INV.');
 const invHasRows=Array.from({length:end-inv.start},(_,i)=>inv.start+i).some(r=>!blank(inv.ws.getCell(`B${r}`).value)||!blank(inv.ws.getCell(`C${r}`).value));
 if(!invHasRows&&source.length){
  if(source.length>end-inv.start)throw new Error('Sheet INV không đủ dòng trống cho hàng trên DO. Hãy bổ sung dòng trống trước khi nạp file.');
  for(let i=0;i<source.length;i++){
   const row=inv.ws.getRow(inv.start+i),item=source[i];
   if([1,2,3,4].some(c=>!blank(row.getCell(c).value)))throw new Error(`INV dòng ${row.number} đã có dữ liệu; không thể tự tạo dòng hàng.`);
   for(const [col,value] of [[1,item.po],[2,item.name],[3,item.code],[4,item.qty]])row.getCell(col).value=value;
   if(blank(row.getCell(7).value))row.getCell(7).value={formula:`D${row.number}*F${row.number}`};
  }
  wb.calcProperties.fullCalcOnLoad=true;
 }
 const rows=(part,codeCol,qtyCol)=>{
  const out=[];
  for(let r=part.start;r<=part.ws.rowCount;r++){
   const a=norm(part.ws.getCell(`A${r}`).text).toUpperCase();
   if(a==='FINAL TOTAL'||(part===inv&&a==='TOTAL'))break;
   if(a==='TOTAL')continue;
   const codeCell=part.ws.getCell(`${codeCol}${r}`), code=part===d?(source.find(x=>x.row===r)?.code||''):cleanCode(codeCell.text);
   if(codeCell.master.address!==codeCell.address)continue;
   if(part===d&&!source.some(x=>x.row===r))continue;
   if(part===inv&&!code&&!norm(part.ws.getCell(`B${r}`).text))continue;
   const rawQty=part.ws.getCell(`${qtyCol}${r}`).value;
   const qty=part===d?(source.find(x=>x.row===r)?.qty??null):(blank(rawQty)?null:Number(rawQty));
   const match=declarationFor(code,Number.isFinite(qty)?qty:null,declarations);
   out.push({r,code,match});
  }
  return out;
 };
 const doRows=rows(d,'D','E'),invRows=rows(inv,'C','D');
 for(const item of doRows){
  const {r,code,match}=item;
  report.push({sheet:'DO',row:r,code,tk:match?.soTK||''});
  if(!match)continue;
  const w=d.ws, info=declarations.get(match.soTK).info;
  if(!source.find(x=>x.row===r)?.originalCode)collect(w.getCell(`D${r}`),code,match.soTK);
  for(const [col,value] of [['C',match.desc],['F',match.unit],['P',match.hs],['Q',match.stt],['O',info]])collect(w.getCell(`${col}${r}`),value,match.soTK);
 }
 for(const item of invRows){
  const {r,code,match}=item;
  report.push({sheet:'INV',row:r,code,tk:match?.soTK||''});
  if(!match)continue;
  for(const [col,value] of [['E',match.unit],['F',match.price]])collect(inv.ws.getCell(`${col}${r}`),value,match.soTK);
 }
 for(const [part,items,qtyCol] of [[d,doRows,'E'],[inv,invRows,'D']]){
  const sums=new Map();
  for(const item of items)if(item.match){
   const rawQty=part.ws.getCell(`${qtyCol}${item.r}`).value;
   const qty=part===d?source.find(x=>x.row===item.r)?.qty:(blank(rawQty)?null:Number(rawQty));
   if(Number.isFinite(qty))sums.set(item.match,(sums.get(item.match)||0)+qty);
  }
  for(const item of items)if(item.match&&Number.isFinite(item.match.qty)&&sums.has(item.match)&&Math.abs(sums.get(item.match)-item.match.qty)>1e-9)
   collect(part.ws.getCell(`${qtyCol}${item.r}`),`Số lượng tờ khai: ${item.match.qty}; tổng QTY ghép: ${sums.get(item.match)}`,item.match.soTK);
 }
 return {changes:[...changes.values()],report};
}
function applyExistingChanges(result) {
 for(const {cell,values} of result.changes){
  const unique=[...new Set(values.map(v=>String(v.value)))];
  if(blank(cell.value)&&unique.length===1){cell.value=values[0].value;continue;}
  const oldNote=typeof cell.note==='string'?cell.note:(cell.note?.texts||[]).map(t=>t.text).join('');
  const detail=values.map(v=>`TK ${v.tk}: ${v.value}`).join('\n');
  cell.note=[oldNote,`Dữ liệu tờ khai đề xuất:\n${detail}`].filter(Boolean).join('\n\n');
  cell.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FFFFD966'}};
 }
}
let existingWorkbook=null, existingFileName='', existingMode=false, existingToken=0;
function refreshExisting(){
 if(!existingMode)return;
 const button=$('existingExport'), details=$('existingDetails');
 button.disabled=true;details.replaceChildren();
 if(!existingWorkbook||!state.declarations.size){$('existingSummary').textContent='Chọn file DO/INV và nạp tờ khai.';return;}
 try{
  const wb=cloneWorkbook(existingWorkbook), result=existingChanges(wb,state.declarations);
  const matched=result.report.filter(r=>r.tk).length, conflicts=result.changes.filter(c=>!blank(c.cell.value)||new Set(c.values.map(v=>String(v.value))).size>1).length;
  $('existingSummary').textContent=`${matched}/${result.report.length} dòng có mã được ghép · ${conflicts} ô sẽ được tô vàng và ghi chú · các dòng chưa ghép được giữ nguyên.`;
  details.innerHTML='<table><thead><tr><th>Sheet</th><th>Dòng</th><th>CODE</th><th>Tờ khai</th></tr></thead><tbody>'+result.report.map(r=>`<tr><td>${escapeHTML(r.sheet)}</td><td>${r.row}</td><td>${escapeHTML(r.code)}</td><td>${escapeHTML(r.tk||'Chưa tìm thấy')}</td></tr>`).join('')+'</tbody></table>';
  button.disabled=false;showMessage('existingError','');
 }catch(error){showMessage('existingError',error.message);$('existingSummary').textContent='Không thể ghép file này.';}
}
async function loadExisting(file){
 if(!file)return;
 const token=++existingToken;existingWorkbook=null;existingFileName='';$('existingName').textContent='Đang đọc file…';showMessage('existingError','');refreshExisting();
 try{
  if(!/\.xlsx$/i.test(file.name))throw new Error('Chọn file Excel .xlsx.');
  const wb=new ExcelJS.Workbook();await wb.xlsx.load(await file.arrayBuffer());
  if(token!==existingToken)return;
  if(!wb.getWorksheet('DO')||!wb.getWorksheet('INV'))throw new Error('File phải có sheet DO và INV.');
  existingWorkbook=wb;existingFileName=file.name;$('existingName').textContent=file.name;refreshExisting();
 }catch(error){if(token!==existingToken)return;$('existingName').textContent='';showMessage('existingError',`Không đọc được file: ${error.message}`);}
}
function selectExistingMode(on){
 existingMode=on;$('flowCbm').setAttribute('aria-pressed',!on);$('flowExisting').setAttribute('aria-pressed',on);
 for(const id of ['cbmSlot','cbmPanel','formatBar','mapPanel','formatStatus','status','clearAll'])$(id).style.display=on?'none':'';
 $('existingSlot').hidden=!on;$('existingPanel').hidden=!on;
 if(on)refreshExisting();
}
$('flowCbm').addEventListener('click',()=>selectExistingMode(false));
$('flowExisting').addEventListener('click',()=>selectExistingMode(true));
$('existingFile').addEventListener('change',e=>{loadExisting(e.target.files[0]);e.target.value='';});
window.addEventListener('drop',async e=>{
 if(!existingMode||!e.dataTransfer?.files.length)return;
 e.preventDefault();e.stopImmediatePropagation();endDrag();
 const files=[...e.dataTransfer.files],zone=e.target.closest?.('.zone')?.id;
 if(zone==='catalogZone')return loadCatalog(files);
 if(zone==='existingZone')return loadExisting(files[0]);
 const docs=[],workbooks=[];for(const file of files)(await isDeclaration(file)?docs:workbooks).push(file);
 if(docs.length)await loadCatalog(docs);if(workbooks.length)await loadExisting(workbooks[0]);
},true);
$('existingExport').addEventListener('click',async()=>{
 if(!existingWorkbook||!state.declarations.size)return;
 $('existingExport').disabled=true;showMessage('existingError','');let failure='';
 try{
  const wb=cloneWorkbook(existingWorkbook),result=existingChanges(wb,state.declarations);applyExistingChanges(result);
  const buffer=await writeExcelCompatibleBuffer(wb),url=URL.createObjectURL(new Blob([buffer],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));
  const link=document.createElement('a');link.href=url;link.download=existingFileName.replace(/\.xlsx$/i,'')+' - ghep to khai.xlsx';document.body.append(link);link.click();link.remove();setTimeout(()=>URL.revokeObjectURL(url),15000);
  toast('Đã tạo bản sao DO/INV.');
 }catch(error){failure=`Không thể xuất Excel: ${error.message}`;}finally{refreshExisting();if(failure)showMessage('existingError',failure);}
});
