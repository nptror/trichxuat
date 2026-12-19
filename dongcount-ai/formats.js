'use strict';

// Header text is hashed locally. Only known column vocabulary and type codes go to Groq.
const headerWords = new Set((
  'PO P O SO ORDER PURCHASE CUSTOMER NUMBER NO ITEM ARTICLE PRODUCT NAME DESCRIPTION MODEL CODE PART SKU PN REF REFERENCE STYLE ID MATERIAL '+
  'QTY QUANTITY PCS PIECES PIECE SET SETS UNIT UNITS PACK PACKAGE PACKAGES PKG PKGS BOX BOXES CARTON CARTONS CTN CTNS CART COUNT OF TOTAL '+
  'L W H D LENGTH WIDTH HEIGHT DEPTH SIZE DIMENSION DIMENSIONS MM CM INCH KG KGS GW G WT WEIGHT GROSS PER FACTORY FAC SUPPLIER VENDOR '+
  'MÃ HÀNG TÊN SẢN PHẨM MÔ TẢ LƯỢNG SỐ CÁI BỘ KIỆN THÙNG DÀI RỘNG CAO KÍCH THƯỚC TRỌNG NHÀ MÁY ĐƠN ĐÓNG GÓI TỔNG'
).split(' '));

function headerLabel(cell) {
  if(!cell || (cell.isMerged && cell.master.address!==cell.address))return '';
  return norm(cell.text).toUpperCase().replace(/['’]/g,'');
}

function safeWords(label) {
  return (label.match(/\p{L}+/gu)||[]).filter(word=>headerWords.has(word)).join(' ').slice(0,70);
}

function guessHeader(ws) {
  let best=1,score=0;
  for(let r=1;r<=Math.min(60,ws.rowCount);r++){
    let points=0;
    ws.findRow(r)?.eachCell(cell=>{
      const label=headerLabel(cell);
      if(label && !/\d/.test(label))points+=safeWords(label)?4:1;
    });
    if(points>score){best=r;score=points;}
  }
  return best;
}

function valueTypeHint(cell) {
  const value=norm(cellValue(cell,true));
  if(!value)return 'E';
  if(/^\d{5,6}$/.test(value))return 'P';
  if(/^[+-]?[\d.,]+$/.test(value))return 'N';
  return /^(?=.*\d)[A-Z0-9-]+$/i.test(value)?'C':'T';
}

function columnHints(ws,row) {
  const columns=[];
  for(let c=1;c<=Math.min(ws.columnCount,80);c++){
    const label=safeWords(headerLabel(ws.findRow(row)?.findCell(c)));
    let types='';
    for(let r=row+1;r<=Math.min(row+6,ws.rowCount);r++){
      types+=valueTypeHint(ws.findRow(r)?.findCell(c));
    }
    if(label || /[^E]/.test(types))columns.push({column:colName(c),label,types});
  }
  return columns;
}

async function headerId(ws,row) {
  const cells=[];
  ws.findRow(row)?.eachCell(cell=>{
    const text=headerLabel(cell);
    if(text)cells.push([cell.col,text]);
  });
  if(cells.length<3)return null;
  const hash=await crypto.subtle.digest('SHA-256',new TextEncoder().encode(JSON.stringify(cells)));
  return Array.from(new Uint8Array(hash),n=>n.toString(16).padStart(2,'0')).join('');
}

const team={device:false,token:'',ai:false};
let formatRevision=0;
let activeFormat=null;
let requestController=null;

function formatMessage(text) {
  $('formatStatus').textContent=text;
  $('formatStatus').hidden=!text;
}

function resetFormats() {
  $('containerField').hidden=true;
  formatRevision++;
  requestController?.abort();
  activeFormat=null;
  $('mapPanel').open=false;
  $('formatName').value='';
  $('forgetFormat').hidden=true;
  $('saveFormat').disabled=$('shareFormat').disabled=true;
  formatMessage('');
}

async function formatApi(path,method='GET',data,token=team.token) {
  const controller=new AbortController();
  if(path!=='status')requestController=controller;
  const timer=setTimeout(()=>controller.abort(),path==='suggest'?20000:5000);
  try {
    const response=await fetch('/api/'+path,{
      method,signal:controller.signal,cache:'no-store',redirect:'error',
      headers:{...(token?{Authorization:'Bearer '+token}:{}),'X-CBM':'1','Content-Type':'application/json'},
      body:data?JSON.stringify(data):undefined
    });
    if(!response.headers.get('Content-Type')?.includes('application/json'))throw new Error('Trang này chưa kết nối Worker.');
    const result=await response.json();
    if(!response.ok)throw new Error(result.error||'Lỗi kho format.');
    return result;
  } catch(error) {
    if(error.name==='AbortError'||error instanceof TypeError)throw new Error('Không kết nối được kho chung.');
    throw error;
  } finally {
    clearTimeout(timer);
    if(requestController===controller)requestController=null;
  }
}

function cacheKey(id,shared) {
  return 'dongcont-ai.v1.'+(shared?'team.':'local.')+id;
}

function cachedFormat(id,shared) {
  try {
    const saved=JSON.parse(localStorage.getItem(cacheKey(id,shared)));
    return saved?.id===id && saved.map ? saved : null;
  } catch {return null;}
}

function cacheFormat(id,record,shared) {
  try {
    if(record)localStorage.setItem(cacheKey(id,shared),JSON.stringify(record));
    else localStorage.removeItem(cacheKey(id,shared));
    return true;
  } catch {return false;}
}

function displayRecord(record,shared) {
  activeFormat.record=record;
  activeFormat.shared=shared;
  $('formatName').value=record?.name||'';
  $('forgetFormat').hidden=!record;
  $('forgetFormat').textContent=shared&&connected()?'Xóa khỏi kho chung':'Xóa trên máy';
}

function enableSave() {
  const ready=activeFormat?.id && state.parsed?.rows.length && state.parsed.conts.length===1 &&
    activeFormat.applied===JSON.stringify(readMap());
  $('saveFormat').disabled=!ready;
  $('shareFormat').disabled=!ready||!connected()||!activeFormat.teamChecked;
  $('saveHint').textContent=ready
    ? 'Lưu tên format và vị trí cột để dùng lại khi tiêu đề trùng khớp.'
    : 'Đọc lại và kiểm tra bảng xem trước để bật nút lưu. Mỗi cấu trúc tiêu đề dùng một format.';
}

function applyMapping(map) {
  reparseCbm(undefined,0,map);
  if(state.parsed){
    activeFormat.applied=JSON.stringify(readMap());
    enableSave();
  }
  return !!state.parsed;
}

// One booking can cover several containers. Let the user choose the column pair.
async function detectFormat(wb,selectedRow,forceAI=false) {
  resetFormats();
  const revision=formatRevision;
  await deviceReady;
  if(revision!==formatRevision)return;
  const ws=cbmSheets(wb)[0];
  if(!ws)throw new Error('File CBM không có sheet.');
  let native,reason;
  try {native=parseCbm(wb);} catch(error){reason=error.message;}
  if(native?.conts.length>1 && !selectedRow){
    useNativeFormat(native);
    return;
  }
  const row=selectedRow||native?.map.row||guessHeader(ws);
  if(!Number.isInteger(row)||row<1||row>ws.rowCount)throw new Error('Dòng tiêu đề nằm ngoài bảng.');
  let id=null;
  if(crypto.subtle)id=await headerId(ws,row);
  if(revision!==formatRevision)return;
  activeFormat={id,row,record:null,teamChecked:false};
  let record=id && cachedFormat(id,false);
  let warning='';
  if(connected() && id){
    formatMessage('Đang tra kho format…');
    try {
      const result=await formatApi('formats/'+id);
      if(revision!==formatRevision)return;
      activeFormat.teamChecked=true;
      activeFormat.version=result.format?.version;
      cacheFormat(id,result.format,true);
      record=result.format||record;
    } catch(error) {
      if(revision!==formatRevision)return;
      warning=error.message+' ';
    }
  }
  if(id && !record && !activeFormat.teamChecked)record=cachedFormat(id,true);
  displayRecord(record,!!record?.version);
  if(record && !forceAI){
    if(applyMapping({...record.map,row})){
      formatMessage(warning+'Đã dùng format '+record.name+(record.version?' (nhóm).':' (trên máy).'));
      return;
    }
    warning+='Format đã lưu không đọc được bảng này. ';
  }
  if(native && !selectedRow && !forceAI){
    useNativeFormat(native);
    activeFormat.applied=JSON.stringify(readMap());
    enableSave();
    formatMessage(warning+'Đã nhận diện trên máy. Bạn có thể kiểm tra và lưu cách chọn cột.');
    return;
  }
  $('mapPanel').hidden=false;
  $('mapPanel').open=true;
  renderMap(native?.map.row===row?native.map:{row});
  if(!native)showMessage('cbmError',reason);
  if(team.ai && !warning && (forceAI||!selectedRow)){
    formatMessage('Groq đang tìm cột phù hợp…');
    try {
      const {map}=await formatApi('suggest','POST',{columns:columnHints(ws,row)});
      if(revision!==formatRevision)return;
      renderMap({...map,row});
      formatMessage('Groq đã gợi ý các cột. Kiểm tra rồi bấm “Đọc lại theo cột đã chọn” trước khi lưu.');
      showMessage('cbmError','');
      return;
    } catch(error) {
      if(revision!==formatRevision)return;
      warning=error.message+' ';
    }
  }
  formatMessage(warning+'Chọn các cột cho dòng '+row+' rồi đọc lại.');
}

async function saveFormat(shared) {
  const current=activeFormat;
  const name=norm($('formatName').value);
  if(!name){$('formatName').focus();formatMessage('Nhập tên để ghi nhớ format.');return;}
  if(!current?.id || current.applied!==JSON.stringify(readMap()))return;
  const {row,...map}=readMap();
  const id=current.id;
  let record={id,name,map};
  const existing=shared?current.version:cachedFormat(id,false);
  if(existing && !confirm(shared?'Cập nhật format cho cả nhóm?':'Cập nhật format trên máy này?'))return;
  $('saveFormat').disabled=$('shareFormat').disabled=true;
  try {
    if(shared){
      const result=await formatApi('formats/'+id,'PUT',{name,map,version:current.version});
      record=result.format;
      current.version=record.version;
    }
    if(current!==activeFormat)return;
    const stored=cacheFormat(id,record,shared);
    if(!stored&&!shared)throw new Error('Trình duyệt đang chặn lưu format.');
    displayRecord(record,shared);
    formatMessage(shared?'Đã lưu vào D1.'+(stored?'':' Chưa lưu được bộ nhớ trên máy.'):'Đã lưu trên máy. Khi kết nối, format chung được ưu tiên.');
  } catch(error){if(current===activeFormat)formatMessage(error.message);}
  finally {if(current===activeFormat)enableSave();}
}

$('forgetFormat').onclick=async()=>{
  const current=activeFormat;
  if(!current?.record)return;
  const remote=current.shared && connected();
  if(!confirm(remote?'Xóa format này cho cả nhóm?':'Xóa bản lưu trên máy này?'))return;
  try {
    if(remote)await formatApi('formats/'+current.id,'DELETE',{version:current.record.version});
    if(current!==activeFormat)return;
    if(!cacheFormat(current.id,null,current.shared))throw new Error('Trình duyệt chặn xóa bản lưu.');
    if(remote)current.version=null;
    displayRecord(null,false);
    formatMessage('Đã xóa format.');
  } catch(error){if(current===activeFormat)formatMessage(error.message);}
};

async function retryFormat(forceAI,selectedRow) {
  if(!state.cbmWb||state.exporting)return;
  state.parsed=null;
  renderPreview();
  updateReady();
  try {await detectFormat(state.cbmWb,selectedRow,forceAI);}
  catch(error){formatMessage(error.message);}
}

function connected(){
  return team.device||!!team.token;
}
function showConnection(){
  $('teamLabel').hidden=connected();
  $('connectTeam').textContent=connected()?'Ngắt kết nối':'Kết nối';
  $('shareFormat').hidden=!connected();
  $('shareFormat').textContent='Lưu lên D1';
  $('askGroq').hidden=!team.ai;
  $('teamStatus').textContent=connected()?(team.ai?'Đã kết nối D1 và Groq.':'Đã kết nối D1.'):'Đang dùng format trên máy này.';
}
async function restoreDevice(){
  if(location.protocol==='file:'){
    $('connectTeam').hidden=$('teamLabel').hidden=true;
    return;
  }
  $('teamLabel').hidden=$('connectTeam').hidden=true;
  try{
    const status=await formatApi('status');
    team.device=true;
    team.ai=status.ai;
  }catch{team.device=false;}
  $('connectTeam').hidden=false;
  showConnection();
}
const deviceReady=restoreDevice();
$('connectTeam').onclick=async()=>{
  const button=$('connectTeam');
  const token=$('teamToken').value.trim();
  if(!connected()&&!token){$('teamToken').focus();return;}
  button.disabled=true;
  try {
    if(connected()){
      if(team.device){
        if(!confirm('Ngắt kết nối sẽ yêu cầu kích hoạt lại trình duyệt. Tiếp tục?'))return;
        await formatApi('logout','POST',{});
      }
      team.device=false;
      team.token='';
      team.ai=false;
    } else {
      const status=await formatApi('status','GET',undefined,token);
      team.token=token;
      team.ai=status.ai;
      $('teamToken').value='';
    }
    showConnection();
    await retryFormat(false);
  } catch(error){$('teamStatus').textContent=error.message;}
  finally {button.disabled=false;}
};
$('teamToken').addEventListener('keydown',event=>{if(event.key==='Enter')$('connectTeam').click();});
$('saveFormat').onclick=()=>saveFormat(false);
$('shareFormat').onclick=()=>saveFormat(true);
$('lookupFormat').onclick=()=>retryFormat(false,Number($('mapRow').value));
$('askGroq').onclick=()=>retryFormat(true,Number($('mapRow').value));
$('mapForm').addEventListener('input',()=>{
  formatRevision++;
  requestController?.abort();
  $('saveFormat').disabled=$('shareFormat').disabled=true;
});
$('mapRow').addEventListener('change',()=>{
  activeFormat=null;
  $('forgetFormat').hidden=true;
  $('formatName').value='';
  renderMap();
});
$('mapForm').addEventListener('submit',async event=>{
  event.preventDefault();
  if(!state.cbmWb||state.exporting)return;
  const map=readMap();
  const revision=++formatRevision;
  if(!activeFormat || activeFormat.row!==map.row){
    const ws=cbmSheets(state.cbmWb)[0];
    const id=crypto.subtle?await headerId(ws,map.row):null;
    if(revision!==formatRevision)return;
    activeFormat={id,row:map.row};
    if(connected() && id){
      try {
        const {format}=await formatApi('formats/'+id);
        if(revision!==formatRevision)return;
        activeFormat.teamChecked=true;
        activeFormat.version=format?.version;
      } catch {if(revision!==formatRevision)return;}
    }
  }
  if(applyMapping(map)){
    formatMessage(activeFormat.id?'Đã đọc lại. Kiểm tra kết quả trước khi lưu.':'Đã đọc lại. Cần ít nhất 3 tiêu đề và kết nối HTTPS hoặc localhost để ghi nhớ.');
  }
});
