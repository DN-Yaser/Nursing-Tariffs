(function(g){
'use strict';
const NS='urn:schemas-microsoft-com:office:spreadsheet';
const H=g.NursingText.headerKey, N=g.NursingText.normalizeText, num=g.NursingText.numberValue;
const aliases={
 group:['گروهعملکرد','گروهعملیاتی'],
 title:['عنوانعملکرد','شرحعملکرد'],
 quantity:['مقداردقیقه','تعداددقیقه','مقدار','تعداد'],
 shift:['شیفت','نوعشیفت'],
 department:['بخش','بخشواحد','نامبخش'],
 receipt:['قبضدرمانگاه','شمارهقبض'],
 visit:['شمارهمراجعه','شمارهویزیت','شمارهپرونده'],
 personnel:['پرسنل','نامپرسنل','پرستار'],
 patient:['نامبیمار','ناميبمار','نامیبمار','بیمار'],
 row:['ردیف','شمارہردیف','شمارهردیف']
};
// عبارت‌های عمومی که فقط در صورت نبود عنوان دقیق‌تر پذیرفته می‌شوند (جلوگیری از اشتباه گرفتن «گروه عملکرد» با «عنوان عملکرد»)
const weakAliases={title:['عملکرد']};
// نگاشت عنوان ستون‌ها: ابتدا تطبیق کامل، سپس شمول؛ هر ستون فقط یک بار و به ترتیب اولویت اختصاص می‌یابد
function mapHeaders(headerRow){
 const keys=headerRow.map(v=>H(v));const used=new Set(),map={};
 const tryAssign=(k,pred)=>{const i=keys.findIndex((v,ix)=>v&&!used.has(ix)&&pred(v));if(i>=0){map[k]=i;used.add(i);return true;}return false;};
 for(const k of Object.keys(aliases)){
  const al=aliases[k].map(a=>H(a));
  if(!tryAssign(k,v=>al.includes(v)))tryAssign(k,v=>al.some(a=>v.includes(a)));
 }
 for(const k of Object.keys(weakAliases)){if(map[k]===undefined){const al=weakAliases[k].map(a=>H(a));tryAssign(k,v=>al.includes(v));}}
 return map;
}
function parseXml(xmlText, fileName='XML'){
 const doc=new DOMParser().parseFromString(xmlText,'application/xml');
 if(doc.getElementsByTagName('parsererror').length) throw new Error('ساختار XML نامعتبر است');
 const root=doc.documentElement;if(!root)throw new Error('ریشه XML یافت نشد');
 const isSpreadsheet=g.NursingFormatDetector.detect(root.localName,root.namespaceURI)==='SpreadsheetML';
 let rawRows=[],rawTags=[],format='';
 if(isSpreadsheet){
  format='SpreadsheetML';
  const tables=Array.from(doc.getElementsByTagNameNS(NS,'Table'));
  for(const table of tables){for(const row of Array.from(table.getElementsByTagNameNS(NS,'Row'))){
   const cells=[];let cursor=0;
   for(const cell of Array.from(row.children).filter(x=>x.namespaceURI===NS&&x.localName==='Cell')){
    const ix=cell.getAttributeNS(NS,'Index')||cell.getAttribute('ss:Index');
    if(ix)cursor=Math.max(0,Number(ix)-1);
    const data=Array.from(cell.children).find(x=>x.namespaceURI===NS&&x.localName==='Data');
    cells[cursor]=data?(data.textContent||'').trim():'';rawTags[rawRows.length]??=[];rawTags[rawRows.length][cursor]=cell.localName;cursor++;
   }rawRows.push(cells);
  }}
 }else{
  format=root.localName==='DocumentElement'?'DocumentElement/Export':root.localName;
  let records=Array.from(root.children).filter(x=>x.localName==='Export');
  if(!records.length)records=Array.from(root.children).filter(x=>Array.from(x.children).length>0);
  for(const rec of records){const vals=[],tags=[];for(const child of Array.from(rec.children)){const m=child.localName.match(/^col_(\d+)$/i);const i=m?Number(m[1]):vals.length;vals[i]=(child.textContent||'').trim();tags[i]=child.localName;}rawRows.push(vals);rawTags.push(tags);}
 }
 if(!rawRows.length)throw new Error('هیچ ردیفی در XML پیدا نشد');
 const first=rawRows[0]||[];
 let map={},start=0;
 const headerMap=mapHeaders(first);
 const hasHeader=headerMap.quantity!==undefined&&(headerMap.group!==undefined||headerMap.title!==undefined);
 if(hasHeader){map=headerMap;start=1;}
 else {
  const tags=rawTags[0]||[];
  const semantic={};
  for(const key of Object.keys(aliases)){const i=tags.findIndex(tag=>aliases[key].some(a=>H(tag).includes(H(a))));if(i>=0)semantic[key]=i;}
  if(semantic.quantity!==undefined&&(semantic.group!==undefined||semantic.title!==undefined))map=semantic;
  else {
   const max=Math.max(...rawRows.slice(0,Math.min(20,rawRows.length)).map(r=>r.length));
   map={patient:0,visit:1,department:2,title:3,receipt:4,personnel:5,quantity:6};
   if(max>=8)map.group=7;if(max>=9)map.shift=8;
  }
 }
 if(map.quantity===undefined|| (map.group===undefined&&map.title===undefined))throw new Error('ستون مقدار و عنوان/گروه عملکرد شناسایی نشد');
 const get=(r,k)=>map[k]===undefined?'':String(r[map[k]]??'').trim();
 const out=[];
 for(let i=start;i<rawRows.length;i++){
  const r=rawRows[i]||[];
  if(!r.some(v=>String(v??'').trim()))continue;
  const title=get(r,'title'), rawGroup=get(r,'group'), group=rawGroup||title;
  const q=get(r,'quantity'), rawShift=map.shift===undefined?'':get(r,'shift'), shift=rawShift||'صبح';
  if(!group&&!q)continue;
  out.push({patientName:get(r,'patient'),visitNumber:get(r,'visit'),department:get(r,'department'),performanceTitle:title,receiptNumber:get(r,'receipt'),personnelName:get(r,'personnel'),quantity:num(q),
   performanceGroup:group,rawGroup,title,hasGroupColumn:map.group!==undefined,hasPersonnelColumn:map.personnel!==undefined,
   shift,hasShiftColumn:map.shift!==undefined,shiftDefaulted:!rawShift,
   sourceFormat:format,sourceRow:get(r,'row')||String(i+1),rawRow:i+1});
 }
 return {format,root:root.localName,namespace:root.namespaceURI||'',totalRows:rawRows.length,dataRows:out.length,records:out,columns:map};
}
g.NursingImport={parseXml};
})(window);
