(function(g){
'use strict';
const NS='urn:schemas-microsoft-com:office:spreadsheet';
const H=g.NursingText.headerKey, N=g.NursingText.normalizeText, num=g.NursingText.numberValue;
const aliases={
 patient:['نامبیمار','ناميبمار','نام یبمار','نامبيمار','بیمار','بيمار'],
 visit:['شمارهمراجعه','شمارهویزیت','شمارهپرونده'],
 department:['بخش','بخشواحد','نامبخش'],
 title:['عنوانعملکرد','شرحعملکرد','عملکرد'],
 receipt:['قبضدرمانگاه','شمارهقبض'],
 personnel:['پرسنل','نامپرسنل','پرستار'],
 quantity:['مقداردقیقه','مقدار','تعداددقیقه','تعداد'],
 group:['گروهعملکرد','گروهعملیاتی'],
 shift:['شیفت','نوعشیفت'],
 row:['ردیف','شمارہردیف','شمارهردیف']
};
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
 const findHeader=(row,key)=>row.findIndex(v=>aliases[key].some(a=>H(v).includes(H(a))));
 const hasHeader=['quantity','group','title','patient','personnel'].some(k=>findHeader(first,k)>=0);
 let map={},start=0;
 if(hasHeader){for(const k of Object.keys(aliases)){const i=findHeader(first,k);if(i>=0)map[k]=i;}start=1;}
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
  const q=get(r,'quantity'), shift=map.shift===undefined?'صبح':(get(r,'shift')||'صبح');
  if(!group&&!q)continue;
  out.push({patientName:get(r,'patient'),visitNumber:get(r,'visit'),department:get(r,'department'),performanceTitle:title,receiptNumber:get(r,'receipt'),personnelName:get(r,'personnel'),quantity:num(q),performanceGroup:group,shift,sourceFormat:format,sourceRow:get(r,'row')||String(i+1),hasShiftColumn:map.shift!==undefined,rawRow:i+1});
 }
 return {format,root:root.localName,namespace:root.namespaceURI||'',totalRows:rawRows.length,dataRows:out.length,records:out,columns:map};
}
g.NursingImport={parseXml};
})(window);
