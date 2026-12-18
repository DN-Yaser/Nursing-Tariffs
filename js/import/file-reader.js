(function(g){'use strict';
/* خواندن متن فایل با تشخیص کدگذاری: BOM، اعلان encoding در XML، UTF-8 و در نهایت windows-1256 (خروجی‌های قدیمی فارسی) */
function decodeBuffer(buf){
 const u8=new Uint8Array(buf);
 const dec=(label,fatal)=>new TextDecoder(label,{fatal}).decode(u8);
 let text;
 if(u8[0]===0xEF&&u8[1]===0xBB&&u8[2]===0xBF)text=dec('utf-8',false);
 else if(u8[0]===0xFF&&u8[1]===0xFE)text=dec('utf-16le',false);
 else if(u8[0]===0xFE&&u8[1]===0xFF)text=dec('utf-16be',false);
 else{
  const head=new TextDecoder('latin1').decode(u8.subarray(0,300));
  const m=head.match(/<\?xml[^>]*encoding\s*=\s*["']([\w.-]+)["']/i)||head.match(/<meta[^>]*charset\s*=\s*["']?([\w.-]+)/i);
  const declared=m?m[1].toLowerCase():'';
  try{text=dec('utf-8',true);}
  catch(e){
   const label=declared&&!/^utf-?8$/.test(declared)?declared:'windows-1256';
   try{text=dec(label,false);}catch(e2){text=dec('windows-1256',false);}
  }
 }
 return text.charCodeAt(0)===0xFEFF?text.slice(1):text;
}
g.NursingFileReader={decodeBuffer,async readText(file){return decodeBuffer(await file.arrayBuffer());},async readBuffer(file){return file.arrayBuffer();}};
})(window);
