(function(g){'use strict';
const T=g.NursingText;
const ER_WORDS=['اورژانس','اورژانش','زایشگاه','زایمان','تریاژ'];   // واحدهایی که شمارش «بیمار تریاژ شده» دارند
const ER_EXCLUDE=['اتاق عمل','بستری'];                              // واحدهای مشابه‌نام که نباید استنتاج شوند
function isTriageDepartment(dept){
 const d=T.normalizeText(dept);
 return ER_WORDS.some(w=>d.includes(w))&&!ER_EXCLUDE.some(w=>d.includes(w));
}
function isDialysisDepartment(dept){return T.normalizeText(dept).includes('دیالیز');}
/*
 تعیین «گروه عملکرد» یک ردیف. خروجی: {group, method, inferred}
  1) ستون گروه عملکرد (در صورت پر بودن) همیشه اولویت دارد؛
  2) در غیر این صورت عنوان عملکرد؛ مورد خاص: عنوان «هوشبر» در بخش دیالیز همان گروه «قطع/وصل همودیالیز» است
     (در خروجی‌های دارای ستون گروه، این ردیف‌ها دقیقاً با همین گروه ثبت شده‌اند)؛
  3) اگر فایل اصلاً ستون گروه ندارد و عنوان هم خالی است، ردیف با مقدار ۱ در واحدهای اورژانس/زایشگاه
     «تعداد بیمار تریاژ شده» فرض می‌شود (قابل خاموش شدن با inferMissingGroup:false).
 در سایر حالت‌ها گروه خالی می‌ماند تا به‌عنوان مورد قابل بررسی گزارش شود.
*/
function resolveGroup(rec,opts={}){
 const rawGroup=String(rec.rawGroup??'').trim(),title=String(rec.title??'').trim(),dept=rec.department||'';
 if(rawGroup)return {group:rawGroup,method:'group-column',inferred:false};
 if(title){
  if(T.normalizeText(title)===T.normalizeText('هوشبر')&&isDialysisDepartment(dept))
   return {group:g.NursingData.GROUP_NAMES.dialysis,method:'title+dialysis-dept',inferred:true};
  return {group:title,method:'title',inferred:false};
 }
 if(opts.inferMissingGroup!==false&&rec.hasGroupColumn===false&&rec.quantity===1&&isTriageDepartment(dept))
  return {group:g.NursingData.GROUP_NAMES.triageCount,method:'inferred-triage-count',inferred:true};
 return {group:'',method:'none',inferred:false};
}
function normalizeRecord(r){
 const care=g.NursingAliases.canonicalizeCareGroup(r.performanceGroup);
 return {...r,performanceGroup:g.NursingAliases.canonicalizePerformance(r.performanceGroup),careGroup:care,shift:r.shift||'صبح'};
}
g.NursingDataNormalizer={normalizeRecord,resolveGroup,isTriageDepartment,isDialysisDepartment};
})(window);
