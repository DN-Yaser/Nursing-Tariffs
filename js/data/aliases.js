(function(g){'use strict';
const t=g.NursingText.normalizeText;
function clean(value){return t(value).replace(/[،,؛;:：._\-–—]+/g,' ').replace(/\s+/g,' ').trim();}
// «بیمار سطح N» / «گروه مراقبتی N» (N=1..6) => «گروه مراقبتی N»
function canonicalizeCareGroup(value){
 const m=clean(value).match(/^(?:گروه\s*مراقبت(?:ی)?|بیمار\s*سطح|سطح\s*مراقبت(?:ی)?)\s*([0-9]+)$/);
 if(!m)return null;const n=Number(m[1]);return n>=1&&n<=6?`گروه مراقبتی ${n}`:null;
}
// «تریاژ سطح N» (N=1..4) => «تریاژ سطح N» (هرگز به گروه مراقبتی تبدیل نمی‌شود)
function canonicalizeTriageLevel(value){
 const m=clean(value).match(/^(?:تریاژ\s*سطح|سطح\s*تریاژ|تریاژ)\s*([0-9]+)$/);
 if(!m)return null;const n=Number(m[1]);return n>=1&&n<=4?`تریاژ سطح ${n}`:null;
}
// «تعداد بیمار تریاژ شده» با املاهای مختلف (بیماران، تریاژشده، نیم‌فاصله، ی/ي ...)
function canonicalizeTriageCount(value){
 const s=clean(value).replace(/\s+/g,'');
 return /^تعداد(?:بیمار|بیماران)?تریاژ(?:شده|شدگان)$/.test(s)?'تعداد بیمار تریاژ شده':null;
}
function canonicalizePerformance(value){
 return canonicalizeCareGroup(value)||canonicalizeTriageLevel(value)||canonicalizeTriageCount(value)||String(value??'').trim();
}
g.NursingAliases={canonicalizeCareGroup,canonicalizeTriageLevel,canonicalizeTriageCount,canonicalizePerformance};
})(window);
