(function(g){'use strict';
function lookup(list,key){
 const T=g.NursingText;
 for(const x of (list||[])){
  if(x&&T.normalizeText(x.name)===key){const v=T.numberValue(x.score);if(v!==null)return {name:x.name,score:v};}
 }
 return null;
}
// نتیجه: {canonical, name, score, source} ؛ source = 'settings' | 'default' | null
function resolve(group,scores){
 const canonical=g.NursingAliases.canonicalizePerformance(group);
 const key=g.NursingText.normalizeText(canonical);
 if(!key)return {canonical:'',name:'',score:null,source:null};
 let hit=lookup(scores,key);if(hit)return {canonical,name:hit.name,score:hit.score,source:'settings'};
 // اگر تنظیمات ذخیره‌شده (مثلاً از نسخه قدیمی) این گروه را نداشت، امتیاز پیش‌فرض استفاده می‌شود
 hit=lookup(g.NursingData&&g.NursingData.scoreDefaults,key);if(hit)return {canonical,name:hit.name,score:hit.score,source:'default'};
 return {canonical,name:canonical,score:null,source:null};
}
function scoreFor(group,scores){return resolve(group,scores).score;}
g.NursingScoringEngine={scoreFor,resolve};
})(window);
