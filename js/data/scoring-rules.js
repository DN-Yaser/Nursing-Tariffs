(function(g){
'use strict';
const scoreDefaults=[
{name:'تریاژ سطح 1',score:11},{name:'تریاژ سطح 2',score:8},{name:'تریاژ سطح 3',score:3.5},{name:'تریاژ سطح 4',score:1.5},
{name:'تعداد بیمار تریاژ شده',score:0.3},
{name:'گروه مراقبتی 1',score:1.7},{name:'گروه مراقبتی 2',score:2.3},{name:'گروه مراقبتی 3',score:3},{name:'گروه مراقبتی 4',score:3.7},{name:'گروه مراقبتی 5',score:6.5},{name:'گروه مراقبتی 6',score:13},
{name:'تعداد اعزام و انتقال به ازاء هر يك ساعت',score:4.8},
{name:'خدمات درمانگاهي سرپايي درمانگاه و آماده سازي داروي شيمي درماني بستري و سرپايي',score:1},
{name:'تعداد جلسات شيمي درماني سرپايي و بستري',score:3},{name:'سركولار',score:0.1},{name:'اسكراب',score:0.1},
{name:'تعداد قطع يا وصل همودياليز (جداگانه) و دياليز صفاقي',score:2},{name:'ريكاوري / آماده سازي',score:1.5},{name:'هوشبر',score:0.1},
{name:'تعداد خدمات سرپايي انواع پانسمان سوختگي،زخمهاي بستر،پاي ديابتي،ROP تزريق ماده فارماكولوژِك،اسكوپي خارح از اتاق عمل ،درمان اكسيژن پرفشار',score:2},
{name:'پرستار مراقب نوزاد(سزارين)',score:1.5},{name:'تعداد اعزام و انتقال به ازاء هر يك ساعت اضافه',score:2.4},{name:'تعداد بيمار در اتاق عمل اورژانس /سرپايي',score:1.5}];
const careGroups=[{number:1,name:'گروه مراقبتی 1',score:1.7},{number:2,name:'گروه مراقبتی 2',score:2.3},{number:3,name:'گروه مراقبتی 3',score:3},{number:4,name:'گروه مراقبتی 4',score:3.7},{number:5,name:'گروه مراقبتی 5',score:6.5},{number:6,name:'گروه مراقبتی 6',score:13}];
// نام استاندارد گروه‌هایی که در قواعد import/inference به آن‌ها ارجاع داده می‌شود
const GROUP_NAMES={triageCount:'تعداد بیمار تریاژ شده',dialysis:'تعداد قطع يا وصل همودياليز (جداگانه) و دياليز صفاقي'};
// ادغام تنظیمات ذخیره‌شده با امتیازهای پیش‌فرض: تنظیمات نسخه‌های قدیمی ممکن است بعضی گروه‌ها
// (مثلاً «تعداد بیمار تریاژ شده» یا «تریاژ سطح N») را نداشته باشند؛ آن‌ها بدون هشدار خط تیره می‌شدند.
function mergeScores(saved){
 const T=g.NursingText,key=x=>T.normalizeText(x),val=x=>T.numberValue(x);
 const out=[],index=new Map(),added=[],repaired=[];
 for(const x of (Array.isArray(saved)?saved:[])){
  if(!x||typeof x.name!=='string')continue;
  const k=key(x.name);if(!k)continue;
  const v=x.score===null||x.score===undefined||x.score===''?null:val(x.score);
  if(index.has(k)){const e=out[index.get(k)];if(e.score===null&&v!==null)e.score=v;continue;}
  index.set(k,out.length);out.push({name:String(x.name),score:v});
 }
 for(const d of scoreDefaults){
  const k=key(d.name);
  if(!index.has(k)){index.set(k,out.length);out.push({name:d.name,score:d.score});added.push(d.name);}
  else{const e=out[index.get(k)];if(e.score===null){e.score=d.score;repaired.push(d.name);}}
 }
 return {scores:out,added,repaired};
}
g.NursingData={GROUP_NAMES,mergeScores,scoreDefaults,shiftDefaults:[{name:'صبح',factor:1},{name:'عصر',factor:1},{name:'شب',factor:1}],careGroups,
 indirectRoleConfig:[{id:'head_nurse',label:'سرپرستار / ماما مسئول',factor:1.3,maxAtt:1.25},{id:'assistant_head',label:'جانشین سرپرستار / استاف / مسئول شیفت',factor:1.1,maxAtt:1.25},{id:'nurse_aid',label:'کمک‌پرستار / کمک‌بهیار',factor:0.45,maxAtt:2}],
 hospitalIndirectRoleConfig:[{id:'metron',label:'مترون',factor:1.9,maxAtt:1.25},{id:'supervisor',label:'سوپروایزرها',factor:1.6,maxAtt:1.25},{id:'follow_nurse',label:'پرستار پیگیر ، کنترل عفونت، و آموزش',factor:0.85,maxAtt:1.25},{id:'behyar_injection',label:'بهیاران و پرستاران واحد تزریقات',factor:0.65,maxAtt:1.25}]};
})(window);
