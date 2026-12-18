const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');
const path=require('node:path');
const ctx={window:{}};vm.createContext(ctx);
const files=['js/utils/text-utils.js','js/data/scoring-rules.js','js/data/performance-groups.js','js/data/aliases.js','js/core/scoring-engine.js','js/core/shift-rules.js','js/core/calculation-rules.js','js/core/calculator.js'];
for(const f of files)vm.runInContext(fs.readFileSync(path.join(__dirname,'..',f),'utf8'),ctx);
const w=ctx.window;
assert.equal(w.NursingData.scoreDefaults.length,23);
for(let n=1;n<=6;n++){
 assert.equal(w.NursingAliases.canonicalizeCareGroup(`گروه مراقبتی ${n}`),`گروه مراقبتی ${n}`);
 assert.equal(w.NursingAliases.canonicalizeCareGroup(`بیمار سطح ${n}`),`گروه مراقبتی ${n}`);
}
for(let n=1;n<=4;n++)assert.equal(w.NursingAliases.canonicalizeCareGroup(`تریاژ سطح ${n}`),null);
assert.equal(w.NursingAliases.canonicalizeCareGroup('بیمار سطح ۳'), 'گروه مراقبتی 3');
assert.equal(w.NursingAliases.canonicalizeCareGroup('گروه مراقبتی: ۴'), 'گروه مراقبتی 4');
const s=w.NursingScoringEngine;
assert.equal(s.scoreFor('بیمار سطح 3',w.NursingData.scoreDefaults),3);
assert.equal(s.scoreFor('تریاژ سطح 3',w.NursingData.scoreDefaults),3.5);
const shifts=w.NursingShiftRules;
assert.equal(shifts.factor('بیمار سطح ۳','عصر','اورژانس',w.NursingData.shiftDefaults),0.8);
assert.equal(shifts.factor('بیمار سطح ۴','عصر','اورژانس',w.NursingData.shiftDefaults),1);
assert.equal(shifts.factor('بیمار سطح ۳','شب','اورژانس',w.NursingData.shiftDefaults),1.5);
assert.equal(shifts.factor('بیمار سطح ۳','شب','اورژانس',w.NursingData.shiftDefaults,['اورژانس']),1);
assert.equal(shifts.factor('گروه مراقبتی 8','شب','اورژانس',w.NursingData.shiftDefaults),1.5);
assert.equal(shifts.factor('گروه ناشناخته','شیفت نامعلوم','اورژانس',w.NursingData.shiftDefaults),null);
assert.ok(Math.abs(w.NursingCalculationRules.calculate(2,3,0.8)-4.8)<1e-12);
console.log('PASS: 23 scores, 12 care aliases, triage separation, evening/night shift rules, unknown shift and calculation formula.');
