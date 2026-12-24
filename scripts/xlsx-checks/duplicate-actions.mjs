/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import { xlsxPart } from '../xlsx-session.mjs';
import { documentCheck } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {readFileSync} from 'node:fs';
import {resolve} from 'node:path';
import {open,sheet as sheetId,read,set,range,batch,sha} from '../xlsx-function-roundtrip.mjs';

const checkFiles = documentCheck('xlsx', 'duplicate-actions');

const {conditionalMatches}=await xlsxPart('ast/conditionalView.js');
const name='xlsx-04-tables-validation-review.xlsx';
const path=resolve(checkFiles.fixtures,name);
const source=readFileSync(path),initial=sha(source);
const page=s=>s.ast().worksheets.get(sheetId);
const validations=s=>page(s).dataValidations;
const conditions=s=>page(s).conditionalFormattingRules;
const plan=(s,action,range,options={})=>s.readWorkbookView({view:'duplicateCells',sheetId,range,action,...options});
function run(check,bytes=source){
  const s=open(name,bytes);
  try{check(s)}finally{s.close()}
}
function verify(s,check){
  check(s);
  for(const mode of ['incremental','full']){
    const {bytes,report}=s.compile({mode});
    if(mode==='incremental')assert.deepEqual(report.unplanned,[]);
    run(t=>{
      check(t);
      assert.equal(page(t).tables[0].range,'A3:F21');
      assert.equal(page(t).comments[0].reference,'F4');
      assert.equal(page(t).reviewConversations[0].reference,'F4');
    },bytes);
  }
  assert.equal(sha(readFileSync(path)),initial);
}
function apply(s,action,area,options={}){
  const before=s.ast(),state=s.state();
  const result=plan(s,action,area,options);
  assert.equal(s.ast(),before);
  assert.deepEqual(s.state(),state);
  assert.ok(result.commands.length,action);
  batch(s,...result.commands);
  assert.ok(s.undo());
  assert.equal(s.ast(),before);
  assert.ok(s.redo());
  return result;
}
function matches(s,address,rule){
  const cell=read(s,address);
  return conditionalMatches(s.ast(),page(s),cell,cell.value).some(r=>r.id===rule.id);
}
const long='12345678901234567',near='12345678901234568';
const list='"Pending,Reviewed,Follow-up"';
const warning=(s,command)=>s.readWorkbookView({view:'validateInput',command}).issues;

test('04 duplicateCells preserves the grouped view and counts without changing the workbook',()=>run(s=>{
  const before=s.ast(),state=s.state();
  const expected=[['North Pier',3],['Outer Bay',2],['Tide Beacon',2]];
  const grouped=plan(s,undefined,'B4:B10');
  assert.equal(grouped.total,3);
  assert.deepEqual(grouped.groups.map(g=>[g.value,g.count]),expected);
  assert.deepEqual(grouped.groups[0].cells,['B4','B7','B10']);
  assert.deepEqual(plan(s,'count','B4:B10').values,expected);
  assert.deepEqual(plan(s,'count','B4:B10',{exact:true}).values,expected);
  assert.deepEqual(plan(s,'count','A4:A21').values,[]);
  assert.equal(s.ast(),before);
  assert.deepEqual(s.state(),state);
}));

test('04 exact count keeps long text identifiers intact and ignores empty cells',()=>run(s=>{
  s.apply(range('J4',[[long],[near],[long],[null],[''],[null],[1],['1'],['Port'],['port']]));
  verify(s,t=>{
    assert.equal(read(t,'J5').value,near);
    assert.deepEqual(plan(t,'count','J4:J13').values,[[long,2],['Port',2]]);
    assert.deepEqual(plan(t,'count','J4:J13',{exact:true}).values,[[long,2],[1,2],['Port',2]]);
  });
}));

test('04 exact highlight compares complete text and clears only selected cells',()=>run(s=>{
  s.apply(range('J4',[[long],[near],[long]]));
  const {commands}=apply(s,'highlight','J4:J9',{exact:true});
  assert.equal(commands[0].kind,'sheet.setConditionalFormattingRule');
  const check=(t,anchor,area,expected)=>{
    const rule=conditions(t).find(r=>r.type==='expression');
    assert.deepEqual(rule.ranges,[area]);
    assert.deepEqual(rule.formulas,['AND(SUMPRODUCT(IFERROR(1*(($J$4:$J$9&"x")=('+anchor+'&"x")),0))>1,NOT(ISBLANK('+anchor+')))']);
    assert.equal(rule.differentialStyle.fill.background.rgb,'FFFF9900');
    assert.deepEqual(['J4','J5','J6','J7','J8','J9'].filter(c=>matches(t,c,rule)),expected);
  };
  verify(s,t=>check(t,'J4','J4:J9',['J4','J6']));
  apply(s,'clearHighlight','J4:J5');
  verify(s,t=>check(t,'J6','J6:J9',['J6']));
  apply(s,'clearHighlight','J4:J9');
  verify(s,t=>{
    assert.deepEqual(conditions(t).map(r=>r.type),['cellIs']);
    assert.deepEqual(plan(t,'clearHighlight','J4:J9').commands,[]);
    assert.equal(read(t,'J6').value,long);
  });
}));

test('04 regular highlight and a middle cut preserve an overlapping nonduplicate condition',()=>run(s=>{
  const original=conditions(s)[0];
  apply(s,'highlight','B4:C10');
  verify(s,t=>{
    const rule=conditions(t).find(r=>r.type==='duplicateValues');
    assert.equal(rule.priority,original.priority+1);
    assert.ok(matches(t,'B4',rule));
    assert.deepEqual(rule.formulas,[]);
  });
  apply(s,'clearHighlight','B6:C7');
  verify(s,t=>{
    const rule=conditions(t).find(r=>r.type==='duplicateValues');
    assert.deepEqual(rule.ranges,['B4:C5','B8:C10']);
    assert.ok(!matches(t,'B7',rule));
    assert.ok(matches(t,'B4',rule));
  });
  apply(s,'clearHighlight','B4:C21');
  verify(s,t=>{
    assert.equal(conditions(t).length,1);
    const kept=conditions(t)[0];
    assert.equal(kept.id,original.id);
    assert.deepEqual([kept.ranges,kept.operator,kept.formulas],[['C4:C21'],'greaterThanOrEqual',['24']]);
    assert.deepEqual(kept.differentialStyle,original.differentialStyle);
  });
}));

test('04 reject duplicate entries warns before writes, accepts distinct values and releases the range',()=>run(s=>{
  const result=apply(s,'restrict','K4:K8');
  assert.equal(result.replace,false);
  s.apply(set('K4','Pier'));
  const duplicate=set('K5','Pier');
  verify(s,t=>{
    const before=t.ast();
    const rule=validations(t).find(r=>r.type==='custom');
    assert.equal(rule.formula1,'COUNTIF($K$4:$K$8,K4)<2');
    assert.ok(rule.allowBlank&&rule.showErrorMessage);
    assert.deepEqual(warning(t,set('K5','Unique')),[]);
    const issues=warning(t,duplicate);
    assert.equal(issues.length,1);
    assert.deepEqual([issues[0].cell,issues[0].ruleId,issues[0].severity,issues[0].title],['K5',rule.id,'warning','拒绝重复输入']);
    assert.throws(()=>t.apply(duplicate),{code:'XLSX_VALIDATION'});
    assert.equal(t.ast(),before);
    assert.equal(read(t,'K5').value,null);
  });
  s.apply(set('K5','Unique'));
  assert.equal(read(s,'K5').value,'Unique');
  apply(s,'clearRestriction','K4:K8');
  s.apply(duplicate);
  verify(s,t=>{
    assert.equal(read(t,'K5').value,'Pier');
    assert.deepEqual(validations(t).map(r=>r.type),['list']);
    assert.deepEqual(plan(t,'clearRestriction','K4:K8').commands,[]);
  });
}));

test('04 replacing part of a list and clearing part of a restriction keeps outside ranges and shifts relative anchors',()=>run(s=>{
  const id=validations(s)[0].id;
  const replacement=apply(s,'restrict','D8:D11',{english:true});
  assert.equal(replacement.replace,true);
  assert.equal(replacement.commands.length,2);
  const retained=t=>{
    const kept=validations(t).find(v=>v.id===id);
    assert.deepEqual([kept.type,kept.ranges,kept.formula1],['list',['D4:D7','D12:D21'],list]);
  };
  verify(s,t=>{
    retained(t);
    const rule=validations(t).find(v=>v.type==='custom');
    assert.equal(rule.errorTitle,'Reject duplicate entries');
    assert.equal(rule.formula1,'COUNTIF($D$8:$D$11,D8)<2');
    assert.equal(warning(t,set('D10','Pending'))[0].severity,'warning');
  });
  const before=s.ast();
  const custom=validations(s).find(rule=>rule.type==='custom');
  const options=s.readWorkbookView({view:'validationOptions',sheet:sheetId,cell:'D8',
    splitValidationId:custom.id,splitRange:'D8:D9'});
  assert.deepEqual(options.anchor,{formula1:'COUNTIF($D$8:$D$11,D8)<2'});
  assert.deepEqual(options.remaining,JSON.parse(JSON.stringify(options.remaining)));
  assert.equal(options.remaining.showInputMessage,false);
  assert.equal(options.remaining.formula1,'COUNTIF($D$8:$D$11,D10)<2');
  assert.equal(s.ast(),before);
  const cleared=apply(s,'clearRestriction','D8:D9');
  assert.deepEqual(cleared.commands,[options.remaining]);
  verify(s,t=>{
    retained(t);
    const rule=validations(t).find(v=>v.type==='custom');
    assert.deepEqual(rule.ranges,['D10:D11']);
    assert.equal(rule.formula1,'COUNTIF($D$8:$D$11,D10)<2');
    assert.deepEqual(warning(t,set('D8','Reviewed')),[]);
    assert.equal(warning(t,set('D10','Pending'))[0].ruleId,rule.id);
  });
  apply(s,'clearRestriction','D4:D21');
  verify(s,t=>{
    retained(t);
    assert.equal(validations(t).length,1);
  });
}));

test('04 duplicate actions reject invalid input before producing edits',()=>run(s=>{
  const before=s.ast(),state=s.state();
  for(const [action,area,options,error] of [
    ['unknown','A4',{},/Unknown duplicate operation/u],
    ['count','XFE1:XFE2',{},/outside/u],
    ['highlight','A0',{},/Invalid XLSX cell/u],
    ['clearHighlight','B4:A3',{},/reversed/u],
    ['restrict','A1:B1000000',{},/exceeds/u],
    ['clearRestriction','B4:B10',{sheetId:'missing'},/unavailable/u],
  ]){
    assert.throws(()=>plan(s,action,area,options),error);
    assert.equal(s.ast(),before);
    assert.deepEqual(s.state(),state);
  }
}));
