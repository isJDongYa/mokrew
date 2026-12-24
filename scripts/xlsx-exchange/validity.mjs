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
import { xlsxReference } from '../xlsx-session.mjs';
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {blank,open,batch,read,sheet,set,range,sha} from '../xlsx-function-roundtrip.mjs';

const filename='validity.xlsx';
const opts={preview:false};
const rule=(type,area,formula1,fields={})=>({
  kind:'sheet.setDataValidation',sheetId:sheet,source:'base',type,ranges:[area],formula1,
  showErrorMessage:false,allowBlank:true,...fields,
});
const projection=(s,cell,fields={})=>s.readWorkbookView({view:'validationOptions',sheet,cell,...fields});
const inspect=(s,...checkCells)=>projection(s,checkCells[0]??'A1',{checkCells});
function audit(s,fn){
  fn(s);
  for(const mode of ['incremental','full']){
    const reopened=open(filename,s.compile({mode}).bytes,opts);
    try{fn(reopened)}finally{reopened.close()}
  }
}
for(const [type,limits,values,bad] of [
  ['whole',['1','5'],[0,1,2.5,5,6,null],[1,3,5]],
  ['decimal',['1','5'],[0,1,2.5,5,6,null],[1,5]],
  ['time',['0.25','0.75'],[0,0.25,0.5,0.75,1,null],[1,5]],
  ['date',['45716','45992'],[45715,45716,45992,45993,null],[1,4]],
  ['textLength',['2','4'],['a','bc','xyz','1234','12345',null],[1,5]],
  ['custom',['A1>0'],[-2,-1,1,3,null],[1,2]],
  ['list',['"A,B,B"'],['A','B','C','B','D',null],[3,5]],
  ['none',[],['A','x',1,3,null],[]],
]){
  test(type+' rejects only invalid values, even when no error alert is requested',()=>{
    const s=blank(filename,opts);
    try{
      const references=values.map((_,i)=>'A'+(i+1));
      batch(s,range('A1',values.map(v=>[v])),rule(type,'A1:A20',limits[0],{formula2:limits[1]}));
      audit(s,d=>{
        const digest=sha(d.compile({mode:'incremental'}).bytes);
        assert.deepEqual(inspect(d,...references,...references,'B1'),{invalid:bad.map(n=>'A'+n),unknown:[]});
        assert.equal(sha(d.compile({mode:'incremental'}).bytes),digest);
      });
    }finally{s.close()}
  });
}
test('a viewport read cannot fabricate an invalid value for an unavailable source',()=>{
  const s=blank(filename,opts);
  try{
    batch(s,set('A2','Hold'),rule('list','A2','NoValidationSource'));
    assert.deepEqual(inspect(s,'A2'),{invalid:[],unknown:['A2']});
    assert.throws(()=>inspect(s,...Array(4097).fill('A2')));
    assert.throws(()=>inspect(s,'A0'));
    assert.throws(()=>projection(s,'A2',{checkCells:'A2'}));
  }finally{s.close()}
});
test('subrange split translates both sides of the formula and preserves a single undo step',()=>{
  const s=blank(filename,opts);
  try{
    batch(s,range('A2',[['Blue'],['Red'],['Yellow'],['Blue'],['Purple']]),
      range('B2',[['Blue'],['Other'],['Green'],['Blue'],['Purple']]),
      rule('custom','B2:B6','A2=B2',{promptTitle:'Compare',prompt:'Check the left cell'}));
    const id=s.ast().worksheets.get(sheet).dataValidations[0].id;
    assert.throws(()=>projection(s,'B2',{splitValidationId:id,splitRange:'A2:B4'}));
    const plan=projection(s,'B2',{splitValidationId:id,splitRange:'B2:B4'});
    assert.equal(plan.remaining.formula1,'A5=B5');
    assert.deepEqual(plan.remaining.ranges,['B5:B6']);
    assert.deepEqual(inspect(s,'B3','B5','B4'),{invalid:['B3','B4'],unknown:[]});
    batch(s,plan.remaining,rule('list','B2:B4','"Other,Green"'));
    const check=d=>{
      assert.deepEqual(inspect(d,'B2','B3','B4','B5','B6'),{invalid:['B2'],unknown:[]});
      assert.equal(d.ast().worksheets.get(sheet).dataValidations.find(r=>r.type==='custom').promptTitle,'Compare');
    };
    audit(s,check);
    assert.ok(s.undo());assert.equal(s.ast().worksheets.get(sheet).dataValidations.length,1);
    assert.deepEqual(inspect(s,'B3','B4').invalid,['B3','B4']);assert.ok(s.redo());check(s);
  }finally{s.close()}
});
test('reference choices preserve source positions on request, without changing the rule or its live dependency',()=>{
  const s=blank(filename,opts);
  try{
    batch(s,range('K4',[['Red'],['Blue'],[null],['Green']]),rule('list','D5','$K$4:$K$7'));
    assert.deepEqual(projection(s,'D5').options,['Red','Blue','Green']);
    assert.deepEqual(projection(s,'D5',{includeBlanks:true,offset:1,count:2}),{total:4,options:['Blue',null]});
    s.apply(set('K5','Purple'));
    audit(s,d=>assert.deepEqual(projection(d,'D5',{includeBlanks:true}).options,['Red','Purple',null,'Green']));
  }finally{s.close()}
});
const reference=xlsxReference('validation');
test('read all seven local External saves, retain scopes and verify source updates',()=>{
  const common=['Pending','Reviewed','Follow-up'];
  for(const name of ['vaboundout','vafixed','vaallout','vqout','vqrefout','vqpurpleout','vaclearout']){
    const s=open(filename,readFileSync(join(reference,name+'.xlsx')),opts);
    try{
      const fixed=name!=='vaboundout';
      const shared=['vaboundout','vafixed'].includes(name)?common:[...common,'Closed'];
      const local={vqout:[...common,'Wait','Closed','Pending'],vqrefout:['Red','Blue',null,'Green'],
        vqpurpleout:['Red','Purple',null,'Green'],vaclearout:[]}[name]??shared;
      const check=d=>{
        assert.equal(read(d,'C5').value,fixed?17:17.6);
        assert.deepEqual(inspect(d,'C5').invalid,fixed?[]:['C5']);
        assert.deepEqual(projection(d,'D5',{includeBlanks:true}).options,local);
        for(const ref of ['D4','D6','D21'])assert.deepEqual(projection(d,ref).options,shared);
        assert.equal(read(d,'D5').value,'Pending');
      };
      check(s);
      s.apply(set('K9','Control'));
      audit(s,check);
    }finally{s.close()}
  }
});
