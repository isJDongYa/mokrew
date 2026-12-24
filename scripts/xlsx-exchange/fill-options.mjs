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
import {join} from 'node:path';
import {readFileSync} from 'node:fs';
import {fillFixture} from '../xlsx-fill-fixture.mjs';
import {batch,open,read,sheet,range,set,formula,sha} from '../xlsx-function-roundtrip.mjs';

const original=fillFixture(),file='fill.xlsx';
const source=xlsxReference('fill');
const page=(s,i=1)=>s.ast().worksheets.get('workbook:sheet:'+i);
const at=(s,cell,i=1)=>read(s,cell,'workbook:sheet:'+i);
const values=(s,list,i=1)=>list.map(cell=>at(s,cell,i).value);
const line=(s,row,letters='BCDEF')=>values(s,[...letters].map(c=>c+row));
const paint=(s,cell,i=1)=>page(s,i).cellPresentations.get(cell)?.resolvedStyle?.fill;
const plan=(s,fields)=>{
  const before=s.ast();
  const result=s.readWorkbookView({view:'selection-fill',sheet,...fields});
  assert.equal(s.ast(),before);
  return result;
};
const fill=(s,fields)=>{
  const {commands}=plan(s,fields);
  assert.ok(commands.length,'expected a nonempty fill');
  batch(s,...commands);
};
const run=(action,bytes=original)=>{
  const s=open(file,bytes,{preview:false});
  try{action(s)}finally{s.close()}
};
function roundtrip(s,verify) {
  verify(s);
  for(const mode of ['incremental','full']){
    const {bytes}=s.compile({mode});
    run(verify,bytes);
  }
}
const num=(range,step,stop,mode='linear',axis='row')=>({range,step,stop,mode,axis});
const samples=[
  num('B7:F7',3,9),num('B8:F8',2,24,'growth'),num('H7:H12',-2,-1,'linear','column'),
  {...num('B9:F9',1,undefined,'date'),unit:'month'},
  {...num('B10:F10',1,undefined,'date'),unit:'weekday'},
  num('B11',3,13),{mode:'linear',axis:'row',trend:true,range:'B12:F12'},
  {mode:'auto',axis:'row',range:'B13:F13'},
];
const verifySeries=s=>{
  assert.deepEqual(line(s,7),[2,5,8,null,null]);
  assert.deepEqual(line(s,8),[3,6,12,24,null]);
  assert.deepEqual(values(s,['H7','H8','H9','H10','H11']),[5,3,1,-1,null]);
  assert.deepEqual(line(s,9),[45322,45351,45382,45412,45443]);
  assert.deepEqual(line(s,10),[45324,45327,45328,45329,45330]);
  assert.deepEqual(line(s,11),[4,7,10,13,null]);
  line(s,12).forEach((n,i)=>assert.ok(Math.abs(n-[1,14/3,26/3,38/3,50/3][i])<1e-11));
  assert.deepEqual(line(s,13),['Part01','Part03','Part05','Part07','Part09']);
  assert.deepEqual(line(s,14),[10,null,null,null,null]);
};
test('linear, growth, descending, single seed, calendar, weekdays, regression and AutoFill',()=>run(s=>{
  for(const spec of samples)fill(s,spec);
  s.undo();assert.equal(at(s,'D13').value,null);
  s.redo();
  roundtrip(s,verifySeries);
}));

const directionCases={down:['C2:D5','C2'],up:['C2:D5','C5'],right:['G2:J3','G2'],left:['G2:J3','J2']};
for(const [direction,[area,start]] of Object.entries(directionCases)){
  test('repeat from the '+direction+' edge with relative, absolute and invalid references',()=>run(s=>{
    const color=paint(s,start);
    const before=at(s,'C3').value;
    fill(s,{range:area,mode:'direction',direction});
    s.undo();assert.equal(at(s,'C3').value,before);s.redo();
    roundtrip(s,v=>{
      if(direction==='left'||direction==='right'){
        for(const row of [2,3]){
          assert.equal(at(v,'H'+row).formula.text,(direction==='left'?'#REF!':'C'+row)+'+H$1');
          assert.equal(at(v,'I'+row).formula.text,(direction==='left'?'A':'D')+row+'+I$1');
        }
        assert.deepEqual(values(v,['H2','I2','H3','I3']),direction==='left'?['#REF!','#VALUE!','#REF!','#VALUE!']:[102,144,70,80]);
      }else{
        for(let i=2;i<=5;i++){
          assert.equal(at(v,'C'+i).formula.text,'B'+i+'+$B$1+C$1');
          assert.equal(at(v,'D'+i).formula.text,'C'+i+'*2');
          assert.equal(at(v,'D'+i).value,2*(30+i));
          assert.ok(color);assert.deepEqual(paint(v,'C'+i),color);
        }
      }
    });
  }));
}
test('single cells and thin rectangles read the adjacent edge, with no wrap at worksheet limits',()=>run(s=>{
  for(const [direction,range,cell,value] of [
    ['down','B3','B3',2],['up','B3','B3',4],['left','B1','B1',20],['right','C1','C1',10],
    ['down','C3:D3','D3',66],['up','C4:D4','C4',34]]){
    fill(s,{mode:'direction',direction,range});
    assert.equal(at(s,cell).value,value);s.undo();
  }
  for(const [direction,range] of [['down','A1'],['right','A1'],['left','XFD1'],['up','B1048576']])
    assert.deepEqual(plan(s,{mode:'direction',direction,range}).commands,[]);
}));

test('date system, elapsed fractions, signed weekday steps, and leap-year restore',()=>run(s=>{
  for(const [start,unit,step,expected] of [
    [45324.5,'weekday',1,[45324.5,45327.5,45328.5,45329.5]],
    [45327,'weekday',-1,[45327,45324,45323,45322]],
    [45324,'weekday',5,[45324,45331,45338,45345]],
    [45351,'year',1,[45351,45716,46081,46446]],
    [59,'day',1,[59,60,61,62]],
  ]){
    s.apply(set('B21',start));
    fill(s,{...num('B21:E21',step,undefined,'date'),unit});
    assert.deepEqual(line(s,21,'BCDE'),expected);
  }
}));
test('independent rows and columns, visible-only lanes and growth trend',()=>run(s=>{
  batch(s,range('B21',[[1,10],[3,20],[5,40]]),{kind:'sheet.setRowProperties',sheetId:sheet,row:24,hidden:true});
  fill(s,{...num('B21:C26',2,undefined,'linear','column'),visibleOnly:true});
  assert.deepEqual(values(s,['B23','B24','B25','B26','C26']),[5,null,7,9,18]);
  s.undo();
  fill(s,{mode:'growth',axis:'column',trend:true,range:'C21:C25'});
  assert.deepEqual(values(s,['C21','C22','C23','C24','C25']),[10,20,40,80,160]);
  fill(s,num('B21:E22',2,undefined));
  assert.deepEqual(line(s,21,'BCDE'),[1,3,5,7]);
  assert.deepEqual(line(s,22,'BCDE'),[3,5,7,9]);
}));
test('invalid, unbounded and oversize requests are rejected without changing the AST',()=>run(s=>{
  const before=s.ast();
  for(const invalid of [
    num('B7',0,4),num('B7',2,9999),num('B7:F7',NaN),num('B7:F7',1,Infinity),
    num('B7:F7',1,8,'linear','diagonal'),num('B7:F7',1,8,'date'),
    {mode:'date',range:'B7:F7',step:.5,unit:'day',axis:'row'},
    {mode:'linear',axis:'row',trend:true,range:'B7:E7'},
    {mode:'direction',direction:'side',range:'C2:D4'},
  ])assert.throws(()=>plan(s,invalid));
  assert.equal(s.ast(),before);
}));

const group=(s,row,paste)=>batch(s,...[2,3].map(i=>({kind:'sheet.copyRange',sourceSheetId:sheet,
  destinationSheetId:'workbook:sheet:'+i,range:'B'+row+':C'+row,destinationCell:'B'+row,paste})));
const verifyGroup=s=>{
  for(const i of [2,3]){
    assert.deepEqual(values(s,['B16','C16','B17','C17'],i),i===2?[112,212,113,213]:[112,112,113,113]);
    assert.equal(at(s,'C17',i).formula.text,'B17+$B$1');
    assert.deepEqual(values(s,['B18','C18'],i),i===2?[71,72]:[null,null]);
    assert.equal(at(s,'B16',i).formattedValue,'112.00');
    assert.equal(at(s,'B17',i).formattedValue,'113');
    assert.deepEqual(paint(s,'B18',i),paint(s,'B18'));
    assert.notDeepEqual(paint(s,'B17',i),paint(s,'B17'));
  }
};
test('copy all, contents or formats across selected worksheets in one transaction',()=>run(s=>{
  group(s,16,'all');group(s,17,'formulas');group(s,18,'formats');
  s.undo();assert.equal(at(s,'B18',2).formattedValue,'71');s.redo();
  roundtrip(s,verifyGroup);
}));
test('independent External session: the complete series and grouped cells reopened in Mokrew',()=>{
  assert.equal(sha(original),sha(readFileSync(join(source,'ftest.xlsx'))));
  for(const file of ['fser','ftallout'])run(s=>{
    verifySeries(s);
    if(file==='ftallout')verifyGroup(s);
  },readFileSync(join(source,file+'.xlsx')));
});
