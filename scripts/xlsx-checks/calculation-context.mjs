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
import {test} from 'node:test';
import assert from 'node:assert/strict';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import { createEmptyXlsxDocumentSession as blank, createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const opts={preview:false};
const a='workbook:sheet:1', b='workbook:sheet:2', path='xl/worksheets/sheet1.xml';
const set=(cell,value,sheet=a)=>({kind:'sheet.setCell',sheet,cell,value});
const formula=(cell,text,sheet=a)=>({...set(cell,null,sheet),formula:{kind:'normal',text}});
const query=(s,scope,cell,sheetId=a)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,sheetId,cell}}).xlsx;
const get=(s,cell,id)=>query(s,'cell',cell,id).cell;
const batch=(s,...commands)=>s.apply({kind:'document.batch',commands});
const recalc={kind:'workbook.recalculate'};

test('C-072 clock, random and filename revisions refresh only the affected values, observation consumes no entropy',()=>{
  let day=10, fraction=.25, ticks=0, calls=0;
  const env={documentPath:'/a/file.xlsx',locale:'zh-CN',clockVersion:1,randomVersion:1};
  const s=blank('file.xlsx',{...opts,clock:{now:()=>{ticks++;return new Date(2026,11,day,12);}},
    random:()=>{calls++;return fraction;},formulaEnvironment:env});
  const forms=['NOW()','TODAY()','RAND()','RANDBETWEEN(1,8)','CELL("filename",Z1)','INFO("directory")',
    'C1+1','B1+1','E1&"-dst"','Z1*3','J1+1'];
  const refs=forms.map((_,i)=>String.fromCharCode(65+i)+'1');
  batch(s,set('Z1',5),set('Z2',1),...refs.map((ref,i)=>formula(ref,forms[i])));
  function check(serial,n,integer,name,file) {
    const counters=[ticks,calls];
    const address='/'+name+'/['+file+']Sheet1';
    assert.deepEqual(refs.map(ref=>get(s,ref).value),[serial+.5,serial,n,integer,address,'/'+name+'/',n+1,serial+1,address+'-dst',15,16]);
    assert.deepEqual([ticks,calls],counters);
  }
  check(46366,.25,3,'a','file.xlsx');
  s.apply(set('Z2',2));
  env.documentPath='/b/new.xlsx';
  s.apply(set('Z2',3));
  check(46366,.25,3,'b','new.xlsx');
  day++; env.clockVersion++;
  s.apply(set('Z2',4));
  check(46367,.25,3,'b','new.xlsx');
  fraction=.75; env.randomVersion++;
  s.apply(set('Z2',5));
  check(46367,.75,7,'b','new.xlsx');
  const before=[ticks,calls];
  s.apply({kind:'workbook.rebuildCalculationChain'});
  check(46367,.75,7,'b','new.xlsx');
  const saved=s.serialize();
  assert.deepEqual([ticks,calls],before);
  const copy=open('cache.xlsx',saved,opts);
  assert.deepEqual(refs.map(ref=>get(copy,ref).value),refs.map(ref=>get(s,ref).value));
  copy.close();
  s.close();
});

test('C-074 cross-sheet graph, explicit error, watches and ignored warnings survive edit and reopen',()=>{
  const s=blank('audit.xlsx',opts);
  s.apply({kind:'workbook.addSheet',name:'Data'});
  batch(s,set('N1',0),formula('A1','1/Sheet1!N1',b),formula('C1','Data!A1+1'));
  function verify(doc,value) {
    assert.deepEqual(query(doc,'precedents','A1',b).items,[{sheetId:a,top:1,bottom:1,left:14,right:14}]);
    assert.deepEqual(query(doc,'dependents','A1',b).items,[{sheetId:a,cell:'C1',direct:true}]);
    assert.equal(get(doc,'A1',b).formulaForms.effective,'1/Sheet1!N1');
    assert.equal(get(doc,'A1',b).value,value);
    assert.equal(get(doc,'A1',b).calculationIssue,undefined);
    assert.equal(get(doc,'C1').value,typeof value==='number'?value+1:value);
  }
  verify(s,'#DIV/0!');
  s.apply({kind:'sheet.setCellWatches',sheetId:b,watches:[{reference:'A1'}]});
  s.apply({kind:'sheet.setIgnoredErrors',sheetId:b,errors:[{ranges:['A1'],evalError:true}]});
  verify(s,'#DIV/0!');
  const copy=open('watch.xlsx',s.serialize(),opts);
  const sheet=copy.ast().worksheets.get(b);
  assert.deepEqual(sheet.cellWatches.map(w=>w.reference),['A1']);
  assert.deepEqual(sheet.ignoredErrors[0].ranges,['A1']);
  assert.equal(sheet.ignoredErrors[0].evalError,true);
  verify(copy,'#DIV/0!');
  copy.apply(set('N1',4));
  verify(copy,.25);
  copy.close();
  s.close();
});

test('C-076 preserve unknown functions, offline providers, cached-only results and real formula errors',()=>{
  const s=blank('offline.xlsx',opts);
  const parts=unzipSync(s.serialize());
  s.close();
  const calls=['NOTKNOWNHERE(7)','WEBSERVICE("https://invalid.example/")','NOTKNOWNHERE(8)','1/0','IFERROR(A1,0)'];
  const row=calls.map((text,i)=>'<c r="'+String.fromCharCode(65+i)+'1"'+(i===3?' t="e"':'')+'><f>'+text+'</f>'
    +['<v>41</v>','<v>42</v>','','<v>#DIV/0!</v>','<v>43</v>'][i]+'</c>').join('');
  parts[path]=strToU8(strFromU8(parts[path]).replace('<sheetData/>','<sheetData><row r="1">'+row+'</row></sheetData>'));
  const session=open('offline.xlsx',zipSync(parts),opts);
  function verify(doc) {
    const cells=['A1','B1','C1','D1','E1'].map(ref=>get(doc,ref));
    assert.deepEqual(cells.map(c=>c.formulaForms.stored),calls);
    assert.deepEqual(cells.map(c=>c.value),[41,42,null,'#DIV/0!',43]);
    assert.deepEqual(cells.map(c=>c.calculationIssue?.state),['cached','cached','pending',undefined,'cached']);
    assert.deepEqual(cells.map(c=>c.calculationIssue?.code),['#NAME?','#BLOCKED!','#NAME?',undefined,'#NAME?']);
  }
  verify(session);
  session.apply(set('A2',9));
  session.apply(recalc);
  verify(session);
  for (const mode of ['incremental','full']) {
    const copy=open('copy.xlsx',session.compile({mode}).bytes,opts);
    verify(copy);
    copy.close();
  }
  session.close();
});

test('C-078 equal-valued INDIRECT and OFFSET targets move their reverse edges with the AST',()=>{
  const s=blank('targets.xlsx',opts);
  s.apply({kind:'workbook.addSheet',name:'Data'});
  batch(s,set('A1','Data!A2'),set('A2',1),set('A2',10,b),set('A3',10,b),
    formula('B1','INDIRECT(A1)'),formula('B2','OFFSET(Data!A1,A2,0)'),
    formula('B3','IF(FALSE,INDIRECT("Data!A4"),10)'),formula('C1','B1+B2'),
    formula('B4','SUM(INDIRECT("Data!D1:D10000"))'));
  const linked=(doc,cell)=>query(doc,'dependents',cell,b).items.map(x=>x.cell);
  function verify(doc,row,value) {
    const target='A'+row;
    for(const cell of ['B1','B2']) {
      assert.equal(get(doc,cell).value,value);
      const hits=query(doc,'precedents',cell).items.filter(x=>x.sheetId===b && x.top!==1);
      assert.deepEqual(hits,[{sheetId:b,top:row,bottom:row,left:1,right:1}]);
    }
    assert.deepEqual(linked(doc,target),['B1','B2']);
    assert.deepEqual(linked(doc,'A'+(5-row)),[]);
    assert.deepEqual(linked(doc,'A4'),[]);
    assert.deepEqual(linked(doc,'D9999'),['B4']);
    assert.equal(get(doc,'C1').value,value*2);
    assert.ok(query(doc,'impact',target,b).items.some(x=>x.cell==='C1' && x.sheetId===a && !x.direct));
  }
  verify(s,2,10);
  batch(s,set('A1','Data!A3'),set('A2',2));
  verify(s,3,10);
  s.undo();
  verify(s,2,10);
  s.redo();
  verify(s,3,10);
  s.apply(set('A2',33,b));
  verify(s,3,10);
  s.apply(set('A3',22,b));
  verify(s,3,22);
  for (const mode of ['incremental','full']) {
    const copy=open('copy.xlsx',s.compile({mode}).bytes,opts);
    verify(copy,3,22);
    copy.close();
  }
  s.apply(set('A1','?'));
  assert.deepEqual(linked(s,'A3'),['B2']);
  assert.equal(get(s,'B1').value,'#REF!');
  s.close();
});
