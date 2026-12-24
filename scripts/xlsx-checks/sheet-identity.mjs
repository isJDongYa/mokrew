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
import { createEmptyXlsxDocumentSession as blank, createXlsxDocumentSession as open, xlsxSchemaCheck } from '../xlsx-session.mjs';
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {readFileSync} from 'node:fs';
import {spawnSync} from 'node:child_process';
import { join } from 'node:path';
import {zipSync,unzipSync} from 'fflate';

const runFiles=xlsxSchemaCheck('sheet-identity');
const fixtures=runFiles.fixtures;
const schema=join(runFiles.schema,'schema4','sml.xsd');
const bookPath='xl/workbook.xml',rels='xl/_rels/workbook.xml.rels';
const a='workbook:sheet:42',b='workbook:sheet:19',c='workbook:sheet:0';
const guid='{ABCDEFBC-8555-4FFD-9CAC-644853637B57}',second='{12345678-8111-4222-9333-123456789ABC}';
const options={preview:false};
const empty=blank('test.xlsx',options);
for(const name of ['Beta','Archive'])empty.apply({kind:'workbook.addSheet',name});
const source=unzipSync(empty.serialize());
empty.close();
const xml=(parts,path=bookPath)=>Buffer.from(parts[path]).toString('utf8');
const template=xml(source).replace('sheetId="1"','sheetId="42"').replace('sheetId="2"','sheetId="19"')
 .replace('sheetId="3"','sheetId="0"')
 .replace('<workbookView activeTab="0"/>','<workbookView activeTab="1" windowWidth="1024" windowHeight="640" firstSheet="1"/><workbookView activeTab="0" showSheetTabs="0"/>')
 .replace('</sheets>','</sheets><definedNames><definedName name="Budget">42</definedName><definedName name="Budget" hidden="1" localSheetId="1">Beta!$A$1</definedName><definedName name="_xlnm.Print_Area" localSheetId="1">Beta!$A$1:$C$9</definedName></definedNames>');
const make=(workbook=template,relationships=xml(source,rels))=>zipSync({...source,
  [bookPath]:Buffer.from(workbook),[rels]:Buffer.from(relationships)});
const read=(book,selector)=>book.readWorkbookView({view:'xlsx-agent-ast',selector}).xlsx;
const get=(book,sheetId,cell)=>read(book,{scope:'cell',sheetId,cell}).cell;
const set=(sheet,cell,value)=>({kind:'sheet.setCell',sheet,cell,value});
const state=(sheetId,state)=>({kind:'workbook.setSheetState',sheetId,state});
const view=(guid,activeSheet,name)=>({kind:'workbook.upsertCustomView',name,guid,activeSheet});
const custom=(sheetId,code)=>({kind:'sheet.setCustomViews',sheetId,views:[{guid:code,showGridLines:false}]});
const move={kind:'workbook.moveSheet',sheetId:b,position:0};
const checkSchema=parts=>{
  for(const [name,data] of Object.entries(parts)){
    if(name!==bookPath&&!/^xl\/worksheets\/[^/]+\.xml$/u.test(name))continue;
    const result=spawnSync('xmllint',['--nonet','--noout','--schema',schema,'-'],{input:data});
    assert.equal(result.status,0,name+' '+(result.error??result.stderr));
  }
};
function roundtrip(book,verify){
  verify(book);
  for(const mode of ['incremental','full']){
    const {bytes,report}=book.compile({mode});
    if(mode==='incremental')assert.deepEqual(report.unplanned,[]);
    const parts=unzipSync(bytes);
    checkSchema(parts);
    const again=open('reopen.xlsx',bytes,options);
    verify(again,parts);
    again.close();
  }
}

test('S-22/23 C-035 custom sheetId, local name positions and two normal views survive a move',()=>{
  const input=make();
  checkSchema(unzipSync(input));
  const book=open('views.xlsx',input,options);
  assert.deepEqual(Buffer.from(book.serialize()),Buffer.from(input));
  const original=book.ast().workbook.sheets;
  book.apply({kind:'workbook.setProperties',codeName:'ViewReport'});
  book.apply({kind:'workbook.setView',viewId:'workbook:view:0',showHorizontalScroll:false});
  book.apply({...view(guid,1,'Blue'),includePrintSettings:false});
  book.apply(custom(b,guid));
  book.apply(view(second,2,'Red'));
  book.apply(custom(c,second));
  book.apply(move);
  const verify=(session,parts)=>{
    const w=session.ast().workbook;
    assert.equal(w.properties.codeName,'ViewReport');
    assert.deepEqual(w.sheets.map(x=>x.id),[b,a,c]);
    for(const [position,sheet] of w.sheets.entries()){
      const prior=original.find(s=>s.id===sheet.id);
      assert.equal(sheet.position,position);
      assert.deepEqual([sheet.name,sheet.partPath,sheet.relationshipId],[prior.name,prior.partPath,prior.relationshipId]);
    }
    assert.deepEqual(w.views.map(v=>[v.activeSheet,v.firstSheet,v.showSheetTabs,v.showHorizontalScroll]),
      [[0,0,true,false],[1,1,false,true]]);
    const [global,local,print]=w.definedNames;
    assert.deepEqual([global.name,global.scope.kind,global.formula],['Budget','workbook','42']);
    assert.deepEqual([local.name,local.scope.sheetId,local.formula,local.hidden],['Budget',b,'Beta!$A$1',true]);
    assert.deepEqual([print.name,print.scope.sheetId,print.formula],['_xlnm.Print_Area',b,'Beta!$A$1:$C$9']);
    assert.deepEqual(w.customWorkbookViews.map(v=>[v.guid,v.activeSheet,v.width,v.height,v.includePrintSettings]),
      [[guid,0,1024,640,false],[second,2,1024,640,true]]);
    if(parts){
      assert.deepEqual([...xml(parts).matchAll(/activeSheetId="(\d+)"/gu)].map(m=>Number(m[1])),[19,0]);
      assert.equal((xml(parts).match(/localSheetId="0"/gu)??[]).length,2);
      assert.ok(xml(parts,w.sheets[0].partPath).includes(guid));
      assert.ok(xml(parts,w.sheets[2].partPath).includes(second));
    }
  };
  roundtrip(book,verify);
  book.apply({kind:'workbook.deleteCustomView',guid});
  roundtrip(book,(session,parts)=>{
    assert.deepEqual(session.ast().workbook.customWorkbookViews.map(v=>v.guid),[second]);
    if(parts){
      assert.ok(!xml(parts,original[1].partPath).includes(guid));
      assert.ok(xml(parts,original[2].partPath).includes(second));
    }
  });
  book.undo();
  verify(book);
  book.close();
});

test('S-22 duplicate identities, invalid states, impossible tab positions and aliased targets are rejected',()=>{
  for(const [from,to,pattern] of [
    ['sheetId="19"','sheetId="42"',/Duplicate XLSX sheet id/u],
    ['sheetId="19"','sheetId="4294967296"',/out of range/u],
    ['sheetId="19"','',/sheetId is missing/u],
    ['name="Beta"','name="sheet1"',/Duplicate XLSX sheet name/u],
    ['name="Beta"','name="Beta" state="gone"',/sheet state is invalid/u],
    ['r:id="rIdMokrewSheet2"','r:id="rId1"',/Duplicate XLSX sheet relationship/u],
    ['activeTab="1"','activeTab="3"',/out-of-range sheet index/u],
    ['firstSheet="1"','firstSheet="8"',/out-of-range sheet index/u],
    ['localSheetId="1"','localSheetId="3"',/localSheetId is outside/u],
  ]){
    assert.ok(template.includes(from),from);
    assert.throws(()=>open('bad.xlsx',make(template.replace(from,to)),options),pattern);
  }
  assert.throws(()=>open('hidden.xlsx',make(template.replaceAll('<sheet name=', '<sheet state="hidden" name=')),options),/visible sheet/u);
  const target=xml(source,rels).match(/Id="rId1"[^>]+Target="([^"]+)"/u)[1];
  const linked=xml(source,rels).replace(/(Id="rIdMokrewSheet2"[^>]+Target=")[^"]+/u,'$1'+target);
  assert.throws(()=>open('alias.xlsx',make(template,linked),options),/Duplicate XLSX sheet target/u);
});

test('C-034/035 hiding or deleting an active tab rebinds normal and custom views to a visible sheet',()=>{
  const book=open('active.xlsx',make(),options);
  book.apply(view(guid,1,'Active'));
  book.apply(state(b,'veryHidden'));
  const check=session=>{
    const w=session.ast().workbook;
    assert.equal(w.sheets[w.customWorkbookViews[0].activeSheet].id,a);
    for(const v of w.views)assert.equal(w.sheets[v.activeSheet].state,'visible');
  };
  roundtrip(book,check);
  for(const command of [view(second,1,'Hidden'),{kind:'workbook.setView',viewId:'workbook:view:0',activeSheet:1},
    {kind:'workbook.setView',viewId:'workbook:view:0',firstSheet:3}]){
    const state=book.state();
    assert.throws(()=>book.apply(command));
    assert.deepEqual(book.state(),state);
  }
  book.apply(state(c,'hidden'));
  assert.throws(()=>book.apply(state(a,'hidden')),/visible sheet/u);
  assert.throws(()=>book.apply({kind:'workbook.deleteSheet',sheetId:a}),/visible sheet/u);
  book.undo();
  book.undo();
  book.apply({kind:'workbook.deleteSheet',sheetId:b});
  roundtrip(book,(session,parts)=>{
    check(session);
    assert.deepEqual(session.ast().workbook.definedNames.map(n=>n.scope.kind),['workbook']);
    if(parts)assert.match(xml(parts),/activeSheetId="42"/u);
  });
  book.close();
});

test('C-034 rename, copy, remove and branch preserve cross-sheet references and owner-scoped drawing links',()=>{
  const book=open('lifecycle.xlsx',make(),options);
  book.apply(set(b,'A1',7));
  book.apply({...set(a,'A1',null),formula:{kind:'normal',text:'Beta!A1+3'}});
  for(const name of ['SHEET1','/','a'.repeat(32),"'invalid",'a?b']){
    const before=book.ast();
    assert.throws(()=>book.apply({kind:'workbook.renameSheet',sheetId:b,name}));
    assert.equal(book.ast(),before);
  }
  book.apply({kind:'workbook.renameSheet',sheetId:b,name:'Local Data'});
  book.apply(move);
  book.apply({kind:'workbook.copySheet',sheetId:b,name:'Clone',position:1});
  const copied=book.ast().workbook.sheets[1];
  roundtrip(book,session=>{
    const formula=get(session,a,'A1');
    assert.match(formula.formula.text,/'Local Data'!A1/u);
    assert.equal(formula.value,10);
    assert.equal(get(session,copied.id,'A1').value,7);
    const own=session.ast().workbook.definedNames.filter(n=>n.scope.sheetId===copied.id);
    assert.equal(own.length,2);
    assert.ok(own.every(n=>n.formula.includes('Clone')));
  });
  book.undo();
  book.apply({kind:'workbook.addSheet',name:'Clone'});
  assert.ok(!book.ast().workbook.sheets.some(s=>s.id===copied.id));
  assert.equal(book.redo(),false);
  book.close();

  const drawings=open('images.xlsx',readFileSync(join(fixtures,'xlsx-97-native-worksheet-images.xlsx')),options);
  const sheetId='workbook:sheet:1';
  drawings.apply({kind:'workbook.copySheet',sheetId,name:'Twin'});
  const twin=drawings.ast().workbook.sheets.at(-1).id;
  const target=(session,id)=>{
    const ast=session.ast(),drawing=ast.worksheets.get(id).drawings[0];
    const link=ast.source.relationships.find(r=>r.source===drawing.drawingPartPath&&r.id===drawing.relationshipId);
    assert.ok(link&&!link.issue);
    return {path:drawing.drawingPartPath,resource:session.readPart(link.resolved)};
  };
  const first=target(drawings,sheetId);
  roundtrip(drawings,session=>{
    const next=target(session,twin);
    assert.notEqual(first.path,next.path);
    assert.deepEqual(first.resource,next.resource);
  });
  drawings.apply({kind:'workbook.deleteSheet',sheetId:twin});
  roundtrip(drawings,session=>assert.deepEqual(target(session,sheetId),first));
  drawings.close();
});

test('S-22/23 hide followed by move keeps the replacement chosen before the reorder',()=>{
  const book=open('merged-edits.xlsx',make(),options);
  book.apply(view(guid,1,'Tide'));
  book.apply(state(b,'hidden'));
  book.apply({kind:'workbook.moveSheet',sheetId:c,position:0});
  roundtrip(book,session=>{
    const w=session.ast().workbook;
    assert.equal(w.sheets[w.customWorkbookViews[0].activeSheet].id,a);
    assert.equal(w.sheets[w.views[0].activeSheet].id,a);
  });
  book.close();
});

test('S-23 preserve a legacy view until an explicit upsert repairs its required window dimensions',()=>{
  const input=readFileSync(join(fixtures,'xlsx-44-retention-workbook-structure.xlsx'));
  const book=open('legacy.xlsx',input,options);
  assert.deepEqual(book.serialize(),input);
  const saved=book.ast().workbook.customWorkbookViews[0];
  assert.equal(saved.activeSheet,0);
  assert.equal(saved.width,undefined);
  assert.equal(saved.height,undefined);
  book.apply(view(saved.guid,saved.activeSheet,saved.name));
  const output=unzipSync(book.serialize());
  const workbook=xml(output);
  assert.match(workbook,/activeSheetId="1"/u);
  assert.match(workbook,/windowWidth="\d+"/u);
  assert.match(workbook,/windowHeight="\d+"/u);
  checkSchema({[bookPath]:output[bookPath]});
  const again=open('repaired.xlsx',zipSync(output),options);
  const repaired=again.ast().workbook.customWorkbookViews[0];
  assert.equal(repaired.guid,saved.guid);
  assert.equal(repaired.includePrintSettings,false);
  assert.equal(repaired.activeSheet,0);
  assert.equal(typeof repaired.width,'number');
  assert.equal(typeof repaired.height,'number');
  again.close();
  book.close();
});
