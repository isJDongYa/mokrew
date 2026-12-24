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
import { installed, documentCheck } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {readFileSync} from 'node:fs';
import {resolve} from 'node:path';
import {unzipSync,strFromU8} from 'fflate';
import { createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'split-selection');
const {worksheetZoomEdits}=await installed('growth.document.xlsx/dist/ui/sheet-zoom-state.js');
const name='xlsx-04-tables-validation-review.xlsx',id='workbook:sheet:1';
const original=readFileSync(resolve(checkFiles.fixtures,name));
const sheet=doc=>({id,view:doc.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'sheet',sheetId:id}}).xlsx.views.items[0]});
const pane={state:'split',xSplit:4080,ySplit:1700,topLeftCell:'C5',activePane:'bottomRight'};
const position={visible:['topLeft','topRight','bottomLeft','bottomRight'],pane:'bottomRight',active:'D7',
  ranges:['B3:D7'],activeCellId:0,topLeftCell:'A1',second:'B3'};
const edit={kind:'sheet.setViewState',sheetId:id,workbookViewId:0,pane};
const contract='pane=object,selections=arrayN,sheetId=string,topLeftCell=string,workbookViewId=number';
const envelope=command=>({...command,commandVersion:1,requires:['argumentProfiles'],argumentProfile:contract});

test('U-I24 drag and zoom coalesce, preserve all unrelated parts and survive edit/undo/redo',async()=>{
  const session=open(name,original),draft=worksheetZoomEdits();
  session.apply(edit);
  const base=sheet(session),cursor=session.state();
  draft.record(base,125);draft.recordSplit(base,position);
  assert.equal(draft.trackingSplit(base),true);
  assert.deepEqual(session.state(),cursor);
  const capture=[];
  await draft.flush([base],async cmd=>{
    capture.push(cmd);
    assert.equal(cmd.commands.length,2);
    cmd.commands[1]=envelope(cmd.commands[1]);
    session.apply(cmd);
  });
  assert.equal(capture.length,1);
  const result=sheet(session).view;
  assert.deepEqual(result.pane,{...pane,topLeftCell:'B3'});
  assert.equal(result.topLeftCell,'A1');
  assert.equal(result.zoomScale,125);
  assert.deepEqual(result.selections.at(-1),{pane:'bottomRight',activeCell:'D7',activeCellId:0,activeRange:'B3:D7',ranges:['B3:D7'],rangeCount:1});
  const bytes=session.serialize();
  const a=unzipSync(original),b=unzipSync(bytes);
  assert.deepEqual(Object.keys(b).sort(),Object.keys(a).sort());
  const changed=Object.keys(b).filter(f=>!Buffer.from(a[f]).equals(Buffer.from(b[f])));
  assert.deepEqual(changed,['xl/worksheets/sheet1.xml']);
  const xml=strFromU8(b[changed[0]]);
  assert.match(xml,/activeCell="D7"/);assert.match(xml,/sqref="B3:D7"/);
  assert.deepEqual(sheet(open(name,bytes)).view,result);
  assert.ok(session.undo());assert.deepEqual(sheet(session),base);
  assert.ok(session.redo());assert.deepEqual(sheet(session).view,result);
  await draft.flush([sheet(session)],async()=>assert.fail('double save'));
});

test('U-I24 stale, cancelled and invalid view edits never override a different pane',async()=>{
  const session=open(name,original),draft=worksheetZoomEdits();
  draft.recordSplit(sheet(session),position);
  await draft.flush([sheet(session)],async()=>assert.fail('not split'));
  session.apply(edit);
  const base=sheet(session);
  draft.recordSplit(base,position);
  await assert.rejects(draft.flush([base],async()=>{throw Error('cancelled')}),/cancelled/);
  assert.equal(draft.trackingSplit(base),true);
  session.apply({...edit,pane:{...pane,activePane:'bottomLeft'}});
  await draft.flush([sheet(session)],async()=>assert.fail('active pane changed'));
  assert.equal(draft.trackingSplit(sheet(session)),false);
  const before=session.state();
  assert.throws(()=>session.apply(envelope({...edit,topLeftCell:'A1',selections:[
    {pane:'topLeft'},{pane:'bottomRight',activeCell:'D7',ranges:['C5:C6']},
  ]})));
  assert.deepEqual(session.state(),before);
});

test('U-I24 retain an inactive pane and report the active range past the bounded preview',async()=>{
  const session=open(name,original),draft=worksheetZoomEdits();
  session.apply(envelope({...edit,topLeftCell:'A1',selections:[
    {pane:'topLeft',activeCell:'B3',ranges:['B3']},{pane:'bottomRight',activeCell:'D7',ranges:['D7']},
  ]}));
  const ranges=Array.from({length:20},(_,i)=>'D'+(i+1));
  draft.recordSplit(sheet(session),{...position,active:'D19',activeCellId:18,ranges});
  await draft.flush([sheet(session)],async c=>session.apply(c));
  const opened=sheet(open(name,session.serialize())).view;
  const active=opened.selections.at(-1);
  assert.equal(opened.selections[0].activeCell,'B3');
  assert.equal(active.activeCell,'D19');
  assert.equal(active.rangeCount,20);assert.deepEqual(active.ranges,ranges.slice(0,16));
  assert.equal(active.activeRange,'D19');
});

const native=doc=>doc.readWorkbookView({view:'workbench'}).workbook.sheets[0];
const freeze={state:'frozen',xSplit:2,ySplit:3,activePane:'bottomRight',topLeftCell:'C4'};
const frozenCommand={...edit,pane:freeze,selections:[
  {pane:'topLeft',activeCell:'A1',ranges:['A1']},{pane:'topRight',activeCell:'C1',ranges:['C1']},
  {pane:'bottomLeft',activeCell:'B4',ranges:['B4']},{pane:'bottomRight',activeCell:'C4',ranges:['C4']},
]};
const frozenProfile='pane=object,selections=arrayN,sheetId=string,workbookViewId=number';
const frozenEnvelope=c=>({...envelope(c),argumentProfile:frozenProfile});

test('B23 frozen quadrants keep all inactive selections, including a long multi-area selection',async()=>{
  const doc=open(name,original),draft=worksheetZoomEdits();
  doc.apply(frozenCommand);
  for(const [pane,active] of [['topLeft','B2'],['topRight','E2'],['bottomLeft','A6'],['bottomRight','F12']]){
    const before=native(doc);
    const ranges=pane==='topLeft'?['A1','B2']:pane==='topRight'?Array.from({length:20},(_,i)=>String.fromCharCode(67+i)+'2'):[active];
    const position={active,second:'E8',ranges,activeCellId:ranges.indexOf(active)};
    draft.recordFrozen(before,position);
    assert.equal(draft.trackingSplit(before),false);
    await draft.flush([before],async batch=>{
      assert.equal(batch.commands.length,1);
      doc.apply(frozenEnvelope(batch.commands[0]));
    });
    const result=native(doc).view;
    assert.deepEqual(result.pane,{...freeze,activePane:pane,topLeftCell:'E8'});
    assert.deepEqual(result.selections,before.view.selections.map(s=>s.pane===pane?
      {pane,activeCell:active,activeCellId:position.activeCellId,ranges}:s));
    for(const mode of ['incremental','full']){
      const next=open(name,doc.compile({mode}).bytes);
      assert.deepEqual(native(next).view,result);
      next.close();
    }
    assert.ok(doc.undo());assert.deepEqual(native(doc).view,before.view);
    assert.ok(doc.redo());assert.deepEqual(native(doc).view,result);
    draft.recordFrozen(native(doc),position);
    await draft.flush([native(doc)],async()=>assert.fail('redundant frozen selection save'));
  }
  doc.close();
});

test('B23 single-axis freezes persist both scroll coordinates in the same batch as zoom',async()=>{
  for(const [axis,pane] of [['xSplit','topRight'],['ySplit','bottomLeft']]){
    const doc=open(name,original),draft=worksheetZoomEdits();
    const initial={state:'frozen',[axis]:3,activePane:pane,topLeftCell:axis==='xSplit'?'D1':'A4'};
    doc.apply({...edit,pane:initial,selections:[{pane,activeCell:'D4',ranges:['D4']}]});
    const before=native(doc);
    draft.recordFrozen(before,{active:'D7',second:'D6',ranges:['D7'],activeCellId:0});
    draft.record(before,125);
    draft.recordFrozen(before,{active:'F12',second:'E8',ranges:['F12:G13'],activeCellId:0});
    await draft.flush([before],async cmd=>{
      assert.equal(cmd.commands.length,2);
      doc.apply(cmd);
    });
    const next=open(name,doc.serialize());
    const view=native(next).view;
    assert.deepEqual(view.pane,{...initial,topLeftCell:'E8'});
    assert.equal(view.zoomScale,125);
    assert.deepEqual(view.selections,[{pane,activeCell:'F12',ranges:['F12:G13'],activeCellId:0}]);
    assert.ok(doc.undo());assert.deepEqual(native(doc).view,before.view);
    next.close();doc.close();
  }
});

test('B23 discard stale frozen edits, retry cancelled changes, reject out-of-range selections',async()=>{
  const doc=open(name,original),draft=worksheetZoomEdits();
  const p={active:'D7',second:'D6',ranges:['D7'],activeCellId:0};
  doc.apply(frozenCommand);
  const base=native(doc);
  draft.recordFrozen(base,p);
  await assert.rejects(draft.flush([base],async()=>{throw Error('cancelled')}),/cancelled/);
  let calls=0;
  await draft.flush([base],async cmd=>{calls++;doc.apply(cmd)});
  assert.equal(calls,1);
  draft.recordFrozen(base,{...p,active:'G9',ranges:['G9']});
  await draft.flush([native(doc)],async()=>assert.fail('stale edit'));
  const before=doc.state();
  draft.recordFrozen(native(doc),{...p,activeCellId:-1});
  await draft.flush([native(doc)],async()=>assert.fail('invalid selection'));
  draft.recordFrozen(native(doc),{...p,ranges:['J1:J2']});
  await assert.rejects(draft.flush([native(doc)],async cmd=>doc.apply(cmd)));
  assert.deepEqual(doc.state(),before);
  doc.close();
});
