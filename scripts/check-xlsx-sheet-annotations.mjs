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
import { installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';
const { createEmptyXlsxDocumentSession: blank,createXlsxDocumentSession: open } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
const { annotationObjects,insertNotes,removeAnnotations,sheetAnnotationTools } = await installed('growth.document.xlsx/dist/ui/sheet-annotation-tools.js');

const sheet='workbook:sheet:1',zh=(s)=>s;
const options={preview:false};
const grid=(startCell,values)=>({kind:'sheet.setRange',sheet,startCell,values});
const newNote=(cell,text)=>({kind:'sheet.setComment',sheetId:sheet,cell,author:'Local',text:{kind:'plain',text}});
const link=(range,target)=>({kind:'sheet.setHyperlink',sheetId:sheet,range,target,tooltip:'Example'});
const batch=(s,commands)=>s.apply({kind:'document.batch',commands});
const read=s=>async request=>request.view==='xlsx-agent-ast'?s.readWorkbookWindow(request):s.readWorkbookView(request);
const snapshot=s=>annotationObjects(sheet,read(s),zh);
const plan=async(s,kind,...ranges)=>removeAnnotations(kind,await snapshot(s),sheet,ranges,zh);
const current=s=>s.ast().worksheets.get(sheet);
const notes=s=>current(s).comments.map(c=>[c.reference,c.text.text]);
const links=s=>current(s).hyperlinks.map(c=>[c.reference,c.target,c.tooltip]);
const value=(s,cell)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:sheet,cell}}).xlsx.cell.value;
const cells=(s,refs)=>refs.map(c=>[c,value(s,c),current(s).cells.find(x=>x.reference===c)?.styleIndex]);
function roundtrip(s,check){
  check(s);
  for(const mode of ['incremental','full']){
    const {bytes,report}=s.compile({mode});
    if(mode==='incremental')assert.deepEqual(report.unplanned,[]);
    const saved=open('roundtrip.xlsx',bytes,options);
    try{check(saved,unzipSync(bytes))}finally{saved.close()}
  }
}

test('V029 insert from same rows, then V046 erase only notes, preserving strings, links and styles',async()=>{
  const menu=sheetAnnotationTools({label:([zh])=>zh});
  assert.deepEqual(menu.map(item=>item.label),['插入指定批注','删除批注','删除超链接']);
  const s=blank('notes.xlsx',options);
  const values=[1,2,3,4].map(i=>['K'+i,'','','','','','','A-note'+i]);
  batch(s,[grid('A2',values),link('A2','https://example.org/test'),newNote('B2','Outside')]);
  const body=cells(s,['A2','A3','A4','A5','H2','H3','H4','H5']);
  const before=await snapshot(s);
  const preview=await insertNotes(read(s),before,sheet,'A2:A5','$H$2:$H$5',false,'Local',zh);
  assert.equal(preview.commands.length,4);assert.deepEqual(notes(s),[['B2','Outside']]);
  batch(s,preview.commands);
  await assert.rejects(()=>insertNotes(read(s),before,sheet,'A2:A5','H',false,'Local',zh),{code:'XLSX_STALE_REVISION'});
  roundtrip(s,book=>{
    assert.deepEqual(notes(book).filter(([ref])=>ref.startsWith('A')),[1,2,3,4].map(i=>['A'+(i+1),'A-note'+i]));
    assert.deepEqual(cells(book,body.map(([ref])=>ref)),body);
  });
  const deletion=await plan(s,'note','A2:A3','A3:A5');
  assert.equal(deletion.commands.length,4);assert.equal(notes(s).length,5);
  batch(s,deletion.commands);
  roundtrip(s,book=>{
    assert.deepEqual(notes(book),[['B2','Outside']]);assert.equal(links(book).length,1);
    assert.deepEqual(cells(book,body.map(([ref])=>ref)),body);
  });
  s.undo();assert.equal(notes(s).length,5);s.undo();assert.deepEqual(notes(s),[['B2','Outside']]);s.close();
});

test('V029 skip blank values and existing notes, explicitly replace by identity, preserve threaded discussion',async()=>{
  const s=blank('old.xlsx',options);
  batch(s,[grid('H2',[[null],['Replacement'],[0],[false],['Thread text']]),newNote('A2','Keep blank'),newNote('A3','Old'),
    {kind:'sheet.addThreadedComment',sheetId:sheet,cell:'A6',text:'Message',createdAt:'2026-12-02T12:15:00.000Z',
      author:{displayName:'Local',userId:'Local',providerId:'None'}}]);
  const before=await snapshot(s);
  const add=(source,replace=false)=>insertNotes(read(s),before,sheet,'A2:A6',source,replace,'Editor',zh);
  await assert.rejects(()=>add('H3:H7'),/起止行/u);await assert.rejects(()=>add('G2:H6'),/一列/u);
  const first=await add('H:H');
  assert.deepEqual(first.rows.map(row=>row[3]),['跳过空值','保留已有批注','插入批注','插入批注','保留讨论']);
  assert.deepEqual(first.commands.map(c=>c.text.text),['0','FALSE']);
  const next=await add('H2:H6',true);
  assert.equal(next.commands[0].noteId,before.objects.find(x=>x.reference==='A3').id);
  batch(s,next.commands);
  roundtrip(s,book=>{
    assert.deepEqual(notes(book).slice(0,4),[['A2','Keep blank'],['A3','Replacement'],['A4','0'],['A5','FALSE']]);
    assert.equal(current(book).reviewConversations[0].messages[0].text,'Message');
  });
  const clear=await plan(s,'note','A1:A6');
  assert.equal(clear.commands.length,4);batch(s,clear.commands);
  assert.equal(current(s).reviewConversations.length,1);s.close();
});

test('V047 remove only selected external relationships, retain shared targets, styles, strings and undo',async()=>{
  const s=blank('links.xlsx',options),shared='https://example.org/shared',unique='https://example.org/unique';
  batch(s,[grid('A25',[['QA.csv'],['QB.csv'],['Other']]),link('A25',shared),link('A26',unique),link('A27',shared),
    {kind:'sheet.setRangeStyle',sheetId:sheet,range:'A25:A26',style:{font:{bold:true}}}]);
  const refs=['A25','A26','A27'],body=cells(s,refs),original=links(s);
  const deletion=await plan(s,'hyperlink','A25:A26');
  assert.equal(deletion.commands.length,2);assert.deepEqual(links(s),original);
  batch(s,deletion.commands);
  roundtrip(s,(book,parts)=>{
    assert.deepEqual(cells(book,refs),body);
    assert.deepEqual(links(book),[['A27',shared,'Example']]);
    if(parts){
      const rels=Buffer.from(parts['xl/worksheets/_rels/sheet1.xml.rels']).toString();
      assert.ok(rels.includes(shared));assert.ok(!rels.includes(unique));
    }
  });
  s.undo();assert.deepEqual(links(s),original);s.close();
});

test('V047 splitting a rectangular link leaves unselected cells navigable, including after save',async()=>{
  const s=blank('partial.xlsx',options),url='https://example.org/region';
  s.apply(link('A1:C3',url));
  const deletion=await plan(s,'hyperlink','B2');
  assert.equal(deletion.commands.length,5);
  batch(s,deletion.commands);
  roundtrip(s,book=>assert.deepEqual(links(book),['A1:C1','A2','C2','A3:C3'].map(ref=>[ref,url,'Example'])));
  s.undo();assert.deepEqual(links(s),[['A1:C3',url,'Example']]);s.close();
});

test('V046 V047 walk multiple object pages, detect stale snapshots and leave unrelated links intact',async()=>{
  const s=blank('links.xlsx',options);
  batch(s,Array.from({length:102},(_,i)=>link('B'+(i+1),'https://example.org/'+i)));
  s.apply(newNote('B102','Later page'));
  const snap=await snapshot(s);
  assert.equal(snap.objects.length,103);
  const erase=removeAnnotations('hyperlink',snap,sheet,['B102'],zh);
  assert.equal(erase.commands.length,1);assert.equal(erase.commands[0].range,'B102');
  const notes=removeAnnotations('note',snap,sheet,['B102'],zh);
  batch(s,notes.commands);assert.equal(links(s).length,102);
  await assert.rejects(()=>read(s)({view:'xlsx-agent-ast',expected:snap.expected,selector:{scope:'sheet',sheetId:sheet}}),
    {code:'XLSX_STALE_REVISION'});
  s.close();
});

if(process.argv[2])test('V029 V046 V047 compare original local External results and saved package parts',async()=>{
  const get=name=>open(name+'.xlsx',readFileSync(join(process.argv[2],name+'.xlsx')),options);
  const base=get('b46'),expected=get('comment'),after=get('b46'),beforeLinks=get('r27'),afterLinks=get('r47');
  const add=await insertNotes(read(base),await snapshot(base),sheet,'A2:A5','H2:H5',false,'Local',zh);
  assert.equal(add.commands.length,4);
  batch(base,add.commands);roundtrip(base,book=>assert.deepEqual(notes(book),notes(expected)));
  batch(expected,(await plan(expected,'note','A2:A5')).commands);
  roundtrip(expected,(book,parts)=>{
    assert.deepEqual(notes(book),notes(after));assert.equal(notes(book).length,0);
    for(const ref of ['A2','A3','A4','A5','H2','H3','H4','H5'])assert.equal(value(book,ref),value(after,ref));
    if(parts)assert.equal(Object.keys(parts).filter(path=>/^xl\/comments.*\.xml$/iu.test(path)).length,0);
  });
  const refs=['A25','A26'],body=cells(beforeLinks,refs);
  const erase=await plan(beforeLinks,'hyperlink','A25:A26');assert.equal(erase.commands.length,2);
  batch(beforeLinks,erase.commands);
  roundtrip(beforeLinks,(book,parts)=>{
    assert.deepEqual(links(book),links(afterLinks));assert.equal(links(book).length,0);
    assert.deepEqual(cells(book,refs),body);
    for(const ref of refs)assert.equal(value(book,ref),value(afterLinks,ref));
    if(parts)assert.ok(!Buffer.from(parts['xl/worksheets/_rels/sheet1.xml.rels']??[]).toString().includes('/hyperlink'));
  });
  for(const s of [base,expected,after,beforeLinks,afterLinks])s.close();
});

if(process.env.XLSX_TEST_CHROME)test('V029 V046 V047 range picker, preview, cancel and confirm in both dialog sizes',async()=>{
  const {checkDialogs}=await import('./xlsx-sheet-dialog.mjs');
  await checkDialogs('sheet-annotation-tools',run);
});
async function run(){
 try{
  const zh={app:{language:'zh-CN',act:f=>f(),tr:k=>k==='confirm'?'确认':'取消'},label:([cn])=>cn};
  const selection={sheet:'s0',cell:'A2',range:'A2:A5'};
  const updates=[];
  const read=async req=>{
    if(req.view==='xlsx-agent-ast')return {astStamp:['doc',1,'env',0],xlsx:{sheet:{id:'s0'},items:[
      {kind:'note',reference:'A3',id:'C3',text:'Existing'},{kind:'note',reference:'A6',id:'C6',text:'Outside'},
      {kind:'hyperlink',reference:'A2',target:'https://example.org'},{kind:'hyperlink',reference:'C2',target:'https://example.org'}
    ]}};
    return {content:{cells:['A-note1','A-note2',null,'A-note4'].map((text,i)=>({row:2+i,column:req.range.startsWith('H')?8:2,
      content:text?{kind:'inlineString',value:{text}}:{kind:'blank'}}))}};
  };
  let restored=0;
  const menu=tools.sheetAnnotationTools(zh,()=>selection,read,async c=>updates.push(c),
    callback=>{callback('$H$2:$H$5');return ()=>restored++});
  const pause=(n=20)=>new Promise(r=>setTimeout(r,n)),dialog=()=>document.querySelector('dialog[open]');
  const check=(ok,why)=>{if(!ok)throw Error(why)};
  const press=k=>dialog().querySelector('button[aria-label="'+k+'"]').click();
  const open=async i=>{menu[i].run();await pause(150);const d=dialog();check(d&&d.scrollWidth<=d.clientWidth,'overflow '+i)};
  const enter=async (k,v)=>{const e=dialog().querySelector('[aria-label="'+k+'"]');e.value=v;e.dispatchEvent(new Event('input',{bubbles:true}));await pause(120)};
  const finish=async ok=>{press(ok?'确认':'取消');await pause();check(!dialog(),'dialog not closed')};
  await open(0);
  press('从网格选择 · 选择一列，作为批注内容');await pause();
  const picker=document.querySelector('.sheet-setup-picker');
  check(!dialog()&&picker.querySelector('input').value==='H2:H5','range picker');
  picker.querySelector('button[aria-label="确认"]').click();await pause(150);
  check(restored===1&&dialog().innerText.includes('保留已有批注')&&dialog().innerText.includes('跳过空值'),'preview');
  await enter('已有批注','replace');
  check(dialog().innerText.includes('替换批注')&&dialog().innerText.includes('3 / 4'),'replace');
  await enter('目标列','A2:B5');check(dialog().querySelector('.primary-button').disabled,'column guard');
  await enter('目标列','A2:A5');await finish(true);
  check(updates.length===1&&updates[0].length===3&&updates[0][1].noteId==='C3','insert');
  for(const i of [1,2]){
    await open(i);check(dialog().innerText.includes(i===1?'确认删除选区中的批注？':'确认删除选区中的超链接？'),'confirmation');
    await finish(false);check(updates.length===i,'cancel');
    await open(i);await finish(true);
    check(updates[i].length===1&&updates[i][0].kind===(i===1?'sheet.deleteComment':'sheet.deleteHyperlink'),'delete');
  }
  document.body.innerText='UI_OK';
 }catch(e){document.body.innerText='UI_ERROR '+e.stack}
}
