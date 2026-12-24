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
import {resolve,join} from 'node:path';
import {unzipSync,zipSync} from 'fflate';
const { createEmptyXlsxDocumentSession: blank,createXlsxDocumentSession: open } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
const { sheetObjectRemoval,objectRemovalPlan } = await installed('growth.document.xlsx/dist/ui/sheet-object-removal.js');

const root=resolve(process.argv[2]??resolve(process.env.MOKREW_TEST1_DIR ?? '../../test_echo_code/test1', '__echoink_document_fixtures__/xlsx'));
const fixture=name=>readFileSync(join(root,name));
const source=fixture('xlsx-97-native-worksheet-images.xlsx');
const media=fixture('xlsx-97-new-cell.png').toString('base64');
const sheetId='workbook:sheet:1',options={preview:false};
const current=s=>s.ast().worksheets.get(sheetId);
const read=(s,ranges=['A1:Z50'],expected)=>s.readWorkbookView({view:'sheet-removable-objects',sheetId,ranges,expected});
const selection=(snapshot,filter=()=>true,clear)=>objectRemovalPlan(sheetId,snapshot,
  new Set(snapshot.items.filter(filter).map(item=>item.id)),clear);
const batch=(s,commands)=>s.apply({kind:'document.batch',commands});
const layout=s=>current(s).drawings.map(({name,kind,tree,anchor})=>({name,kind,text:tree?.text,anchor}));
const images=parts=>Object.keys(parts).filter(path=>/^xl\/media\/.+\.(?:png|jpe?g|gif)$/iu.test(path));
const applyPictures=(s,ranges)=>batch(s,selection(read(s,ranges),item=>item.category==='cellImage'||item.category==='picture').commands);
const picture=(cell,alt)=>({kind:'sheet.insertCellImage',sheetId,cell,alt,mimeType:'image/png',dataBase64:media});
const first='xl/media/station-reference-floating.png',second='xl/media/station-reference-cell.png';
function roundtrip(s,check){
  check(s);
  for(const mode of ['incremental','full']){
    const {bytes,report}=s.compile({mode});
    if(mode==='incremental')assert.deepEqual(report.unplanned,[]);
    const saved=open('roundtrip.xlsx',bytes,options);
    try{check(saved,unzipSync(bytes))}finally{saved.close()}
  }
}

test('V048 selection previews do not modify anchors, deletion respects shared floating relationships and undo',()=>{
  assert.equal(sheetObjectRemoval({label:([zh])=>zh}).label,'删除图片、文本框及其他对象');
  const s=open('shared.xlsx',source,options),original=layout(s);
  const snapshot=read(s,['D5','B2:D5','C13']);
  assert.deepEqual(snapshot.items.map(x=>x.category),['picture','shape','cellImage']);
  const plan=selection(snapshot,item=>item.category==='picture');
  assert.deepEqual([plan.count,plan.media],[1,1]);
  assert.deepEqual(layout(s),original);assert.deepEqual(Buffer.from(s.serialize()),source);
  batch(s,plan.commands);
  assert.throws(()=>read(s,['D5'],snapshot.expected),{code:'XLSX_STALE_REVISION'});
  roundtrip(s,(book,parts)=>{
    assert.deepEqual(layout(book),original.slice(1));
    const remaining=current(book).drawings[0];
    assert.equal(remaining.resourcePartPath,first);assert.equal(remaining.resourceDiagnostic,undefined);
    if(parts)assert.deepEqual(images(parts).sort(),[first,second].sort());
  });
  s.undo();assert.deepEqual(layout(s),original);s.close();
});

test('V048 picture-only removal, shared image resources, original scalar fallback and retained shape',()=>{
  const s=open('pictures.xlsx',source,options);
  const original=layout(s);
  const plan=selection(read(s),item=>item.category==='cellImage'||item.category==='picture');
  assert.deepEqual([plan.count,plan.media],[3,2]);
  batch(s,plan.commands);
  roundtrip(s,(book,parts)=>{
    assert.deepEqual(layout(book),original.slice(2));
    const old=current(book).cells.find(c=>c.reference==='B2');
    assert.equal(old.metadata?.richValue?.localImage,undefined);assert.equal(old.content.code,'#VALUE!');
    assert.equal(old.styleIndex,3);
    if(parts)assert.deepEqual(images(parts),[]);
  });
  if(process.argv[3]){
    const result=readFileSync(join(process.argv[3],'r48.xlsx'));
    const external=open('r48.xlsx',result,options);
    assert.deepEqual(layout(s).map(({name,kind,text})=>[name,kind,text]),layout(external).map(({name,kind,text})=>[name,kind,text]));
    assert.deepEqual(images(unzipSync(result)),[]);
    assert.equal(current(external).cells.find(c=>c.reference==='B2').content.code,'#VALUE!');
    external.close();
  }
  s.undo();assert.deepEqual(layout(s),original);assert.equal(read(s).items.length,4);s.close();
});

test('V048 retained cell image gets remapped after earlier slot removal, clear fallback by explicit choice only',()=>{
  const s=blank('in-cell.xlsx',options);
  batch(s,[picture('B2','Before'),picture('B3','After')]);
  const item=read(s,['B3']).items[0];
  const plan=selection(read(s,['B2']),undefined,true);
  assert.equal(plan.commands[1].kind,'sheet.setCell');
  batch(s,plan.commands);
  roundtrip(s,(book,parts)=>{
    assert.deepEqual(read(book).items,[item]);
    const old=current(book).cells.find(c=>c.reference==='B2');
    assert.ok(!old||old.content.kind==='blank');
    assert.equal(current(book).cells.find(c=>c.reference==='B3').metadata.richValue.localImage.alt,'After');
    if(parts)assert.deepEqual(images(parts),[item.media]);
  });
  s.close();
});

test('V048 deleting a floating picture cannot orphan media still referenced by another part',()=>{
  const parts=unzipSync(source);
  const path='xl/richData/_rels/station-images.xml.rels';
  parts[path]=Buffer.from(Buffer.from(parts[path]).toString().replace('station-reference-cell.png','station-reference-floating.png'));
  delete parts[second];
  const types='[Content_Types].xml';
  parts[types]=Buffer.from(Buffer.from(parts[types]).toString().replace(/<Override[^>]+station-reference-cell\.png[^>]*\/>/u,''));
  const s=open('shared.xlsx',zipSync(parts),options);
  assert.equal(read(s).items.find(i=>i.category==='cellImage').media,first);
  applyPictures(s,['D5:G5']);
  roundtrip(s,(book,parts)=>{
    assert.equal(read(book).items.find(i=>i.category==='cellImage').media,first);
    if(parts)assert.deepEqual(images(parts),[first]);
  });
  applyPictures(s,['B2']);roundtrip(s,(book,parts)=>{if(parts)assert.deepEqual(images(parts),[])});
  s.close();
});

test('V048 distinguish ordinary shapes and text boxes, skip embedded object and preserve its package',()=>{
  const s=blank('shapes.xlsx',options);
  const make=(geometry,name,column)=>({kind:'sheet.addShape',sheetId,geometry,name,text:name,
    anchor:{kind:'oneCell',from:{row:4,column},width:90,height:32}});
  const previewBase64='iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=';
  const attachment={kind:'sheet.addFileAttachment',sheetId,cell:'B7',fileName:'plain.txt',
    dataBase64:Buffer.from('Local test attachment').toString('base64'),previewBase64};
  batch(s,[make('rect','Shape',1),make('textBox','Label',2),make('verticalTextBox','Vertical',26),attachment]);
  const parts=unzipSync(s.serialize());
  const item=Object.keys(parts).find(p=>p.startsWith('xl/embeddings/')&&p.endsWith('.bin'));
  assert.ok(item);
  const snapshot=read(s,['A1:C10']);
  assert.deepEqual(snapshot.items.map(x=>x.category),['shape','textbox','attachment']);
  assert.equal(snapshot.items[2].protected,undefined);
  assert.equal(selection(snapshot,item=>item.category!=='attachment').count,2);
  const plan=selection(snapshot,item=>item.category==='textbox');
  assert.equal(plan.count,1);batch(s,plan.commands);
  roundtrip(s,(book,saved)=>{
    assert.deepEqual(read(book).items.map(x=>x.category),['shape','textbox','attachment']);
    assert.equal(read(book).items[1].name,'Vertical');
    if(saved)assert.deepEqual(saved[item],parts[item]);
  });
  s.undo();assert.equal(read(s).items.length,4);s.close();
});

const sheetXml='xl/worksheets/sheet1.xml',sheetRels='xl/worksheets/_rels/sheet1.xml.rels';
const attachment=(cell,name)=>({kind:'sheet.addFileAttachment',sheetId,cell,fileName:name,
  dataBase64:Buffer.from('Test attachment '+name).toString('base64'),previewBase64:media});
function attachmentFile(count=1){
  const s=blank('attachments.xlsx',options);
  s.apply(attachment('B7','First.txt'));
  if(count>1)s.apply(attachment('C14','Second.txt'));
  const parts=unzipSync(s.serialize());s.close();
  // Keep the historical two-image-edge fixture for deletion compatibility.
  // New attachments reference the icon from DrawingML only.
  let index=0;
  replaceXml(parts,sheetXml,xml=>xml.replace(/<objectPr /gu,()=>'<objectPr r:id="rIdImage'+(index++||'')+'" '));
  assert.equal(index,count);
  const images=Buffer.from(parts['xl/drawings/_rels/drawing1.xml.rels']).toString().match(/<Relationship Id="rIdImage[^>]+\/>/gu);
  assert.equal(images.length,count);
  replaceXml(parts,sheetRels,xml=>xml.replace('</Relationships>',images.join('')+'</Relationships>'));
  return zipSync(parts);
}
function replaceXml(parts,name,replace){
  const xml=Buffer.from(parts[name]).toString(),next=replace(xml);
  assert.notEqual(next,xml,name);parts[name]=Buffer.from(next);
}
const removeAttachment=s=>batch(s,selection(read(s,['B7']),x=>x.category==='attachment').commands);
const rawDelete=(s,flag)=>s.apply({kind:'sheet.deleteDrawing',sheetId,drawingId:current(s).drawings[0].id,
  ...(flag!==undefined&&{deleteAttachment:flag})});

test('V048 explicit Package removal drops both image edges, payload and empty drawing, undo restores exact resources',()=>{
  const bytes=attachmentFile(),parts=unzipSync(bytes),s=open('package.xlsx',bytes,options);
  const [item]=read(s).items;
  assert.equal(item.category,'attachment');
  const drawing=current(s).drawings[0];
  assert.throws(()=>rawDelete(s),/明确勾选/u);
  assert.throws(()=>rawDelete(s,'true'),/明确勾选/u);
  assert.throws(()=>s.readWorkbookView({view:'sheet-picture-source',sheetId,drawingId:item.id}));
  assert.equal(selection(read(s,['A1:A8'])).count,0);
  assert.deepEqual(selection(read(s)).commands,[{kind:'sheet.deleteDrawing',sheetId,drawingId:item.id,deleteAttachment:true}]);
  const confirmed={kind:'sheet.deleteDrawing',sheetId,drawingId:item.id,commandVersion:1,requires:['argumentProfiles'],
    argumentProfile:'deleteAttachment=true,drawingId=string,sheetId=string',deleteAttachment:true};
  assert.throws(()=>s.apply({...confirmed,deleteAttachment:false}));
  s.apply(confirmed);
  roundtrip(s,(book,saved)=>{
    assert.equal(read(book).items.length,0);assert.equal(current(book).drawings.length,0);
    if(!saved)return;
    for(const part of [drawing.attachmentPartPath,drawing.resourcePartPath,drawing.drawingPartPath]){
      assert.equal(saved[part],undefined);assert.ok(!Buffer.from(saved['[Content_Types].xml']).toString().includes(part));
    }
    assert.doesNotMatch(Buffer.from(saved[sheetXml]).toString(),/oleObject|<drawing/u);
    assert.doesNotMatch(Buffer.from(saved[sheetRels]??[]).toString(),/<Relationship\s/u);
  });
  s.undo();
  roundtrip(s,(book,saved)=>{
    assert.deepEqual(read(book).items,[item]);
    if(saved)for(const name of [drawing.attachmentPartPath,drawing.resourcePartPath])assert.deepEqual(saved[name],parts[name]);
  });
  s.close();
});

test('V048 sharing a Package or its icon preserves the other attachment and its relationships through both saves',()=>{
  const parts=unzipSync(attachmentFile(2));
  const payload='xl/embeddings/oleObject1.bin',other='xl/embeddings/oleObject2.bin';
  replaceXml(parts,sheetRels,xml=>xml.replace('oleObject2.bin','oleObject1.bin'));
  for(const path of [sheetRels,'xl/drawings/_rels/drawing1.xml.rels'])
    replaceXml(parts,path,xml=>xml.replace('image2.png','image1.png'));
  delete parts[other];delete parts['xl/media/image2.png'];
  replaceXml(parts,'[Content_Types].xml',xml=>xml.replace(/<Override[^>]+oleObject2\.bin[^>]*\/>/u,''));
  replaceXml(parts,'[Content_Types].xml',xml=>xml.replace(/<Override[^>]+image2\.png[^>]*\/>/u,''));
  const s=open('shared-payload.xlsx',zipSync(parts),options);
  const [first,second]=read(s).items;
  assert.equal(first.media,second.media);
  removeAttachment(s);
  roundtrip(s,(book,saved)=>{
    assert.deepEqual(read(book).items,[second]);
    assert.equal(current(book).drawings[0].attachmentPartPath,payload);
    if(saved){
      assert.deepEqual(saved[payload],parts[payload]);assert.deepEqual(saved[second.media],parts[second.media]);
      assert.doesNotMatch(Buffer.from(saved[sheetRels]).toString(),/rIdAttachment1/u);
      assert.match(Buffer.from(saved[sheetRels]).toString(),/rIdAttachment2/u);
    }
  });
  batch(s,selection(read(s)).commands);
  roundtrip(s,(book,saved)=>{if(saved){assert.equal(saved[payload],undefined);assert.deepEqual(images(saved),[])}});
  s.undo();s.undo();assert.deepEqual(read(s).items,[first,second]);s.close();
});

test('V048 two independent anchors may reuse the exact same package and image relationship IDs',()=>{
  const parts=unzipSync(attachmentFile(2));
  const payload='xl/embeddings/oleObject1.bin';
  replaceXml(parts,sheetXml,xml=>xml.replace('rIdAttachment2','rIdAttachment1').replace('rIdImage1','rIdImage'));
  replaceXml(parts,'xl/drawings/drawing1.xml',xml=>xml.replace('rIdImage1','rIdImage'));
  for(const path of [sheetRels,'xl/drawings/_rels/drawing1.xml.rels'])
    replaceXml(parts,path,xml=>xml.replace(/<Relationship Id="(?:rIdAttachment2|rIdImage1)"[^>]+\/>/gu,''));
  delete parts['xl/embeddings/oleObject2.bin'];delete parts['xl/media/image2.png'];
  replaceXml(parts,'[Content_Types].xml',xml=>xml.replace(/<Override[^>]+(?:oleObject2\.bin|image2\.png)[^>]*\/>/gu,''));
  const s=open('shared-relationships.xlsx',zipSync(parts),options);
  const [first,second]=read(s).items;
  assert.equal(first.category,'attachment');assert.equal(first.media,second.media);
  removeAttachment(s);
  roundtrip(s,(book,saved)=>{
    assert.deepEqual(read(book).items,[second]);
    if(saved){
      assert.deepEqual(saved[payload],parts[payload]);assert.deepEqual(saved[first.media],parts[first.media]);
      assert.match(Buffer.from(saved[sheetRels]).toString(),/rIdAttachment1/u);
    }
  });
  s.undo();assert.deepEqual(read(s).items,[first,second]);s.close();
});

test('V048 no deletion for unknown, linked, ambiguous, misbound or protected OLE records and native controls',()=>{
  const bytes=attachmentFile();
  for(const [part,change] of [
    [sheetXml,xml=>xml.replace('progId="Package"','progId="Other.Application"')],
    [sheetRels,xml=>xml.replace('Target="../embeddings/oleObject1.bin"','TargetMode="External" Target="file:///unavailable.bin"')],
    [sheetXml,xml=>xml.replace('progId="Package"','progId="Package" link="external"')],
    [sheetXml,xml=>xml.replace(/<oleObject [\s\S]+?<\/oleObject>/u,'$&$&')],
    [sheetXml,xml=>xml.replace('r:id="rIdImage"','r:id="rIdDrawing1"')],
    [sheetXml,xml=>xml.replace('<drawing ','<sheetProtection sheet="1" objects="1"/><drawing ')],
    ['[Content_Types].xml',xml=>xml.replace('application/vnd.openxmlformats-officedocument.oleObject','application/octet-stream')],
  ]){
    const parts=unzipSync(bytes);replaceXml(parts,part,change);
    const specimen=zipSync(parts),s=open('opaque.xlsx',specimen,options);
    assert.ok(read(s).items[0].protected,part);assert.equal(selection(read(s)).count,0);
    assert.throws(()=>rawDelete(s,true));assert.deepEqual(Buffer.from(s.serialize()),Buffer.from(specimen));s.close();
  }
  const s=blank('control.xlsx',options);
  s.apply({kind:'sheet.addFormCheckbox',sheetId,cell:'B7',name:'Control'});
  const before=layout(s);
  assert.equal(selection(read(s)).count,0);assert.throws(()=>rawDelete(s,true));
  assert.throws(()=>rawDelete(s));assert.deepEqual(layout(s),before);s.close();
});

if(process.env.XLSX_TEST_CHROME)test('V048 browser filters and individual anchors, protected OLE, cancel and submit',async()=>{
  const {checkDialogs}=await import('./xlsx-sheet-dialog.mjs');
  await checkDialogs('sheet-object-removal',run);
});
async function run(){
  try{
    const app={act:f=>f(),tr:k=>k==='confirm'?'确认':'取消'};
    const snapshot={expected:{id:'doc',generation:1},items:[
      {id:'a',category:'picture',name:'One',cell:'D5',media:'survey.png'},
      {id:'b',category:'picture',name:'Two',cell:'G5',media:'survey.png'},
      {id:'c',category:'cellImage',name:'Three',cell:'B2',media:'cell.png',clearFallback:true},
      {id:'d',category:'shape',name:'Shape',cell:'C13'},
      {id:'e',category:'textbox',name:'Text',cell:'A4'},
      {id:'f',category:'ole',name:'Embedded',cell:'A7',protected:'embedded'},
      {id:'g',category:'attachment',name:'Local',cell:'B7'},
    ]};
    const updates=[];
    const action=tools.sheetObjectRemoval({app,label:([zh])=>zh},()=>({sheet:'s1',range:'A1:Z50'}),async()=>snapshot,async c=>updates.push(c));
    const dialog=()=>document.querySelector('dialog[open]'),pause=()=>new Promise(r=>setTimeout(r,20));
    const check=(ok,why)=>{if(!ok)throw Error(why)};
    const control=key=>dialog().querySelector('[aria-label^="'+key+'"]');
    const quick=tools.sheetObjectRemoval({app,label:([zh])=>zh},()=>({sheet:'s1',range:'A1:Z50'}),async()=>snapshot,async c=>updates.push(c),'pictures-and-text');
    check(quick.label==='删除图片及文本框','clear entry');
    await quick.run();await pause();
    check(!control('形状').checked&&control('文本框').checked&&control('图片').checked&&control('OLE').disabled,'clear preset');
    check(dialog().scrollWidth<=dialog().clientWidth,'overflow');
    check(control('OLE').disabled&&control('A7').disabled,'embedded');
    check(!control('本地附件').checked&&!control('B7').checked,'opt in only');
    control('取消').click();await pause();
    check(!dialog()&&!updates.length,'cancel');
    await action.run();await pause();
    check(control('形状').checked&&!control('B7').checked,'all preset excludes attachments');
    control('形状').click();control('文本框').click();
    check(dialog().innerText.includes('3 / 7')&&dialog().innerText.includes('图片资源 2'),'filters');
    control('G5').click();check(control('图片').indeterminate,'partial checkbox');
    control('同时清除').click();control('确认').click();await pause();
    check(!dialog()&&updates.length===1&&updates[0].length===3&&updates[0][0].drawingId==='a'&&updates[0][2].kind==='sheet.setCell','submit');
    await quick.run();await pause();
    control('图片').click();control('文本框').click();check(control('确认').disabled,'nothing selected');
    control('本地附件').click();check(control('B7').checked&&!control('A7').checked,'attachment group');
    control('确认').click();await pause();
    check(updates[1].length===1&&updates[1][0].drawingId==='g'&&updates[1][0].deleteAttachment===true,'confirmed attachment');
    document.body.innerText='UI_OK';
  }catch(e){document.body.innerText='UI_ERROR '+e.stack}
}
