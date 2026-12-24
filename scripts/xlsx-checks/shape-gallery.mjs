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
import { test } from 'node:test';
import { strict as assert } from 'node:assert';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { installed, documentCheck } from '../document-check.mjs';
import { createXlsxDocumentSession as open } from '../xlsx-session.mjs';

test('Serialize the full shape gallery, custom handles and individual text fills', async () => {
  const { worksheetShapeTiles } = await installed('xlsx-shared/dist/worksheet-shapes.js');
  const file='xlsx-106-native-worksheet-shapes-and-text.xlsx';
  const { fixtures:fixture, output:out }=documentCheck('xlsx','shape-gallery');
  const doc=open(file,readFileSync(join(fixture,file)));
  const source=d=>d.readWorkbookView({view:'workbench'}).workbook.sheets[0];
  const sheetId=source(doc).id;
  assert.equal(source(doc).drawings.length,0);
  assert.equal(worksheetShapeTiles.length,161);
  const seen=[];
  for (let offset=0;offset<161;offset+=14){
   const commands=worksheetShapeTiles.slice(offset,offset+14).map(({geometry,index,marker,label},i)=>{
     const anchor={kind:'oneCell',from:{row:4+Math.floor((offset+i)/7)*5,column:1+(offset+i)%7*3},width:118,height:72};
     return {kind:'sheet.addShape',sheetId,geometry,anchor,name:index+' '+label,
       ...(marker?{marker}:{}),...(geometry.endsWith('extBox')?{text:'本机文本'}:{})};
   });
   doc.apply({kind:'document.batch',commands});
   assert.equal(source(doc).drawings.length,offset+commands.length);
  }
  const inspect=session=>{
   const drawings=source(session).drawings;
   assert.equal(drawings.length,161);
   return worksheetShapeTiles.map(({geometry,index,marker,label})=>{
    const {name,tree,anchor}=drawings[index-1];
    assert.equal(name,index+' '+label);
    assert.equal(anchor.width,118);
    if (['freeform','curve','scribble'].includes(geometry))assert(tree.custom?.paths?.[0]?.d,index+' path');
    else if (geometry.endsWith('extBox')){
     assert(tree.textBox);assert.equal(!!tree.vertical,geometry==='verticalTextBox');assert.equal(tree.text,'本机文本');
    } else assert.equal(tree.shape,geometry,index+' '+label);
    if (marker) {assert.equal(tree.storage,'cxnSp');assert.equal(tree.marker??'line',marker)}
    return {index,label,geometry,anchor,marker:tree.marker,storage:tree.storage,path:tree.custom?.paths?.[0]?.d};
   });
  };
  seen.push(...inspect(doc));
  doc.undo();assert.equal(source(doc).drawings.length,154);doc.redo();
  for (const mode of ['incremental','full']){
   const bytes=doc.compile({mode}).bytes;
   const again=open(file,bytes);
   assert.deepEqual(inspect(again),seen);
   again.close();
   writeFileSync(join(out,mode+'.xlsx'),bytes);
  }
  writeFileSync(join(out,'presets.json'),JSON.stringify(seen,null,1)+'\n');
  console.log('161 presets, undo/redo and both compilers OK');
  const drawings=()=>source(doc).drawings;
  const layer=drawings().slice(12,15);
  const refs=layer.map(o=>o.id);
  const first=()=>drawings().find(d=>d.id===refs[0]);
  const style=(id,appearance)=>doc.apply({kind:'sheet.setDrawingAppearance',sheetId,drawingId:id,appearance});
  for (const [order,at] of [['up',13],['top',160],['down',159],['bottom',0]]) {
    style(refs[0],{order});
    assert.equal(drawings()[at].id,refs[0]);
    const copy=open(file,doc.save());
    assert.equal(source(copy).drawings[at].id,refs[0]);
    copy.close();
  }
  style(refs[0],{fill:'#ABC123',opacity:.55,stroke:'#AB3456',lineWidth:3,dash:'dot',flipH:true,flipV:true});
  assert.equal(first().tree.fill,'#ABC123');
  assert.equal(first().tree.opacity,55000);
  assert.equal(first().tree.transform.flipX,true);
  assert.equal(first().tree.transform.flipY,true);
  style(refs[0],{hidden:true});assert(source(doc).hiddenDrawings.some(d=>d.id===refs[0]));doc.undo();assert(first());
  style(refs[0],{geometry:'star10'});assert.equal(first().tree.shape,'star10');
  style(refs[0],{geometry:'freeform',points:[{x:0,y:0},{x:92,y:6},{x:62,y:100}]});
  assert(first().tree.custom.paths[0].d);
  const group=ids=>doc.apply({kind:'sheet.groupDrawings',drawingIds:ids,sheetId});
  group(refs);
  const grouped=drawings().find(d=>d.kind==='group');
  assert.equal(grouped.tree.children.length,3);assert.equal(drawings().length,159);
  const groupedCopy=open(file,doc.save());assert.equal(source(groupedCopy).drawings[0].tree.children.length,3);groupedCopy.close();
  group([grouped.id]);assert.equal(drawings().length,161);
  for(const prior of layer) {
    const current=drawings().find(d=>d.id===prior.id);
    assert.equal(current.anchor.from.column,prior.anchor.from.column);
    assert.equal(current.anchor.from.row,prior.anchor.from.row);
    assert.ok(Math.abs(current.anchor.width-prior.anchor.width)<.01);
  }
  const box=drawings().find(d=>d.tree.textBox);
  style(box.id,{text:{bold:true,italic:true,underline:true,strike:true,color:'#aabbcc',font:'Arial',size:15,
      outline:{color:'#880000',width:2,dash:'dot'},align:'ctr',valign:'b',indent:9}});
  const saved=doc.save(),again=open(file,saved);
  const objects=source(again).drawings;
  const formatted=objects.find(d=>d.id===box.id);
  const p=formatted.tree.paragraphs[0];
  assert.equal(p.alignment,'ctr');assert.equal(p.indent,9);assert.equal(formatted.tree.valign,'b');
  const run=p.runs[0];assert(run.italic&&run.bold&&run.underline&&run.strike);
  assert.equal(run.fontSize,15);assert.equal(run.color,'#AABBCC');assert.equal(run.outline,'#880000');
  assert.equal(formatted.tree.text,box.tree.text);
  assert.deepEqual(formatted.anchor,box.anchor);
  assert(objects.find(d=>d.id===refs[0]).tree.custom.paths[0].d);
  writeFileSync(join(out,'styled.xlsx'),saved);
  writeFileSync(join(out,'objects.json'),JSON.stringify({grouped,box:formatted,shape:first()},null,2)+'\n');
  console.log('drawing order, group/ungroup, appearance, custom vertices and text OK');
  again.close();
  const png='iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=';
  const selection={start:1,end:3};
  for(const tile of [false,true]){
    style(box.id,{text:{range:selection,paint:{kind:'image',mimeType:'image/png',dataBase64:png,tile}}});
    const copy=open(file,doc.save());
    const loaded=source(copy).drawings.find(d=>d.id===box.id);
    assert.equal(loaded.kind,'shape');
    const parts=loaded.tree.paragraphs[0].runs;
    assert.deepEqual(parts.map(r=>r.text),['本','机文','本']);
    assert.equal(parts[1].paint.src,'data:image/png;base64,'+png);
    assert.equal(parts[1].paint.tile,tile);
    assert.equal(parts[0].color,'#AABBCC');
    assert.equal(parts[2].outline,'#880000');
    copy.close();
    doc.undo();
  }
  console.log('range, image and tile fill OK');
  doc.close();

});
