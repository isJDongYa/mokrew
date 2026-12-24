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
import assert from 'node:assert/strict';
import {strToU8,unzipSync} from 'fflate';
import {writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {act,roundtrip,main,nodes,at,attr,tree,record,sample,xml,pack,out,w,w14,mc,scene,append} from './fixture.mjs';
const wp='http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const wp14='http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing';
const shape='http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const rows=[];
const version=(p,k='textId')=>attr(p,k,w14)?.value;
const stamp=(n,k='editId')=>attr(n,k,wp14)?.value;
const input=scene('<w:p w14:paraId="11DDEEFF" w14:textId="1A2BCD11" z:textId="legacy"><w:r><w:t>Temperature</w:t></w:r></w:p>'+
  '<w:p w14:paraId="01FF1329" w14:textId="012345BC"><w:r><w:t>Tank</w:t></w:r></w:p>');
writeFileSync(join(out,'paragraph-input.docx'),input);
for(const mode of ['typing','replacement','font','align','format-then-type','multiline']){
  rows.push(roundtrip('paragraph-'+mode,input,s=>{
    const paragraphId=s.ast().word.blocks[0].id;
    const edit=text=>({kind:'word.editTextSelection',paragraphId,startOffset:2,endOffset:2,text});
    const format={kind:'word.setRunFormat',paragraphId,startOffset:1,endOffset:4,format:{bold:true}};
    const ops={
      typing:edit('测'),replacement:{kind:'word.setParagraph',paragraphId,runs:[{text:'Reading'}]},
      font:format,align:{kind:'word.setParagraphFormat',paragraphId,paragraphFormat:{alignment:'center'}},
      'format-then-type':{kind:'document.batch',commands:[format,edit('测')]},multiline:edit('＋\n修订'),
    };
    const initial=tree(s.ast());act(s,ops[mode]);
    assert.equal(version(at(initial,'p',w)),'1A2BCD11');
    return {mode,paragraphId};
  },ast=>{
    const [p,peer]=nodes(tree(ast),'p',w);
    assert.equal(version(p,'paraId'),'11DDEEFF');
    assert.equal(version(peer,'paraId'),'01FF1329');
    assert.equal(version(peer),'012345BC');
    const id=version(p);
    assert.match(id,/^[0-9A-F]{8}$/u);
    assert.ok(parseInt(id,16)>0&&parseInt(id,16)<0x80000000);
    assert.equal(attr(p,'textId','urn:foreign').value,'legacy');
    const text=ast.word.blocks[0].text;
    assert.equal(text==='Temperature',['font','align'].includes(mode));
    assert.equal(id==='1A2BCD11',text==='Temperature');
    return {text,id,peer:version(peer)};
  }));
}
const diagram=sample('docx-94-canal-shift-smartart-hierarchy.docx');
rows.push(roundtrip('native-inline',diagram,s=>append(s),ast=>{
  const entry=at(tree(ast),'inline',wp);
  assert.equal(stamp(entry,'anchorId'),'5F72E756');assert.equal(stamp(entry),'67EE949F');
  return {anchorId:stamp(entry,'anchorId'),editId:stamp(entry)};
}));
const boxes=sample('docx-71-spillway-textbox-dispatch.docx');
const raw=xml(boxes),drawing=raw.match(/<w:drawing>[\s\S]*?<\/w:drawing>/gu).at(-1);
const changed=drawing.replace('<wp:inline>','<wp:inline wp14:anchorId="4195A01F" wp14:editId="612BCC77">')
  .replace('<w:p><w:r><w:t>Watcher','<w:p w14:paraId="1234EF01" w14:textId="25CEA278"><w:r><w:t>Watcher');
const alternate='<mc:AlternateContent xmlns:wp14="'+wp14+'" xmlns:w14="'+w14+'" mc:Ignorable="wp14 w14"><mc:Choice Requires="wp14">'+
  changed+'</mc:Choice><mc:Fallback><w:t>Older viewer</w:t></mc:Fallback></mc:AlternateContent>';
const seed=pack({...unzipSync(boxes),[main]:strToU8(raw.replace(drawing,alternate))});
writeFileSync(join(out,'box-input.docx'),seed);
for(const option of ['content','direction']){
  rows.push(roundtrip('box-'+option,seed,s=>{
    const source=tree(s.ast()),p=at(source,'txbxContent',w,1);
    assert.equal(at(p,'t',w).children[0].value,'Watcher');
    act(s,option==='content'?{kind:'word.editTextBoxParagraph',drawingId:'73',paragraphIndex:0,startOffset:0,endOffset:1,text:'M'}:
      {kind:'word.setTextBoxDirection',drawingId:'73',direction:'eaVert'});
    return {before:version(at(p,'p',w))};
  },ast=>{
    const branch=at(tree(ast),'Choice',mc),drawing=at(branch,'inline',wp),box=at(branch,'wsp',shape);
    const content=at(box,'txbxContent',w),p=at(content,'p',w),body=at(box,'bodyPr',shape);
    const alt=at(at(tree(ast),'Fallback',mc),'t',w).children[0].value;
    assert.equal(alt,'Older viewer');assert.equal(attr(body,'wrap').value,'square');
    assert.equal(stamp(drawing,'anchorId'),'4195A01F');
    assert.equal(stamp(drawing),option==='content'?'612BCC77':undefined);
    assert.equal(version(p)==='25CEA278',option==='direction');
    const list=ast.word.blocks.filter(b=>b.drawingId==='73');
    assert.equal(list.length,1);const shapeView=list[0].box;
    assert.equal(shapeView.direction,option==='content'?'vert270':'eaVert');
    assert.equal(shapeView.paragraphs[0].text,option==='content'?'Matcher':'Watcher');
    return {stamp:stamp(drawing),version:version(p),text:shapeView.paragraphs[0].text,direction:shapeView.direction,alt};
  }));
}
record('versions',rows);
