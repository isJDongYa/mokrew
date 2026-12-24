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
import { createHash } from 'node:crypto';
import { join } from 'node:path';
import { readFileSync,writeFileSync } from 'node:fs';
import { strFromU8,strToU8,zipSync,unzipSync } from 'fflate';
import { SaxesParser } from 'saxes';
import { capture,independent } from './check-docx-compile-inputs.mjs';
import { ownerImageParts } from './docx-owner-images.mjs';
import { edgeImageFiles } from './check-docx-source-changes-desktop.mjs';
import { probe } from './check-docx-page-geometry-desktop.mjs';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

export const ownershipFiles=edgeImageFiles;
const main='word/report.xml',rels='word/_rels/report.xml.rels',types='[Content_Types].xml';
const picture='word/media/正文 图.png',headPicture='word/media/页眉 图.png',headerRels='word/_rels/header1.xml.rels';
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const patch=(parts,path,fn)=>{parts[path]=strToU8(fn(strFromU8(parts[path])))};

export function ownerSample(input){
  const {parts,relpath,header}=ownerImageParts(input);
  const move=(from,to)=>{parts[to]=parts[from];delete parts[from]};
  move('word/document.xml',main);
  move(relpath,rels);
  move('word/media/image1.png',picture);
  move('word/media/header.png',headPicture);
  for(const member of ['_rels/.rels',types])patch(parts,member,t=>t.replace('word/document.xml',main));
  const swap=xml=>xml.replaceAll('"rId1"','"rOrigin"').replaceAll('"rId9"','"rId1"');
  for(const member of [main,rels,header,headerRels])patch(parts,member,swap);
  patch(parts,rels,xml=>xml.replace('media/image1.png',encodeURI(picture.slice(5))));
  patch(parts,headerRels,xml=>xml.replace('media/header.png',encodeURI(headPicture.slice(5))));
  parts['extension/keep.bin']=strToU8('sample extension');
  patch(parts,types,xml=>xml.replace('</Types>','<Override PartName="/extension/keep.bin" ContentType="application/octet-stream"/></Types>'));
  const original=structuredClone(parts);
  for(const key of [types,main]){
    const source=parts[key],width=Math.floor(source.length/3);
    for(let i=0;i<3;i++)parts[key+'/['+i+']'+(i===2?'.last':'')+'.piece']=source.slice(i*width,i===2?undefined:(i+1)*width);
    delete parts[key];
  }
  const missing={...parts};delete missing[main+'/[1].piece'];
  return {header,original,segmented:zipSync(parts),damaged:zipSync(missing)};
}

function canonical(bytes){
  const hash=createHash('sha256'),sax=new SaxesParser({xmlns:true});
  const emit=row=>hash.update(JSON.stringify(row)+'\n');
  sax.on('opentag',node=>emit(['start',node.uri,node.local,Object.values(node.attributes)
    .map(a=>[a.name,a.uri,a.value]).sort(([a],[b])=>a.localeCompare(b))]));
  sax.on('closetag',node=>emit(['end',node.uri,node.local]));
  for(const event of ['text','cdata','comment','processinginstruction'])sax.on(event,text=>emit([event,text]));
  sax.write(strFromU8(bytes)).close();
  return hash.digest('hex');
}
const imageCommand=(id,bytes)=>({kind:'word.replaceImage',drawingId:id,fileName:'rechecked.png',mimeType:'image/png',base64:Buffer.from(bytes).toString('base64')});
const moveImage=storyId=>({kind:'word.setImageProperties',storyId,drawingId:'98',placement:'floating',horizontalOffset:12,verticalOffset:23});

export async function checkOwnerRoundtrip(ctx) {
  const {project,savedChecklistSamples:out,activeDocument,host,shot,until}=ctx;
  const [name,,file]=ownershipFiles,path=join(project,name),replacement=readFileSync(join(project,file));
  const {header,original,segmented,damaged}=ownerSample(project);
  const report={source:hash(readFileSync(path)),input:hash(segmented),events:[]};
  const save=(file,bytes)=>writeFileSync(join(out,file),bytes);
  const test=probe(ctx,name),d=localDocxDriver(ctx),flush=()=>test.report('ownership',report);
  assert.throws(()=>open(name,damaged),error=>{
    report.missing=error.message;
    return /word\/report.xml.*missing index 1/u.test(error.message);
  });
  save('missing-index.docx',damaged);
  save('input.docx',segmented);
  writeFileSync(path,segmented);
  await test.open();
  if (process.env.MOKREW_DOCX_OWNER_TEXT==='1') {
    const body=await test.read({scope:'body',limit:10});
    const paragraphId=body.items.find(item=>item.type==='paragraph').id;
    const read=async()=>(await test.read({scope:'paragraph',id:paragraphId})).text;
    const initial=await read(),text=initial+'X';
    const state=async(label,expected)=>{
      await until(async()=>await read()===expected,label+' main story');
      const status=await d.status();
      report.events.push({label,revision:status.revision,cursor:status.cursor,dirty:status.dirty,text:await read(),disk:hash(readFileSync(path))});
      flush();
    };
    await state('base',initial);
    const command=(from,letter)=>({kind:'word.editTextSelection',paragraphId,startOffset:from.length,endOffset:from.length,text:letter});
    await test.edit(command(initial,'X'));
    await state('letter',text);
    await d.history('撤销');await state('undo',initial);
    await d.history('重做');await state('redo',text);
    const session=host.runtime.tree.startById('mokrew.document.docx').get(await activeDocument()).native;
    const frozen=capture(session),{bytes,...outputs}=independent(frozen);
    report.compiler=outputs;
    report.parts=Array.from(frozen.xml).filter(([,part])=>part.modified).map(([key])=>key);
    flush();
    assert.deepEqual(report.parts,[main]);
    for(const [mode,output] of Object.entries(bytes)){
      const parts=unzipSync(output);
      save(mode+'.docx',output);
      assert.deepEqual(Object.keys(parts).sort(),Object.keys(original).sort());
      for(const [key,data] of Object.entries(parts)){
        if(key===main) continue;
        assert.equal(frozen.xml.has(key)?canonical(data):hash(data),frozen.xml.has(key)?canonical(original[key]):hash(original[key]),key);
        if(mode==='incremental')assert.equal(hash(data),hash(original[key]));
      }
      const cold=open(name,output);
      assert.deepEqual(cold.ast().container.relationshipSets,frozen.ast.container.relationshipSets);
      assert.equal(cold.read({scope:'paragraph',id:paragraphId}).word.text,text);
      cold.close();
    }
    await shot('split-main');
    await test.reopen();
    await state('cold',text);
    await test.edit(command(text,'R'));await state('continued',text+'R');
    ctx.passed('DOCX-07-DW-08');
    return;
  }
  const captureState=async(label,changed,anchored=false)=>{
    const state=await d.status();
    const images=(await test.read({scope:'drawings'})).items;
    const data=[];
    for(const [id,partPath,bytes] of [['1',main,changed?replacement:original[picture]],['2',main,original[picture]],['98',header,original[headPicture]]]) {
      const item=images.find(i=>i.id===id);
      assert.equal(item.partPath,partPath);
      const info=(await test.read({scope:'drawings',id,storyId:item.storyId})).item;
      const resource=await host.runtime.dispatch('document.resource',{id:await activeDocument(),revision:state.revision,resource:item.resourceId});
      assert.equal(hash(Buffer.from(resource.base64,'base64')),hash(bytes));
      if(id!=='1'||!changed)assert.equal(info.relationshipId,'rId1');
      if(id==='98'&&anchored) {
        assert.equal(info.anchor.horizontal.offset,12);
        assert.equal(info.anchor.vertical.offset,23);
      }
      data.push({id,partPath,relationship:info.relationshipId,resource:item.resourceId,story:item.storyId,anchor:info.anchor,digest:hash(bytes)});
    }
    report.events.push({label,cursor:state.cursor,revision:state.revision,disk:hash(readFileSync(path)),data});
    flush();
    return data[2].story;
  };
  const scope=await captureState('initial',false);
  await test.edit(imageCommand('1',replacement));
  await captureState('changed',true);
  await shot('body-image');
  await d.history('撤销');await captureState('undo',false);
  await d.history('重做');await captureState('redo',true);
  const session=host.runtime.tree.startById('mokrew.document.docx').get(await activeDocument()).native;
  const frozen=capture(session),{bytes,...outputs}=independent(frozen);
  report.compiler=outputs;
  report.parts=Array.from(frozen.xml).filter(([,part])=>part.modified).map(([key])=>key).sort();
  assert.deepEqual(report.parts,[main,rels].sort());
  assert.equal(frozen.ast.container.missingTargets.length,0);
  const trees={};
  for(const [mode,output] of Object.entries(bytes)){
    save(mode+'.docx',output);
    const parts=unzipSync(output);
    const digests={};
    for(const path of Object.keys(parts)){
      const bytes=parts[path];
      digests[path]=frozen.xml.has(path)?canonical(bytes):hash(bytes);
      if(!frozen.xml.has(path))assert.deepEqual(Buffer.from(bytes),Buffer.from(frozen.resources.get(path)));
      if(mode==='incremental' && !report.parts.includes(path) && original[path])assert.equal(hash(bytes),hash(original[path]),path);
    }
    trees[mode]=digests;
    const cold=open(name,output);
    assert.deepEqual(cold.ast().container.relationshipSets,frozen.ast.container.relationshipSets);
    assert.equal(cold.ast().container.missingTargets.length,0);
    assert.ok(cold.apply(imageCommand('1',original[picture])).changed);
    const second=cold.read({scope:'drawings',id:'1'}).word.item;
    assert.equal(hash(cold.readPreviewResource(second.resourceId).bytes),hash(original[picture]));
    assert.equal(cold.undo(),true);
    assert.equal(cold.redo(),true);
    save(mode+'-again.docx',cold.serialize());
    cold.close();
  }
  report.trees=trees;
  flush();
  assert.deepEqual(trees.full,trees.incremental);
  assert.equal(session.ast(),frozen.ast);
  const changed=unzipSync(bytes.incremental);
  const first=strFromU8(original[main]);
  const next=strFromU8(changed[main]);
  const rest=xml=>xml.replace(/<w:drawing>[\s\S]*?<\/w:drawing>/u,'');
  assert.equal(hash(rest(first)),hash(rest(next)),'unrelated markup changed');
  await test.reopen();await captureState('cold',true);
  const saved=unzipSync(readFileSync(path));
  for(const key of [header,headerRels,picture,headPicture,'extension/keep.bin'])assert.equal(hash(saved[key]),hash(original[key]));
  const edit='button.document-mode[aria-label="编辑"]';
  if(await ctx.evaluate('Boolean('+ctx.ui(edit)+')'))await ctx.hit('Resume paper',edit);
  const status=await d.status();
  await test.edit(moveImage(scope));
  await until(async()=>(await d.status()).cursor===status.cursor+1,'move only header');
  await captureState('moved',true,true);
  await d.history('撤销');await captureState('undo-move',true);
  await d.history('重做');await captureState('redo-move',true,true);
  await test.reopen();await captureState('cold-move',true,true);
  const moved=unzipSync(readFileSync(path));
  report.movedParts=Object.keys(moved).filter(x=>hash(saved[x])!==hash(moved[x]));
  flush();
  assert.deepEqual(report.movedParts,[header]);
  await shot('header-moved');
  ctx.passed('DOCX-07-DS-01','DOCX-07-DQ-03');
}
