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
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {pathToFileURL} from 'node:url';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import {sample} from './check-docx-paragraph-geometry-desktop.mjs';

export const runFiles=['docx-04-multilingual-formatting.docx'];
const part='word/document.xml',paragraphId='word:para:E0000001',title='Retained run 417';
const oldColor='#7E1224',newColor='#046756',old='<w:color w:val="7E1224"/>';
const extension='<ax:format code="71"><ax:paint value="7E1224"/></ax:format><ax:format code="72"/>';
const style=format=>({kind:'word.setRunFormat',paragraphId,startOffset:0,endOffset:title.length,format});
const command=style({color:newColor,bold:true});
const digest=bytes=>createHash('sha256').update(bytes).digest('hex');

export async function checkRunExtension(ctx){
  const {tree,project,host,activeDocument,ui,evaluate,until,shot,passed,savedChecklistSamples:output}=ctx;
  const {createDocxDocumentSession:open}=await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js')));
  const name=runFiles[0],file=join(project,name);
  const {test,d,start,capture,reopen}=sample(ctx,name,'run-extension');
  const seed=open(name,readFileSync(file));
  let prior;
  try {
    const original=seed.read({scope:'paragraph',id:paragraphId}).word;
    const text=()=>seed.read({scope:'paragraph',id:paragraphId}).word.text;
    assert.ok(seed.apply({kind:'word.editTextSelection',paragraphId,startOffset:0,endOffset:original.text.length,text:title}).changed);
    assert.equal(text(),title);
    assert.ok(seed.undo());assert.equal(text(),original.text);
    assert.ok(seed.redo());assert.equal(text(),title);
    assert.ok(seed.apply(style({color:oldColor})).changed);
    assert.ok(seed.undo());assert.ok(seed.redo());
    prior=seed.serialize();
    writeFileSync(join(output,'edited.docx'),prior);
  } finally {seed.close();}
  const edited=unzipSync(prior);
  test.prepare((_,parts)=>{
    Object.assign(parts,edited);
    const xml=strFromU8(edited[part]);
    const run='<w:r><w:rPr>'+old+'</w:rPr><w:t>'+title+'</w:t>';
    assert.ok(xml.includes(run));
    return xml.replace('mc:Ignorable="','xmlns:ax="urn:archive:paint" mc:Ignorable="ax ')
      .replace(run,'<w:r ax:trace="56"><w:rPr>'+old+extension+'</w:rPr><w:t>'+title+'</w:t>');
  });
  const input=unzipSync(readFileSync(file));
  await start();
  const inspect=async(label,color,bold)=>{
    const model=await test.read({scope:'paragraph',id:paragraphId});
    assert.equal(model.text,title);
    const [run]=model.runs;
    assert.equal(run.color,color);
    assert.equal(run.directFormat.color,color);
    assert.equal(!!run.bold,bold);
    const expected=bold?'rgb(4, 103, 86)':'rgb(126, 18, 36)';
    const drawn=await until(()=>evaluate(`(()=>{
      const p=${ui('.document-body p[data-paragraph="'+paragraphId+'"]')};
      if(!p||p.textContent!==${JSON.stringify(title)})return;
      const node=document.createTreeWalker(p,NodeFilter.SHOW_TEXT).nextNode();
      if(!node)return;
      const style=getComputedStyle(node.parentElement);
      const color=style.color,weight=Number(style.fontWeight);
      if(color===${JSON.stringify(expected)}&&(weight>=600)===${bold})return {color,weight};
    })()`),'show the new text color and weight '+label);
    const s=host.runtime.tree.startById('mokrew.document.docx').get(await activeDocument()).native;
    const xml=s.readPart(part).toString();
    const fragment=xml.match(/<w:r ax:trace="56">[\s\S]*?<\/w:r>/u)?.[0];
    assert.ok(fragment?.includes(extension),fragment);
    assert.deepEqual([...fragment.matchAll(/<w:color w:val="(.*?)"/gu)].map(m=>m[1]),[color.slice(1)]);
    assert.equal(fragment.includes('<w:b/>'),bold);
    await capture(label,{text:model.text,color,bold,drawn,fragment});
    return fragment;
  };
  const first=await inspect('initial',oldColor,false);
  await test.edit(command);
  const updated=await inspect('formatted',newColor,true);
  await shot('run-extension');
  await d.history('撤销');
  assert.equal(await inspect('undo',oldColor,false),first);
  await d.history('重做');
  assert.equal(await inspect('redo',newColor,true),updated);
  await reopen();
  assert.equal(await inspect('cold',newColor,true),updated);
  await shot('run-extension-reopened');
  const saved=unzipSync(readFileSync(file));
  const files=parts=>Object.keys(parts).filter(k=>!k.endsWith('/')).sort();
  assert.deepEqual(files(input),files(saved));
  assert.deepEqual(files(input).filter(k=>digest(input[k])!==digest(saved[k])),[part]);
  const conflicts=[];
  for(const [tag,fragment,suffix] of [
    ['color',old+extension+'<w:color w:val="113311"/>','/w:color'],
    ['properties',old+extension+'</w:rPr><w:rPr><w:color w:val="113311"/>',''],
  ]){
    const xml=strFromU8(input[part]).replace(old+extension,fragment);
    const unsafe=zipSync({...input,[part]:strToU8(xml)});
    writeFileSync(join(output,'duplicate-'+tag+'.docx'),unsafe);
    const duplicate=open(name,unsafe);
    try {
      const ast=duplicate.ast(),state=duplicate.state(),bytes=duplicate.serialize();
      let problem;
      const path=part+'/'+paragraphId+'/run[offset=0]/w:rPr'+suffix;
      assert.throws(()=>duplicate.apply(command),e=>{problem=e.message;return problem.includes(path);});
      assert.equal(duplicate.ast(),ast);
      assert.deepEqual(duplicate.state(),state);
      assert.deepEqual(duplicate.serialize(),bytes);
      conflicts.push({tag,path,problem,source:digest(unsafe),revision:state.revision,unchanged:true});
      console.log('Declined',problem);
    } finally {duplicate.close();}
  }
  test.report('run-conflicts',conflicts);
  passed('DOCX-07-IN-07');
}
