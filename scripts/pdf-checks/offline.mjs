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
import {randomUUID} from 'node:crypto';
import test from 'node:test';
import assert from 'node:assert/strict';
import {copyFileSync, readFileSync, writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {setup, save, sha, out} from './support/runtime.mjs';

async function render(ctx,input){
  let result=await ctx.send('tool.invoke',{name:'document_render',input});
  if(result.detailResource)result=JSON.parse(ctx.runtime.resources.bytes(result.detailResource));
  if(!result.ok)throw new Error(result.text);
  const png=ctx.runtime.resources.bytes(result.resources[0]);
  assert.equal(png.subarray(1,4).toString(),'PNG');
  return {png,details:input.imageMode?JSON.parse(result.text):result.text};
}

test('PDF offline AST edits and identical agent and command page export settings',()=>setup(async ctx=>{
  const {open,query,tool,send}=ctx;
  const {id,path}=await open('pdf-14-form-tree-and-validation.pdf');
  const original=sha(readFileSync(path));
  const status=()=>send('document.status',{id});
  const summary=await query(id,'overview');
  const read=async()=>JSON.stringify((await query(id,'annotations',{page:1})).items).includes('Offline form proof');
  assert.equal(await read(),false);
  await tool('document_edit',{id,revision:(await status()).revision,edit:{operation:'addShapeAnnotation',
    pageNumber:1,shapeType:'Square',geometry:[41,33,178,84],fillColor:[.7,.45,.22],text:'Offline form proof'}});
  assert.equal(await read(),true);
  await send('document.command',{id,direction:'undo'});assert.equal(await read(),false);
  await send('document.command',{id,direction:'redo'});assert.equal(await read(),true);
  await tool('document_save',{id,revision:(await status()).revision});
  assert.notEqual(original,sha(readFileSync(path)));
  copyFileSync(path,join(out,'reviewed.pdf'));
  await send('document.discard',{id});
  const opened=await send('document.open',{path,editor:true});
  const current=await query(opened.id,'overview');
  assert.ok((await query(opened.id,'annotations',{page:1})).items.some(n=>n.annotation.contents==='Offline form proof'));
  const request={id:opened.id,page:1,imageMode:'page',snapshot:current.snapshot,background:'white',dpi:96};
  await assert.rejects(render(ctx,{...request,snapshot:summary.snapshot,pdfPageOutput:{}}));
  const baseline=await send('document.status',{id:opened.id});
  const settings=[];
  for(const options of [
    {color:'sRGB',turn:0,crop:[0,0,0,0],printComments:true,printForms:true},
    {color:'sRGB',turn:0,crop:[0,0,0,0],printComments:false,printForms:true},
    {color:'sRGB',turn:0,crop:[0,0,0,0],printComments:false,printForms:false},
    {color:'gray',turn:90,crop:[2,3,4,5],printComments:true,printForms:true},
    {color:'gray',turn:270,crop:[2,3,4,5],printComments:true,printForms:false}
  ]){
    const {png,details}=await render(ctx,{...request,pdfPageOutput:options});
    const {content}=await send('document.preview',{id:opened.id,view:'scan-export',mode:'page',
      dpi:request.dpi,background:request.background,pageNumbers:[1],...options});
    const digest=sha(png);
    assert.equal(sha(Buffer.from(content.base64,'base64')),digest);
    assert.equal(details.pdfImage.sha256,digest);
    assert.deepEqual(await send('document.status',{id:opened.id}),baseline);
    writeFileSync(join(out,'appearance-'+settings.length+'.png'),png);
    settings.push({options,digest,width:png.readUInt32BE(16),height:png.readUInt32BE(20)});
  }
  assert.equal(new Set(settings.map(o=>o.digest)).size,5);
  const previous=await render(ctx,request);
  assert.equal(previous.details.pdfImage.mode,'page');
  save('page-settings',{original,after:sha(readFileSync(path)),settings,previous:previous.details.pdfImage});
}));

test('PDF output settings leave existing renders and non-PDF sessions unchanged',()=>setup(async ctx=>{
  const {send,project}=ctx;
  const results=[];
  for(const [type,name] of [['docx','docx-23-valve-marker-pictures.docx'],['xlsx','xlsx-97-native-worksheet-images.xlsx'],['pptx','arch07-P417-8c10f25f.pptx']]){
    const source=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__',type,name),path=join(project,name);
    copyFileSync(source,path);
    const {id}=await send('document.open',{path,editor:true,...(type==='pptx'?{pptxEditorClient:randomUUID()}:{})});
    const before=await send('document.status',{id});
    let plain={id,page:1};
    if(type!=='pptx'){
      const {content}=await ctx.tool('document_read',{id,...(type==='docx'?{word:{scope:'resources'}}:{xlsx:{scope:'package'}})});
      const resource=(content.word??content.xlsx).items.find(item=>item.path.endsWith('.png')).path;
      plain={id,resource};
    }
    const first=await render(ctx,plain);
    await assert.rejects(render(ctx,{...plain,imageMode:'page',pdfPageOutput:{turn:90}}),/仅用于 PDF/u);
    const second=await render(ctx,plain);
    assert.deepEqual(await send('document.status',{id}),before);
    assert.equal(sha(first.png),sha(second.png));
    assert.equal(sha(readFileSync(path)),sha(readFileSync(source)));
    results.push({name,source:sha(readFileSync(source)),render:sha(first.png),width:first.png.readUInt32BE(16),height:first.png.readUInt32BE(20)});
    await send('document.discard',{id});
  }
  save('other-formats',results);
}));
