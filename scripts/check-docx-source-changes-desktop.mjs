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
import {createHash} from 'node:crypto';
import {ownerImageParts} from './docx-owner-images.mjs';
import assert from 'node:assert/strict';
import {join} from 'node:path';
import {readFileSync,writeFileSync} from 'node:fs';
import {unzipSync,strFromU8,strToU8,zipSync} from 'fflate';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

export const edgeSourceFiles=['docx-37-canal-service-notice-strict.docx','docx-67-intake-transitional.docx'];
export const edgePermissionFiles=['docx-54-editable-ranges.docx'];

const wordS='http://purl.oclc.org/ooxml/wordprocessingml/main',wordT='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const relS='http://purl.oclc.org/ooxml/officeDocument/relationships',relT='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const variant='<probe:stamp xmlns:probe="urn:fixture:property" probe:key="K08"/>';

function input(ctx,name,bytes){
  writeFileSync(join(ctx.project,name),bytes);
  if(ctx.savedChecklistSamples)writeFileSync(join(ctx.savedChecklistSamples,'input-'+name),bytes);
}
const command=(paragraphId,startOffset,endOffset,text)=>({kind:'word.editTextSelection',paragraphId,startOffset,endOffset,text});

export async function checkSourceChanges(ctx){
  const {tree,project,until,shot,passed}=ctx,[name,transitional]=edgeSourceFiles;
  const copy=assertTestCopy(project,name),second=assertTestCopy(project,transitional);
  const d=localDocxDriver(ctx),main='brief.xml';
  const report={name,build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),source:copy.hash,variants:[]};
  const s=open(name,readFileSync(join(project,name)));
  const {id}=s.ast().word.blocks[1];
  s.apply(command(id,0,10,'Regulation'));
  const files=unzipSync(s.save());
  const prior=strFromU8(files[main]);
  assert.match(prior,/Regulation window/u);
  files[main]=strToU8(prior.replace('<w:rPr><w:b/>','<w:rPr><w:b/>'+variant));
  const saved={};
  for(const [file,guard,ns,rel]of [[name,copy,wordS,relS],[transitional,second,wordT,relT]]){
    const parts=Object.fromEntries(Object.entries(files).map(([k,b])=>[k,strToU8(strFromU8(b).replaceAll(wordS,ns).replaceAll(relS,rel))]));
    input(ctx,file,zipSync(parts));
    const test=probe(ctx,file);
    const data={file,ns,rel,input:guard.check(),events:[]};
    report.variants.push(data);
    if(file!==name)await ctx.toggleMax(false);
    await test.open();
    const capture=async(label,changed)=>{
      const {revision,cursor,dirty}=await d.status();
      const result=await test.read({scope:'paragraph',id,explainFormat:true});
      const run=result.runs[0],next=result.runs[1];
      const entry={label,revision,cursor,dirty,disk:guard.check(),run,next};
      data.events.push(entry);test.report('source-changes',report);
      assert.equal(run.text,'Regulation window: ');
      assert.equal(next.text,'east canal, 06:30–07:10.');
      assert.ok(next.italic&&next.formatSources.italic==='direct');
      assert.equal(run.formatSources.bold,'direct');
      assert.equal(run.bold,!changed);
      if(changed)assert.equal(run.color,'#AA3366');
      return entry;
    };
    const base=await capture('base',false);
    await test.edit({kind:'word.setRunFormat',paragraphId:id,startOffset:0,endOffset:base.run.endOffset,format:{bold:false,color:'#AA3366'}});
    const changed=await capture('changed',true);
    assert.equal(changed.cursor,base.cursor+1);
    await shot('direct-format-'+(file===name?'strict':'transitional'));
    for(const [action,label,expected]of [['撤销','undo',false],['重做','redo',true]]){
      await d.history(action);
      await until(async()=>(await d.status()).cursor===base.cursor+Number(expected),'history '+label);
      await capture(label,expected);
    }
    await test.reopen();
    const cold=await capture('cold',true);
    assert.ok(cold.disk!==data.input&&!cold.dirty);
    const bytes=readFileSync(join(project,file)),zip=unzipSync(bytes),xml=strFromU8(zip[main]);
    assert.equal(open(file,bytes).ast().mainPart.path,main);
    assert.ok(xml.includes('xmlns:w="'+ns+'"')&&xml.includes('xmlns:r="'+rel+'"'));
    assert.ok(!xml.includes(file===name?wordT:wordS));
    assert.equal(xml.split(variant).length,2);
    const edited=xml.match(/<w:rPr>[^]*?<\/w:rPr>/u)[0];
    assert.ok(edited.includes(variant)&&edited.includes('<w:b w:val="0"')&&edited.includes('w:val="AA3366"'));
    assert.equal((edited.match(/<w:b(?=\s|>)/gu)||[]).length,1);
    assert.ok(strFromU8(zip['_rels/brief.xml.rels']).includes(rel+'/hyperlink'));
    data.fragment=edited;
    saved[file]=cold.run;
    await shot('source-reopen-'+(file===name?'strict':'transitional'));
    test.report('source-changes',report);
  }
  assert.deepEqual(saved[name],saved[transitional]);
  passed('DOCX-07-IN-06','DOCX-run-extension-merge');
}

export async function checkPermissionEdges(ctx){
  const {tree,project,until,shot,passed}=ctx,[name]=edgePermissionFiles;
  const copy=assertTestCopy(project,name),d=localDocxDriver(ctx),test=probe(ctx,name);
  const source=open(name,readFileSync(join(project,name)));
  const p=source.ast().word.blocks.find(b=>b.text?.startsWith('Protected text.'));
  const from=p.text.indexOf('Flow'),to=p.text.indexOf('. Locked tail.');
  assert.ok(from>0&&to>from);
  const range={start:{paragraphId:p.id,offset:from},end:{paragraphId:p.id,offset:to}};
  source.apply({kind:'word.setEditableRange',range,group:'everyone'});
  source.apply({kind:'word.setDocumentProtection',protection:{edit:'readOnly',enforcement:true,formatting:false}});
  input(ctx,name,source.save());
  const report={name,build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),source:copy.hash,input:copy.check(),range,events:[],errors:[]};
  const capture=async label=>{
    const {cursor,revision,dirty}=await d.status();
    const {text,nodeRef}=await test.read({scope:'paragraph',id:p.id});
    const {editableRanges}=await test.read({scope:'overview'});
    const entry={label,cursor,revision,dirty,disk:copy.check(),text,nodeRef,editableRanges};
    report.events.push(entry);test.report('permission-edges',report);
    assert.equal(editableRanges.length,1);
    const [allowed]=editableRanges;
    assert.deepEqual(allowed.start,range.start);
    assert.equal(allowed.end.offset,text.indexOf('. Locked tail.'));
    return entry;
  };
  await test.open();
  const base=await capture('base');
  const deny=async(label,before,start,end)=>{
    const ask=command(p.id,start,end,'SHOULD NOT BE COMMITTED');
    await assert.rejects(test.edit(ask),error=>{
      report.errors.push({label,start,end,error:error.message});
      return /超出了允许编辑|保护|只读/u.test(error.message);
    });
    assert.deepEqual(await capture(label),{...before,label});
  };
  await deny('past-end',base,from,to+2);
  await deny('past-start',base,from-3,to);
  await shot('mixed-range-refused');
  const replacement='Verified';
  await test.edit(command(p.id,from,to,replacement));
  const accepted=await capture('permitted');
  assert.equal(accepted.text,p.text.slice(0,from)+replacement+p.text.slice(to));
  for(const [label,action,target]of [['undo','撤销',base],['redo','重做',accepted]]){
    await d.history(action);await until(async()=>(await d.status()).cursor===target.cursor,'history '+label);
    const live=await capture(label);
    assert.equal(live.text,target.text);
    assert.deepEqual(live.editableRanges,target.editableRanges);
  }
  await test.reopen();
  const cold=await capture('cold');
  assert.equal(cold.text,accepted.text);
  assert.deepEqual(cold.editableRanges,accepted.editableRanges);
  await deny('cold-crossing',cold,from,from+replacement.length+2);
  await shot('permission-reopened');
  passed('DOCX-07-TX-08');
}

export const edgeImageFiles=['docx-23-valve-marker-pictures.docx','docx-72-berth-route.png','docx-87-fallback-certificate.png'];
export async function checkOwnerImages(ctx){
  const {project,tree,host,activeDocument,until,passed,shot}=ctx;
  const {name,parts,file,header,resource}=ownerImageParts(project);
  const hash=data=>createHash('sha256').update(data).digest('hex');
  const d=localDocxDriver(ctx),copy=assertTestCopy(project,name),test=probe(ctx,name);
  const replacement=readFileSync(join(project,edgeImageFiles[2])),original=parts['word/media/image1.png'];
  input(ctx,name,zipSync(parts));
  const report={name,build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),source:copy.hash,input:copy.check(),events:[]};
  await test.open();
  const capture=async(label,changed)=>{
    const {cursor,revision}=await d.status();
    const images=(await test.read({scope:'drawings'})).items;
    const resources=[];
    for(const [drawingId,partPath,bytes]of [['1','word/document.xml',changed?replacement:original],['2','word/document.xml',original],['98',header,file]]){
      const item=images.find(v=>v.id===drawingId);
      assert.equal(item.partPath,partPath);
      const data=await host.runtime.dispatch('document.resource',{id:await activeDocument(),revision,resource:item.resourceId});
      const digest=hash(Buffer.from(data.base64,'base64'));
      assert.equal(digest,hash(bytes));
      resources.push({drawingId,partPath,resource:item.resourceId,digest});
    }
    const live={label,cursor,revision,resources,disk:copy.check()};
    report.events.push(live);test.report('owner-images',report);return live;
  };
  const base=await capture('base',false);
  await test.edit({kind:'word.replaceImage',drawingId:'1',fileName:'certificate.png',mimeType:'image/png',base64:replacement.toString('base64')});
  const changed=await capture('changed',true);
  assert.equal(changed.cursor,base.cursor+1);
  await shot('separate-owners');
  for(const [action,label,expected]of [['撤销','undo',false],['重做','redo',true]]){
    await d.history(action);
    await until(async()=>(await d.status()).cursor===base.cursor+Number(expected),'history '+label);
    await capture(label,expected);
  }
  await test.reopen();
  const cold=await capture('reopen',true);
  assert.deepEqual(cold.resources,changed.resources);
  const zip=unzipSync(readFileSync(join(project,name)));
  for(const part of [header,resource,'word/_rels/header1.xml.rels'])assert.ok(Buffer.from(zip[part]).equals(parts[part]));
  await shot('reopen-image-resource');
  passed('DOCX-07-IN-05');
}
