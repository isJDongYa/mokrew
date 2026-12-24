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
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {pathToFileURL} from 'node:url';
import {strFromU8,unzipSync} from 'fflate';
const { readOfficeFileAttachment } = await installed('document/dist/opc/ooxml/embeddedFile.js');
import {session,book} from './check-docx-shape-drawing-desktop.mjs';
import {attachmentDocument,attachmentName,fallbackImage,assertUpdatedFallback} from './docx-attachment-cases.mjs';
import {runNativeMenu} from './check-docx-menu-pages-desktop.mjs';

const plain='docx-72-berth-conditions.txt';
export const samples=[book[0],plain,attachmentName];
export const registry=['docx-48-attachment-register.docx',plain,attachmentName];
export const reservoir=[attachmentDocument,plain,attachmentName,fallbackImage];
const tab='.document-ribbon:not([hidden]) [data-office-tab=insert]';
const picker='.path-picker[open]';
const dialog='.form-popover .word-object-dialog';
const field=label=>dialog+' [aria-label="'+label+'"]';
const frame=id=>'.document-body .office-page [data-word-embedded-object="'+id+'"]';
const menu=title=>'[role=menuitem][aria-label="'+title+'"]';

export async function chooseProjectFile(c,d,name){
  const address=picker+' .path-picker-toolbar input',loaded=picker+' .path-picker-list[aria-busy="false"]';
  await d.observe(address);await d.observe(loaded);
  if(await d.node(address,'n.value')!==c.project)
    await d.node(address,'(n.value='+JSON.stringify(c.project)+',n.form.requestSubmit())');
  const row=loaded+' .path-picker-row[data-path='+JSON.stringify(join(c.project,name))+']';
  await d.click(row);await d.observe(row+'[aria-selected="true"]');
  await d.click(picker+' .path-picker-accept:enabled');
  await c.until(()=>d.node(picker,'!n'),'accept local file');
}

export async function checkObjectFiles(c){
  const key=process.env.MOKREW_DOCX_SCENARIO;
  const edit=key==='objectEdit',create=key==='objectNew',native=key==='nativeInsertObject';
  const name=edit?attachmentDocument:create?registry[0]:book[0];
  const project=file=>readFileSync(join(c.project,file));
  const initial=project(name);
  const {d,t,note,draw,list,wait,history}=await session(c,key,name);
  const state=async()=>(await Promise.all((await list()).map(draw))).filter(o=>o.drawingKind==='embedded-object');
  const original=await state();
  note('source',{original});
  const before=await t.pages('entry');
  const first=before[0].items.find(p=>p.text.trim().length>2);
  const pick=async label=>{
    if(!await d.node(tab,'n.ariaSelected==="true"'))await d.click(tab);
    await d.tool(label);
  };
  const dropdown=async label=>{
    await pick('对象附件');
    for(const item of ['附件…','对象…','文件中的文字…'])await d.observe(menu(item));
    await c.shot(key+'-options-'+label+'-'+(await d.status()).cursor);await d.click(menu(label));
  };
  const cancel=async(select,trigger)=>{
    const known=await state(),depth=(await d.status()).cursor;
    await trigger();await d.observe(select);await c.shot(key+'-cancel-'+(select===dialog?'dialog':'file'));
    await d.press('Escape','Escape',27);await c.until(()=>d.node(select,'!n'),'cancel '+select);
    await wait(depth);assert.deepEqual(await state(),known);assert.deepEqual(project(name),initial);
  };
  const change=async(tag,run)=>{
    const prior=await state(),depth=(await d.status()).cursor;
    await run();await wait(depth+1);await d.idle();
    const after=await state();note(tag,{prior,after});
    assert.notDeepEqual(after,prior);await c.shot(key+'-'+tag);
    await history('撤销',depth);assert.deepEqual(await state(),prior);
    await history('重做',depth+1);assert.deepEqual(await state(),after);
    return after;
  };
  const select=async(item,tag)=>{
    const node=frame(item.id);
    await d.observe(node);
    await d.node(node,'n.scrollIntoView({block:"center",behavior:"instant"})');
    await d.click(node+' img');await d.observe(node+'[data-selected]');
    const info=await d.node(node,'({name:n.title,alt:n.querySelector("img").alt,width:n.querySelector("img").naturalWidth,outline:getComputedStyle(n).outlineStyle})');
    note('selected-'+tag,{info});assert.equal(info.name,item.name);assert.equal(info.alt,item.name);
    assert.equal(info.outline,'solid');await c.shot(key+'-frame-'+tag);
    return info;
  };
  const run=async press=>{
    let attached,link,final,bytes;
    const addDialog=async()=>{
      if(press)await press('插入菜单','对象…');
      else if(create)await dropdown('对象…');
      else await pick('插入对象');
      await d.observe(dialog);
      assert.equal(await d.node(field('来源'),'n.value'),'new');
      assert.deepEqual(await d.node(field('对象类型'),'Array.from(n.options,o=>o.value)'),['txt','csv']);
    };
    const submit=()=>d.click(dialog+' button[type=submit]');
    if(!edit){
      await cancel(dialog,async()=>{
        await addDialog();
        await d.change(field('来源'),'file');await d.change(field('文件关系'),'link');
        assert.match(await d.node(dialog,'n.innerText'),/不会自动/u);
      });
    }
    if(create||native){
      const text='入库复核\nDate 2026-12-20';
      final=await change('create',async()=>{
        if(press)await addDialog();
        else {await pick('插入对象');await d.observe(dialog)}
        await d.change(field('文件名'),'归档记录');await d.change(field('内容'),text);
        await d.change(field('显示方式'),'content');await c.shot(key+'-create-dialog');await submit();
      });
      attached=final.find(o=>o.attachmentName==='归档记录.txt');
      assert.equal(attached.drawAspect,'content');bytes=Buffer.from(text);
      assert.equal((await select(attached,'created')).width,420);
      final=await change('link',async()=>{
        await addDialog();await d.change(field('来源'),'file');
        await d.change(field('文件关系'),'link');await submit();
        await chooseProjectFile(c,d,plain);
      });
      link=final.find(o=>o.objectType==='link');
      assert.equal(link.name,plain);assert.equal(link.objectPartPath,undefined);assert.equal(link.drawAspect,'icon');
      assert.equal(link.linkTarget,pathToFileURL(join(c.project,plain)).href);await select(link,'linked');
    }else{
      if(!edit)await cancel(picker,()=>pick('插入附件'));
      final=await change('insert',async()=>{
        await dropdown('附件…');await chooseProjectFile(c,d,plain);
      });
      attached=final.find(o=>o.attachmentName===plain);bytes=project(plain);
      assert.equal(attached.drawAspect,'icon');assert.equal(attached.programId,'Package');
      const pages=await t.pages('inserted');
      const ids=pages.flatMap(page=>page.items.map(i=>i.paragraphId));
      note('position',{first:first.paragraphId,ids,anchor:attached.anchorParagraphId});
      assert.equal(ids[ids.indexOf(first.paragraphId)+1],attached.anchorParagraphId);
      assert.equal((await select(attached,'new')).width,420);
    }
    if(edit){
      const old=original[0];
      await select(old,'original');
      const changed=await change('preview',async()=>{
        await pick('替换对象后备图');await chooseProjectFile(c,d,fallbackImage);
      });
      const fresh=changed.find(o=>o.id===old.id);
      assert.equal(fresh.name,old.name);assert.equal(fresh.objectPartPath,old.objectPartPath);assert.notEqual(fresh.previewResourceId,old.previewResourceId);
      assert.equal((await select(fresh,'updated')).width,660);
      await select(attached,'payload');
      final=await change('payload',async()=>{
        await pick('替换附件文件');await chooseProjectFile(c,d,attachmentName);
      });
      assert.deepEqual(final.find(o=>o.id===old.id),fresh);
      attached=final.find(o=>o.id===attached.id);bytes=project(attachmentName);
      assert.equal(attached.name,attachmentName);await select(attached,'replacement');
    }
    const selected=link??attached;
    await select(selected,'before-delete');
    const depth=(await d.status()).cursor;
    await d.press('Delete','Delete',46);await wait(depth+1);
    assert.equal((await state()).length,final.length-1);
    await history('撤销',depth);assert.deepEqual(await state(),final);
    await history('重做',depth+1);assert.equal((await state()).length,final.length-1);
    await history('撤销',depth);assert.deepEqual(await state(),final);
    await t.reopen();await t.pages('reopened-pages');
    const saved=project(name),parts=unzipSync(saved),prior=unzipSync(initial);
    if(edit)assertUpdatedFallback(saved,initial,project(fallbackImage));
    for(const old of original)assert.deepEqual(parts[old.objectPartPath],prior[old.objectPartPath]);
    const payload=readOfficeFileAttachment(parts[attached.objectPartPath]);
    assert.equal(payload.name,attached.name);assert.deepEqual(Buffer.from(payload.bytes),bytes);
    const rels=strFromU8(parts['word/_rels/document.xml.rels']);
    const originalRels=strFromU8(prior['word/_rels/document.xml.rels']);
    const oleCount=xml=>(xml.match(/relationships\/oleObject"/gu)??[]).length;
    assert.equal(oleCount(rels)-oleCount(originalRels),final.length-original.length);
    const objects=entries=>Object.keys(entries).filter(p=>p.startsWith('word/embeddings/'));
    for(const path of objects(prior))assert.deepEqual(parts[path],prior[path]);
    assert.deepEqual(objects(parts).filter(p=>!prior[p]),[attached.objectPartPath]);
    if(link)assert.ok(rels.includes(link.linkTarget)&&rels.includes('TargetMode="External"'));
    assert.ok(parts[attached.previewResourceId].length>100);
    const restored=await state();assert.deepEqual(restored,final);
    note('reopened',{restored,payloadLength:bytes.length,rels});
    await d.click('button.document-mode[aria-label="编辑"]');await select(attached,'reopened');c.passed(key);
  };
  if(native)return runNativeMenu(c,key,run);
  await run();
}
