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
import {copyFileSync,readFileSync,readdirSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,strFromU8} from 'fflate';
import {layoutRibbonScenario} from './check-docx-ribbon-breaks-desktop.mjs';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';

export const fixtures=['docx-01-operations-handbook.docx'];
const [name]=fixtures;
const selector='dialog.word-format-copy[open]',picker='.path-picker[open]';
const filename=picker+' .path-picker-details input';
const type=selector+' select';
const button=(root,label)=>root+' button[aria-label='+JSON.stringify(label)+']';
const file='.document-ribbon:not([hidden]) .office-file-menu';
const digest=data=>createHash('sha256').update(data).digest('hex');

export async function otherFormats(c){
  const d=await layoutRibbonScenario(c,'other-formats',name);
  const guard=assertTestCopy(c.project,name);
  const id=await c.activeDocument();
  const read=(key,prop)=>c.evaluate(c.ui(key)+'?.'+prop);
  const names=()=>readdirSync(c.project).sort();
  const title=d.original.blocks[0].text,edited=title+'〔格式复核〕';
  await d.choose(0);await d.typing('〔格式复核〕');
  await d.roundtrip(w=>w.blocks[0].text===title,w=>w.blocks[0].text===edited);
  const before=await d.status();assert.ok(before.dirty);
  const initial=names();
  const open=async current=>{
    await d.click(file);
    await d.click(button('.word-file-commands','另存为')+' + .word-file-expand');
    await d.click(button('.word-file-submenu','其他可保存格式…'));
    await d.observe(type);assert.equal(await read(type,'value'),current);
    const items=await c.evaluate('Array.from('+c.ui(type)+'.options,o=>[o.value,o.text])');
    d.note('types',{items,current});assert.deepEqual(items.map(r=>r[0]),['.docx','.dotx']);
    for(const [ext,label] of items)assert.ok(label.includes(ext));
  };
  const switchType=async(extension,base)=>{
    await c.valueOf(type,extension);await d.idle();
    const proposed=await read(selector+' output','textContent');
    d.note('suggestion',{extension,proposed});assert.equal(proposed,base+extension);
    assert.equal(proposed.match(/\.do[ct][xm]/giu).length,1);
  };
  const pick=async()=>{
    await d.click(button(selector,'保存副本…'));
    await c.waitForFolder(c.project);
    assert.equal(await read(filename,'value'),await read(selector+' output','textContent'));
  };
  const submit=async text=>{
    await c.evaluate(c.ui(filename)+'.select()');await d.typing(text);
    assert.equal(await read(filename,'value'),text);
    await d.click(picker+' .path-picker-accept:enabled');
  };
  const inspect=async(file,identity,prior)=>{
    const path=join(c.project,file);
    await c.until(async()=>!await c.evaluate('!!'+c.ui(picker))&&(await d.status()).path===path,'opened copy '+file);
    await d.observe('.document-body .office-page');await d.idle();
    const info=await d.status();assert.ok(!info.dirty);assert.notEqual(info.id,id);
    const content=(await c.host.runtime.dispatch('document.preview',{id:info.id})).content;
    assert.equal(content.wordPackage.identity,identity);assert.equal(content.wordPackage.expectedExtension,file.slice(-5));
    assert.equal(content.word.blocks[0].text,edited);
    const bytes=readFileSync(path),parts=unzipSync(bytes);
    const declarations=strFromU8(parts['[Content_Types].xml']);
    assert.ok(declarations.includes('application/vnd.openxmlformats-officedocument.wordprocessingml.'+identity+'.main+xml'));
    assert.equal(strFromU8(parts['word/document.xml']).split('〔格式复核〕').length,2);
    assert.deepEqual(Object.keys(parts).sort(),Object.keys(prior).sort());
    const changed=Object.keys(parts).filter(part=>!Buffer.from(parts[part]).equals(prior[part])).sort();
    assert.deepEqual(changed,identity==='template'?['[Content_Types].xml','word/document.xml']:['[Content_Types].xml']);
    d.note('native-package',{id:info.id,path,identity,changed,sha:digest(bytes),count:Object.keys(parts).length});
    if(c.savedChecklistSamples)copyFileSync(path,join(c.savedChecklistSamples,file));
    await c.shot('other-formats-'+identity);
    await c.reopenSavedOffice(file,'.document-body .office-page');await d.idle();
    const fresh=await d.status();
    assert.ok(!fresh.dirty);assert.notEqual(fresh.id,info.id);assert.equal(fresh.path,path);
    const reloaded=(await c.host.runtime.dispatch('document.preview',{id:fresh.id})).content;
    assert.equal(reloaded.wordPackage.identity,identity);
    assert.deepEqual(reloaded.word.blocks,content.word.blocks);
    assert.equal(digest(readFileSync(path)),digest(bytes));
    d.note('cold-package',{identity,id:fresh.id,sha:digest(bytes)});
    await c.shot('other-formats-'+identity+'-reopened');
    return parts;
  };
  const base=name.slice(0,-5)+'-副本';
  await open('.docx');await switchType('.dotx',base);await switchType('.docx',base);
  await switchType('.dotx',base);await c.shot('other-formats-choices');
  await pick();
  for(const suffix of ['.doc','.dot','.txt','.docx']){
    await submit('unsupported'+suffix);
    const message=await c.until(()=>read(picker+' .path-picker-error:not([hidden])','textContent'),'unsupported suffix '+suffix);
    assert.match(message,/\.dotx/u);d.note('rejected',{suffix,message});
    assert.deepEqual(names(),initial);
  }
  await c.shot('other-formats-refused');
  await d.click(button(picker,'取消'));await d.click(button(selector,'取消'));
  assert.deepEqual(names(),initial);assert.equal((await d.status()).revision,before.revision);
  await open('.docx');await switchType('.dotx',base);await pick();await submit('copy-template.dotx');
  const template=await inspect('copy-template.dotx','template',unzipSync(readFileSync(join(c.project,name))));
  await d.click('button.document-mode[aria-label="编辑"]');
  await d.observe(file);
  await open('.dotx');await switchType('.docx','copy-template-副本');await pick();await submit('back-to-doc.docx');
  await inspect('back-to-doc.docx','document',template);
  const original=await c.host.runtime.dispatch('document.status',{id});
  assert.ok(original.dirty);assert.equal(original.revision,before.revision);
  assert.equal(guard.check(),guard.hash);
  assert.deepEqual(names(),[...initial,'copy-template.dotx','back-to-doc.docx'].sort());
  d.finish('F029');
}
