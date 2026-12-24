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
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { strFromU8 } from 'fflate';
import { setup } from './check-docx-region-transfer-desktop.mjs';
import { assertTestCopy } from './check-docx-t021-desktop.mjs';
import { main, sha } from './docx-edition-inputs.mjs';
import { master, appendix, relative, indexPair, instruction, result } from './docx-referenced-index.mjs';
import { externalContents } from './docx-linked-field-cases.mjs';

export const files=[master,appendix];
const picker='.path-picker[open]',folder=picker+' .path-picker-toolbar input';
const idle=picker+' .path-picker-list[aria-busy="false"]';
const paper='.document-body .office-page[data-document-page]';
export async function index(c){
  const {project,shot,until,evaluate,ui,mouseClick}=c;
  const other=assertTestCopy(project,appendix),path=join(project,relative);
  const original=readFileSync(join(project,appendix));
  const tag='referenced-index';
  let digest;
  const d=await setup(c,master,tag,bytes=>{
    const {target,donor}=indexPair(bytes,original);
    digest=sha(donor);
    mkdirSync(dirname(path),{recursive:true});
    writeFileSync(path,donor,{flag:'wx'});
    return target;
  });
  const check=async(updated,contents=false)=>{
    const word=await d.word();
    const rd=word.fields.find(f=>f.instruction===instruction);
    const index=word.fields.find(f=>f.instruction==='INDEX');
    assert.equal(rd.result,'');
    assert.equal(rd.cache?.sha256,updated?digest:undefined);
    assert.equal(index.result,updated?result:'OLD');
    const lines=word.blocks.map(b=>b.text);
    for(const line of externalContents)assert.equal(lines.includes(line),contents);
    const selector=paper+' p[data-paragraph="'+index.paragraphId+'"]';
    await until(async()=>{
      const text=await evaluate(ui(selector)+'?.innerText');
      return updated ? text?.includes('Gate, 1, 41')&&text.includes('Valve, 42')&&!text.includes('OLD') : text==='OLD';
    },'The painted index agrees with its saved field result');
    return {instruction:rd.instruction,source:rd.cache?.sha256,index:index.result,contents};
  };
  const begin=async(caption='从文件更新引用索引')=>{
    await d.command(caption);
    await d.observe(idle);
    assert.equal(await evaluate(ui(folder)+'.value'),project);
  };
  const closed=()=>until(()=>evaluate('!'+ui(picker)),'The source picker closes');
  const cancel=async()=>{
    await mouseClick(picker+' .path-picker-action:not(.path-picker-accept):enabled');
    await closed();
    await d.count(0);
    assert.equal((await d.status()).dirty,false);
  };
  const choose=async(path)=>{
    if(dirname(path)!==project){
      await evaluate('(()=>{const input='+ui(folder)+';input.value='+JSON.stringify(dirname(path))+';input.form.requestSubmit()})()');
    }
    const row=idle+' .path-picker-row[data-path='+JSON.stringify(path)+']';
    await d.observe(row);
    await mouseClick(row);
    await d.observe(row+'[aria-selected="true"]');
    await mouseClick(picker+' .path-picker-accept:enabled');
  };
  await d.clickGlyph(paper+' p[data-paragraph="'+d.original.blocks[0].id+'"]',2);
  await mouseClick('[role="tab"][aria-label="引用"]');
  await d.step('original',await check(false));
  await begin();
  await shot(tag+'-select');
  await cancel();
  await d.step('cancel',await check(false));
  await begin();
  await choose(join(project,appendix));
  const error=picker+' .path-picker-error[role="alert"]:not([hidden])';
  await d.observe(error);
  const failure=await evaluate(ui(error)+'.textContent');
  assert.match(failure,/引用路径/u);
  await shot(tag+'-wrong-directory');
  await cancel();
  await d.step('same name, other directory',{failure,...await check(false)});
  await begin();
  await choose(path);
  await closed();
  await d.count(1);
  await d.step('index',await check(true));
  await shot(tag+'-index');
  await d.back('撤销',0);
  await check(false);
  await d.back('重做',1);
  await check(true);
  await begin('从文件更新引用目录');
  await choose(path);
  await closed();
  await d.count(2);
  await d.step('contents',await check(true,true));
  await shot(tag+'-contents');
  const bytes=await d.save(/^word\/document\.xml$/u);
  await d.step('cold index',await check(true,true));
  const xml=strFromU8(bytes[main]);
  assert.match(xml,/w:instr="RD [^>]+><w:r><w:rPr><w:vanish/u);
  for(const text of ['Gate, 1, 41','Valve, 42','Harbour access checklist','Valve inspection checkpoints'])assert.ok(xml.includes(text),text);
  assert.ok(!xml.includes('>OLD<'));
  assert.equal(other.check(),other.hash);
  assert.equal(sha(readFileSync(path)),digest);
  c.passed('WF-050','FD-13');
}
