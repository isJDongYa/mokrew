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
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync, strFromU8 } from 'fflate';
import { setupWordRibbon } from './check-docx-top-desktop.mjs';
import { assertTestCopy } from './check-docx-t021-desktop.mjs';
import { localWritingFixtures } from './check-docx-local-writing-desktop.mjs';

export {localWritingFixtures};

export async function checkFileAndMail(context) {
  const {project,shot,saveDocument,reopenSavedOffice,until,evaluate,ui,hit,passed}=context;
  const [source,other]=localWritingFixtures;
  const original=assertTestCopy(project,source), peer=assertTestCopy(project,other);
  const target='交接 记录#2.docx';
  copyFileSync(join(project,other),join(project,target));
  const d=await setupWordRibbon(context,source);
  const word=await d.word(),base=await d.status();
  const menu='.document-ribbon:not([hidden]) ';
  const modal='dialog.word-link-dialog[open] ';
  const control=label=>modal+'button[aria-label="'+label+'"]';
  const url=modal+'input[aria-label="网址"]',display=modal+'input[aria-label="要显示的文字"]';
  const ok=modal+'button[type=submit]';
  const picker='dialog.path-picker[open]';
  const row=picker+' .path-picker-row[data-path='+JSON.stringify(join(project,target))+']';
  const browse=async()=>{
    await d.click(control('选择本地文件')+':enabled');
    await d.observe(row);
    await hit('choose target file',row);
    await d.observe(row+'[aria-selected=true]');
  };
  const open=async()=>{
    await d.click(menu+'[data-office-tab=insert]');
    await d.click(menu+'button[aria-label="链接"]:enabled');
    await d.observe(url);
  };
  const chosen=await d.select(d.p,d.p,0,4,true);
  assert.equal(chosen,'设备交接');
  await open();
  await browse();
  await shot('link-file-picker');
  await d.press('Escape','Escape',27);
  await until(()=>evaluate('!'+ui(picker)),'cancel picker');
  assert.equal(await d.read(url,'value'),'');
  assert.equal(await d.read(display,'value'),chosen);
  assert.equal((await d.status()).cursor,base.cursor);
  await browse();
  await hit('confirm local link target',picker+' .path-picker-accept:not(:disabled)');
  await until(()=>evaluate('!'+ui(picker)),'finish picker');
  const relative='./'+encodeURIComponent(target);
  assert.equal(await d.read(url,'value'),relative);
  assert.equal(await d.read(display,'value'),chosen);
  await shot('link-file-relative');
  await d.click(ok+':enabled');
  const links=w=>w.blocks[4].runs.filter(r=>r.href).map(r=>[r.text,r.href]);
  const file=w=>w.blocks[4].text===word.blocks[4].text&&links(w).length===1&&links(w)[0][1]===relative&&links(w)[0][0]===chosen;
  await until(async()=>file(await d.word()),'selected word retains a relative destination');
  await d.roundtrip(w=>!links(w).length,file);
  const nonOpening=d.p+' a[data-word-direct-link='+JSON.stringify(relative)+']:not([href])';
  await d.observe(nonOpening);
  await d.clickGlyph(d.p,8);
  await open();
  await d.click(control('电子邮件地址'));
  await d.type(modal+'input[type=email]','qa@example.invalid');
  const subject='交接记录 #2 & 进度';
  await d.type(modal+'input[aria-label="主题"]',subject);
  const mail='mailto:qa@example.invalid?subject='+encodeURIComponent(subject);
  assert.equal(await d.read(display,'value'),mail);
  await shot('link-mail-display');
  await d.click(display);
  await evaluate(ui(display)+'.select()');
  await d.typing('核对');
  assert.equal(await d.read(display,'value'),'核对');
  await d.click(ok+':enabled');
  const pair=[[chosen,relative],['核对',mail]];
  const both=w=>JSON.stringify(links(w))===JSON.stringify(pair);
  await until(async()=>links(await d.word()).length===2,'two independent hyperlink relationships');
  assert.deepEqual(links(await d.word()),pair);
  await d.roundtrip(file,both);
  await saveDocument();
  const pack=unzipSync(readFileSync(join(project,source)));
  const rels=strFromU8(pack['word/_rels/document.xml.rels']);
  const native=rels.match(/<[^<>]*Relationship\s[^>]*>/gu).filter(l=>l.includes('/hyperlink"'));
  for(const href of [relative,mail])assert.equal(native.filter(l=>l.includes('Target="'+href+'"')&&l.includes('TargetMode="External"')).length,1);
  assert.ok(!rels.includes(project)&&!rels.includes('file:///'));
  await reopenSavedOffice(source,d.p);
  await d.observe(nonOpening);
  const after=await d.word();
  assert.deepEqual(links(after),pair);
  assert.deepEqual(after.blocks.map(b=>b.text),word.blocks.map((b,i)=>i===4?b.text.slice(0,8)+'核对'+b.text.slice(8):b.text));
  assert.equal(peer.check(),peer.hash);
  assert.deepEqual(readFileSync(join(project,target)),readFileSync(join(project,other)));
  d.record('local-links',source,{source:original.hash,compiled:original.check(),peer:peer.hash,target,relative,mail,native,links:links(after)});
  await shot('link-reopened');
  passed('UI-T147');
}
