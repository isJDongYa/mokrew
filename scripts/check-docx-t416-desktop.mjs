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
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import assert from 'node:assert/strict';
import { localCompareFixtures, localDocxDriver } from './check-docx-visual-desktop.mjs';

export const t416Fixtures = localCompareFixtures;
const ribbon = '.document-ribbon:not([hidden])';
const action = label => ribbon + ' button[aria-label=' + JSON.stringify(label) + ']';
const view = ribbon + ' [data-office-tab=view]';
const home = ribbon + ' [data-office-tab=home]';
const main = '.office-center>.document-body';
const other = '.word-paired-body';
const target = 'word:para:00006002';
const line = ' p[data-paragraph="' + target + '"]';
const dialog = 'dialog.word-settings[open]';

export async function checkDocxT416(context) {
  const {resize,mouseClick,evaluate,shot,until,ui,activeDocument,saveDocument,reopenSavedOffice,passed,toggleMax,host} = context;
  const {scenario,observe,word,clickGlyph,cursor,press,record,roundtrip,select,fill,submit,status,history} = localDocxDriver(context);
  const [north,south] = t416Fixtures;
  const shown = (which,prefix) => evaluate('!!' + ui(which+line) + '?.textContent.startsWith(' + JSON.stringify(prefix) + ')');
  await resize(1670,990);
  await scenario(north);
  const northId = await activeDocument();
  await toggleMax(false);
  await scenario(south);
  const southId = await activeDocument();
  await mouseClick(view);
  await mouseClick(action('并排比较'));
  await until(()=>shown(other,'North'),'North preview');
  const switchToNorth = async () => {
    await mouseClick(view);
    await mouseClick(action('切换窗口'));
    await until(async()=>await activeDocument()===northId && await shown(main,'North') && await shown(other,'South'),'North owner and South peer');
  };
  await switchToNorth();
  const openSettings = async value => {
    await mouseClick(home);
    assert.equal(await select(main+line,main+line,0,5,true),'North');
    await mouseClick(action('段落设置'));
    await observe(dialog);
    // Zero spacing defaults to lines. The round trip below verifies points.
    await fill('spaceBeforeUnit','pt');
    await fill('spaceBefore',value);
  };
  const read = async id => (await host.runtime.dispatch('document.preview',{id})).content.word;
  const state = id => host.runtime.dispatch('document.status',{id});
  const original = await word();
  const peer = await read(southId);
  const peerBytes = readFileSync(join(context.project,south));
  assert.equal(original.blocks[1].id,peer.blocks[1].id,'The two documents deliberately reuse the same paragraph IDs');
  const assertPeer = async () => {
    assert.deepEqual((await read(southId)).blocks,peer.blocks,'South untouched');
    assert.equal((await state(southId)).cursor,0);
    assert.equal((await state(southId)).dirty,false);
  };
  const switchToSouth = async () => {
    await mouseClick(dialog+' button[aria-label="切换窗口"]');
    await until(async()=>await activeDocument()===southId && await shown(main,'South') && await shown(other,'North'),'South owner and North peer');
    assert.equal(await evaluate('!!'+ui(dialog)),false);
    await assertPeer();
  };
  const resumed = async value => {
    const result = await until(()=>evaluate(`(()=>{const modal=${ui(dialog)}; return modal ? {value:modal.querySelector('[name="spaceBefore"]').value,preview:modal.querySelector('.word-settings-preview')?.textContent} : document.querySelector('#notice')?.textContent})()`),'Resume settings on North only');
    assert.equal(result.value,String(value),JSON.stringify(result));
    assert.equal(await evaluate(ui(dialog+' [name="spaceBeforeUnit"]')+'.value'),'pt');
    assert.ok(result.preview.includes('North gate'),JSON.stringify(result));
  };
  const selected = () => evaluate(`(()=>{const s=getSelection();return {text:s.toString(),backward:s.anchorOffset>s.focusOffset,main:${ui(main+line)}.contains(s.anchorNode)}})()`);
  await openSettings(13);
  await shot('docx-t416-north-pending');
  await switchToSouth();
  await shot('docx-t416-south-with-peer');
  await switchToNorth();
  await resumed(13);
  await press('Escape','Escape',27);
  await until(()=>evaluate('!'+ui(dialog)),'Escape dismisses draft');
  await until(async()=>(await selected()).text==='North','Reverse North selection after cancellation');
  assert.deepEqual(await selected(),{text:'North',backward:true,main:true});
  assert.deepEqual((await word()).blocks,original.blocks);
  assert.equal((await status()).cursor,0);
  const notice = () => evaluate('document.querySelector("#notice").textContent');
  const stale = async step => {
    await until(async()=>(await notice()).includes('重新打开段落设置'),'Reject stale draft after '+step);
    assert.equal(await evaluate('!!'+ui(dialog)),false);
    await shot('docx-t416-reject-'+step);
    return notice();
  };
  // Use the active comparison to choose a different caret in A while A's draft is suspended.
  await openSettings(21);
  await switchToSouth();
  await clickGlyph(other+line,8);
  await until(async()=>await activeDocument()===northId && (await cursor())?.offset===8,'Return with a new North target');
  const replaced = await stale('selection');
  assert.deepEqual((await word()).blocks,original.blocks);
  assert.equal((await status()).cursor,0);
  await until(async()=>!await notice(),'Previous warning dismissed');

  // The agent edits A through the normal AST tool while the human is working in B.
  await openSettings(29);
  await switchToSouth();
  const revision = (await state(northId)).revision;
  const command = {kind:'word.editTextSelection',paragraphId:target,startOffset:6,endOffset:10,text:'Gate',expectedText:'gate'};
  const reply = await host.runtime.dispatch('tool.invoke',{workspace:context.workspace.id,name:'document_edit',input:{id:northId,revision,command}});
  assert.ok(reply.ok,reply.text);
  await switchToNorth();
  const revised = await stale('revision');
  assert.equal((await word()).blocks[1].text,'North Gate draft witness');
  assert.deepEqual((await word()).blocks[1].paragraphFormat,original.blocks[1].paragraphFormat);
  assert.equal((await status()).cursor,1,'Only the agent edit was committed');
  await assertPeer();
  await history('撤销');
  await until(async()=>(await status()).cursor===0 && await shown(main,'North gate'),'Undo agent edit');
  await until(async()=>!await notice(),'Agent warning dismissed');
  await openSettings(17);
  await switchToSouth();
  await switchToNorth();
  await resumed(17);
  await shot('docx-t416-north-resumed');
  await submit();
  const before = w => w.blocks[1].paragraphFormat?.spaceBefore===original.blocks[1].paragraphFormat?.spaceBefore;
  const after = w => w.blocks[1].paragraphFormat?.spaceBefore===17;
  assert.ok(after(await word()));
  await assertPeer();
  await roundtrip(before,after);
  await shot('docx-t416-north-reapplied');
  await saveDocument();
  // Suspend South's own draft and close its tab while North is active.
  await mouseClick(view);
  await mouseClick(action('切换窗口'));
  await until(async()=>await activeDocument()===southId && await shown(main,'South') && await shown(other,'North'),'Activate South');
  await mouseClick(home);
  assert.equal(await select(main+line,main+line,0,5,true),'South');
  await mouseClick(action('段落设置'));
  await fill('spaceBefore',33);
  await mouseClick(dialog+' button[aria-label="切换窗口"]');
  await until(async()=>await activeDocument()===northId && await shown(main,'North') && await shown(other,'South'),'Leave South pending');
  await assertPeer();
  await toggleMax(false);
  const tab = '.tab[data-document-id="'+southId+'"]';
  await context.hit('Close pending South tab',tab+' .tab-close');
  await until(()=>evaluate('!'+ui(tab)),'South hidden');
  const closed = await stale('closed');
  assert.ok(after(await word()));
  assert.equal((await status()).dirty,false);
  assert.deepEqual(readFileSync(join(context.project,south)),peerBytes);
  await reopenSavedOffice(north,main+line);
  const reopened = await word();
  assert.ok(after(reopened));
  assert.deepEqual(reopened.blocks.map(p=>p.text),original.blocks.map(p=>p.text));
  record('docx-t416-target',north,{peer:south,target,replaced,revised,closed,cancelled:13,saved:17});
  await shot('docx-t416-north-reopened');
  passed('DOCX-T-416');
}
