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
import { unzipSync } from 'fflate';

const filename='xlsx-128-worksheet-spelling-selection.xlsx';
export const xlsxSpellingFixtures=[filename];
const grid='.worksheet-grid:not([hidden])';
const sheet='Intake notes';
const dialog='.sheet-spelling[role=dialog]';
const nameBox='.worksheet-formula-editing > input:first-child';
const button=caption=>dialog+' button[aria-label='+JSON.stringify(caption)+']';
const issue=word=>dialog+' [data-spelling-word='+JSON.stringify(word)+']';
const suggestion=word=>dialog+' [data-spelling-suggestion='+JSON.stringify(word)+']';
const apply=button('应用更正');
const language='.sheet-spelling-language',proof='.sheet-proof-tools';
const command=name=>'.document-ribbon:not([hidden]) button[aria-label='+JSON.stringify(name)+']:not(:disabled)';
const panelButton=(root,name)=>root+' button[aria-label='+JSON.stringify(name)+']';
const item=name=>'[role^=menuitem][aria-label='+JSON.stringify(name)+']';
const checking=dialog+' [data-spelling-status=findings]';

export async function checkXlsxSpelling({openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,shot,hit,resize,
  project,savedChecklistSamples,host,mouseClick,pressEnter,ui,gridValue,passed,call}) {
  const wait=(selector,caption)=>until(()=>evaluate('Boolean('+ui(selector)+')'),caption);
  const visible=(ref,value)=>gridValue(sheet,ref,value);
  async function clickReady(selector,caption) {
    await until(()=>evaluate(`new Promise(resolve=>{
      const item=${ui(selector)};
      requestAnimationFrame(()=>requestAnimationFrame(()=>{
        if (!item?.isConnected || item!==${ui(selector)}) { resolve(false); return; }
        const rect=item.getBoundingClientRect();
        const target=document.elementFromPoint(rect.left+rect.width/2,rect.top+rect.height/2);
        resolve(Boolean(target && item.contains(target)));
      }));
    })`),caption+' receives pointer input');
    await mouseClick(selector);
  }
  async function select(range) {
    await until(()=>evaluate(`new Promise(resolve=>{const node=${ui(nameBox)}; requestAnimationFrame(()=>resolve(node?.isConnected&&node===${ui(nameBox)}));})`),
      'worksheet reference field is stable');
    await pressEnter(nameBox,range);
    await until(()=>evaluate(`${ui(nameBox)}?.value === ${JSON.stringify(range.split(`:`)[0])}`),'selected range is located');
  }
  const closed=selector=>until(()=>evaluate('!'+ui(selector)),'close '+selector);
  const state=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const snapshot=async name=>{
    await evaluate('Promise.all([...document.querySelectorAll(".popup-enter")].flatMap(el=>el.getAnimations().map(a=>a.finished.catch(()=>{}))))');
    await shot('xlsx-128-'+name);
  };
  async function review(range) {
    if(!await evaluate('Boolean('+ui('.worksheet-formula-editing')+')'))
      await hit('edit the worksheet','.document-mode[aria-label="编辑"]');
    await select(range);
    await clickReady('.document-ribbon [role=tab][aria-label="审阅"]','show the Review ribbon');
  }
  async function spellcheck(range) {
    await review(range);
    await clickReady(command('拼写检查'),'run the system spelling check');
    await wait(checking,'spelling service presents findings');
  }
  async function expectIssue(cell,word,count){
    await wait(issue(word),'native spelling finding '+word+' in '+cell);
    await wait(button(cell),'spelling location '+cell);
    assert.match(await evaluate(ui(checking)+'.textContent'),new RegExp(count+' 处拼写'));
  }
  async function restoreOriginal(){
    await visible('B4','Check teh route marker.');
    await visible('B5','Please recieve the permit.');
    await visible('B6','Please recieve the permit.');
    await visible('B7','Inspect teh berth.');
    await visible('B8','42');
    await visible('C4','Check teh route marker.');
  }

  await resize(1740,1000);
  await openOffice(filename,grid);
  await restoreOriginal();
  await review('B4:B8');
  const original=await state();
  await clickReady(command('校对'),'open local proofing controls');
  for(const label of ['通用校对','批量校对','添加正词','添加错词','词库管理','设置','关闭'])
    await wait(panelButton(proof,label),'proofing operation '+label);
  await snapshot('proof');
  await clickReady(panelButton(proof,'关闭'),'return from proofing to Review');
  await closed(proof);
  await clickReady(command('拼写检查菜单'),'open spelling options');
  await wait(item('拼写检查(S)…'),'spelling menu command');
  const height=control=>evaluate(ui(item(control))+'.getBoundingClientRect().height');
  assert.ok(await height('设置拼写检查语言(C)…')<=await height('拼写检查(S)…')+2,'menu captions fit a single line');
  await snapshot('menu');
  await clickReady(item('设置拼写检查语言(C)…'),'open spelling language selection');
  await wait(panelButton(language,'设为默认'),'default language available');
  assert.match(await evaluate(ui(language)+'.textContent'),/英语|English/u);
  await snapshot('language');
  await clickReady(panelButton(language,'设为默认'),'set spelling language as default');
  await snapshot('language-default');
  await clickReady(panelButton(language,'关闭'),'close language settings');
  await closed(language);
  await clickReady(command('拼写检查菜单'),'reopen spelling menu');
  await clickReady(item('拼写检查(S)…'),'check the selection from the spelling menu');
  await expectIssue('B4','teh',3);
  await snapshot('before-ignore');
  await clickReady(button('全部忽略'),'ignore both teh occurrences in this scan');
  await expectIssue('B5','recieve',1);
  await snapshot('ignore-all');
  await clickReady(button('取消'),'cancel without applying any suggestions');
  await closed(dialog);
  assert.equal((await state()).revision,original.revision,'language and ignore do not edit the document');
  await restoreOriginal();

  // Send the native shortcut to the active grid, retaining the original multi-cell selection.
  await select('B4:B8');
  await evaluate(ui(grid+' [data-active-pane] .worksheet-scroll')+'.focus({preventScroll:true})');
  for(const type of ['rawKeyDown','keyUp'])await call('Input.dispatchKeyEvent',{
    type,key:'F7',code:'F7',windowsVirtualKeyCode:118,nativeVirtualKeyCode:98});
  await expectIssue('B4','teh',3);
  await snapshot('shortcut');
  await clickReady(suggestion('the'),'select simultaneous correction for both runs');
  await clickReady(button('全部更改')+':not(:disabled)','apply all identical misspellings as one transaction');
  await visible('B4','Check the route marker.');
  await visible('B7','Inspect the berth.');
  await visible('B5','Please recieve the permit.');
  await visible('C4','Check teh route marker.');
  await expectIssue('B5','recieve',1);
  assert.equal((await state()).cursor,original.cursor+1);
  await snapshot('change-all');
  await clickReady(button('取消'),'finish change-all without modifying the other word');
  await closed(dialog);
  await saveDocument();
  const batchPath=join(project,filename);
  if(savedChecklistSamples)copyFileSync(batchPath,join(savedChecklistSamples,'xlsx128-worksheet-spelling-change-all.xlsx'));
  assert.equal((await state()).cursor,original.cursor+1,'saving preserves the single undo step');
  await snapshot('change-all-saved');
  await clickReady('.office-quick-actions button[aria-label="撤销"]:not(:disabled)','undo both spelling edits once');
  await restoreOriginal();
  assert.equal((await state()).cursor,original.cursor);
  await snapshot('change-all-undo');

  // Test mixed CJK, English and numbers against the original B5:B8 before individual corrections.
  const mixed='中文 Check teh route marker. 42';
  const stagedId=await activeDocument();
  await host.runtime.dispatch('document.command',{id:stagedId,revision:(await state()).revision,
    command:{kind:'sheet.setTypedCell',sheetId:'workbook:sheet:1',cell:'B4',
      content:{kind:'inlineString',value:{kind:'plain',text:mixed}}}});
  await visible('B4',mixed);
  const staged=await state();
  await spellcheck('B4:B8');
  await expectIssue('B4','teh',3);
  await wait(suggestion('the'),'suggest the within a mixed-language note');
  assert.equal(await evaluate(ui(dialog+' .sheet-spelling-excerpt')+'.textContent'),mixed);
  await snapshot('mixed');
  await clickReady(button('忽略'),'skip just this occurrence of teh');
  await expectIssue('B5','recieve',2);
  await snapshot('mixed-ignore');
  await clickReady(button('取消'),'cancel the mixed text check');
  await closed(dialog);
  await wait(grid+' .worksheet-active-cell[data-cell="B5"]','cancel keeps B5 active');
  assert.equal(await evaluate(ui(nameBox)+'.value'),'B4:B8','cancel retains the original multi-cell scope');
  assert.equal((await state()).revision,staged.revision,'ignore and cancel preserve mixed text revision');
  await visible('B4',mixed);
  await visible('B7','Inspect teh berth.');
  await snapshot('mixed-cancel');
  await host.runtime.dispatch('document.command',{id:stagedId,revision:staged.revision,direction:'undo'});
  await restoreOriginal();

  await spellcheck('B4:B8');
  await expectIssue('B4','teh',3);
  await wait(suggestion('the'),'macOS suggests the for teh');
  assert.equal(await evaluate(`${ui(dialog+' header small')}.textContent.trim()`),'B4:B8');
  assert.match(await evaluate(`${ui(checking)}.textContent`),/3 处文本.*3 处/u);
  await clickReady(button('下一处')+':not(:disabled)','move to the next spelling finding');
  await wait(issue('recieve'),'the real dictionary flags recieve in B5');
  await wait(suggestion('receive'),'macOS suggests receive');
  await clickReady(button('上一处')+':not(:disabled)','return to the prior spelling finding');
  await wait(issue('teh'),'the first native occurrence is selected');
  await shot('xlsx-128-native-selected-range-spelling');
  await clickReady(suggestion('the'),'choose the system suggested correction');
  await clickReady(apply+':not(:disabled)','apply selected spelling correction to B4');
  await visible('B4','Check the route marker.');
  await visible('C4','Check teh route marker.');
  await wait(issue('recieve'),'corrections rescan the original range and advance to B5');
  await clickReady(suggestion('receive'),'choose the B5 spelling correction');
  await clickReady(apply+':not(:disabled)','apply selected spelling correction to B5');
  await visible('B5','Please receive the permit.');
  await expectIssue('B7','teh',1);
  await snapshot('rich-text');
  await clickReady(suggestion('the'),'correct a word spanning the bold and normal runs');
  await clickReady(apply+':not(:disabled)','apply correction to B7');
  await visible('B7','Inspect the berth.');
  await wait(dialog+' [data-spelling-status=complete]','completed all three corrections');
  await wait(button('否'),'offer to continue beyond the selected range');
  await snapshot('complete');
  await clickReady(button('否'),'keep the completed selection only');
  await visible('B6','Please recieve the permit.');
  await visible('B8','42');
  await visible('C4','Check teh route marker.');
  await snapshot('stop-at-selection');
  await clickReady(button('关闭'),'close native spelling results');
  await saveDocument();
  const path=join(project,filename);
  const zip=unzipSync(readFileSync(path));
  const native=Buffer.from(zip['xl/worksheets/sheet1.xml']).toString();
  assert.match(native,/<x:c r="B4"[^>]*t="inlineStr"><x:is><x:t>Check the route marker\.<\/x:t>/u);
  assert.match(native,/<x:c r="C4"[^>]*t="s"><x:v>0</u);
  assert.match(native,/<x:f>"Please recieve the permit\."<\/x:f>/u);
  const rich=native.match(/<x:c r="B7"[^>]*>(.*?)<\/x:c>/su)?.[1];
  assert.ok(rich,'B7 retains native rich text');
  const runs=[...rich.matchAll(/<x:r>(.*?)<\/x:r>/gsu)].map(m=>m[1]);
  assert.equal(runs.length,2,'preserve the original two formatting runs');
  assert.match(runs[0],/<x:b\s*\/>/u);
  assert.match(runs[0],/<x:t[^>]*>Inspect th<\/x:t>/u);
  assert.doesNotMatch(runs[1],/<x:b[\s/>]/u);
  assert.match(runs[1],/<x:t[^>]*>e berth\.<\/x:t>/u);
  await reopenSavedOffice(filename,grid);
  await visible('B4','Check the route marker.');
  await visible('B5','Please receive the permit.');
  await visible('B6','Please recieve the permit.');
  await visible('B7','Inspect the berth.');
  await visible('B8','42');
  await visible('C4','Check teh route marker.');
  await shot('xlsx-128-native-spelling-reopened');
  if (savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx128-worksheet-spelling-saved-reopened.xlsx'));

  await spellcheck('C4');
  await wait(issue('teh'),'the unmodified alias is still highlighted when selected');
  const id=await activeDocument();
  const previous=await host.runtime.dispatch('document.status',{id});
  await host.runtime.dispatch('document.command',{id,revision:previous.revision,command:{kind:'sheet.setTypedCell',sheetId:'workbook:sheet:1',
    cell:'C4',content:{kind:'inlineString',value:{kind:'plain',text:'Check teh new marker.'}}}});
  await clickReady(apply+':not(:disabled)','try stale spelling correction after another workbook revision');
  await until(()=>evaluate(`(() => {
    const state=${ui(dialog+' [data-spelling-status=error]')};
    return state && !${ui(apply)} && /版本|重新检查/u.test(state.textContent);
  })()`),'stale spelling finding must be scanned again');
  const now=await host.runtime.dispatch('document.status',{id});
  assert.equal(now.revision,previous.revision+1);
  await visible('C4','Check teh new marker.');
  await shot('xlsx-128-stale-spelling-correction-rejected');
  await clickReady(button('关闭'),'close rejected spelling correction');
  await host.runtime.dispatch('document.command',{id,revision:now.revision,direction:'undo'});
  await visible('C4','Check teh route marker.');
  passed('XLSX-E107');
}
