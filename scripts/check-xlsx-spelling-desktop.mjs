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

export async function checkXlsxSpelling({openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,shot,hit,resize,
  project,savedChecklistSamples,host,mouseClick,pressEnter,ui,gridValue,passed}) {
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
    await until(()=>evaluate(`${ui(nameBox)}?.value === ${JSON.stringify(range)}`),'selected range is located');
  }
  async function spellcheck(range) {
    await hit('edit the worksheet','.document-mode[aria-label="编辑"]');
    await select(range);
    await clickReady('.document-ribbon [role=tab][aria-label="审阅"]','show the Review ribbon');
    await clickReady('.document-ribbon button[aria-label="拼写检查"]:not(:disabled)','run the system spelling check');
    await wait(dialog+' [data-spelling-status=findings]','spelling service presents findings');
  }

  await resize(1740,1000);
  await openOffice(filename,grid);
  await visible('B4','Check teh route marker.');
  await visible('B5','Please recieve the permit.');
  await spellcheck('B4:B8');
  await wait(issue('teh'),'the real dictionary flags teh inside B4');
  await wait(suggestion('the'),'macOS suggests the for teh');
  assert.equal(await evaluate(`${ui(dialog+' header small')}.textContent.trim()`),'B4:B8');
  assert.match(await evaluate(`${ui(dialog+' [data-spelling-status]')}.textContent`),/2 个纯文本单元格.*2 处/u);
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
  await wait(dialog+' [data-spelling-status=complete]','completed after both plain-text findings are applied');
  await visible('B6','Please recieve the permit.');
  await visible('B7','Inspect teh berth.');
  await clickReady(button('关闭'),'close native spelling results');
  await saveDocument();
  const path=join(project,filename);
  const zip=unzipSync(readFileSync(path));
  const native=Buffer.from(zip['xl/worksheets/sheet1.xml']).toString();
  assert.match(native,/<x:c r="B4"[^>]*t="inlineStr"><x:is><x:t>Check the route marker\.<\/x:t>/u);
  assert.match(native,/<x:c r="C4"[^>]*t="s"><x:v>0</u);
  assert.match(native,/<x:f>"Please recieve the permit\."<\/x:f>/u);
  assert.match(native,/<x:rPr><x:b\/><\/x:rPr>/u);
  await reopenSavedOffice(filename,grid);
  await visible('B4','Check the route marker.');
  await visible('B5','Please receive the permit.');
  await visible('B6','Please recieve the permit.');
  await visible('B7','Inspect teh berth.');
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
  passed('XLSX-E107');
}
