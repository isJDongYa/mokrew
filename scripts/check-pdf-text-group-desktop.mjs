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

const fixture='pdf-01-operations-report.pdf';
export const pdfTextGroupFixtures=[fixture];

export async function checkPdfTextGroupDesktop({activeDocument,call,evaluate,hit,host,openOffice,project,reopenSavedOffice,
  resize,saveDocument,savedChecklistSamples,shot,ui,until,valueOf,waitForForm}) {
  const stage='.pdf-stage[data-page="1"]:not([hidden])';
  const paper=stage+' canvas.pdf-page';
  const native=stage+' .pdf-text [data-office-pdf-text]';
  const frame=stage+' .pdf-text-block-transform';
  const move=frame+' [data-pdf-text-block-handle="move"]';
  const source=join(project,fixture);
  const original=readFileSync(source);
  const preview=async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1,textHitGeometry:true})).content.pages[0];
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const names=[
    'Record NB-001 belongs to the North Bay field series.',
    'The monitoring log retains a readable inspection result.',
    'Verify that selecting this line uses the PDF text layer.',
  ];
  const read=async()=> (await preview()).textItems.filter(item=>names.includes(item.text));
  const label=(value)=>'button[aria-label='+JSON.stringify(value)+']';
  const ribbon=(value)=>'.document-ribbon '+label(value)+':enabled';
  const toolbar=(value)=>'.office-quick-actions '+label(value)+':enabled';
  const group=()=>until(()=>evaluate(ui('.pdf-selection-status')+'?.textContent.includes("2 个文字块") && Boolean('+ui(stage+' .pdf-group-text-block')+')'),
    'show the primary selected text block and the secondary group outline');
  const key=async(key,code,windowsVirtualKeyCode)=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code,windowsVirtualKeyCode});
  };
  async function runPoint(text) {
    return until(()=>evaluate('(() => {const node=[...document.querySelectorAll('+JSON.stringify(native)+')].find(span=>span.textContent==='+
      JSON.stringify(text)+');if(!node?.firstChild)return;const b=node.getBoundingClientRect();'
      +'for(const offset of [.08,.22,.37,.64]) {const x=b.left+b.width*offset,y=b.top+b.height*.6;'
      +'if(node.contains(document.elementFromPoint(x,y))) return {x,y};}})()'),'locate the selected native glyph for '+text);
  }
  const mouse=(type,at,modifiers=0,count=1)=>call('Input.dispatchMouseEvent',{type,...at,button:'left',
    buttons:type==='mouseReleased'?0:1,clickCount:type==='mouseMoved'?0:count,modifiers});
  async function choose(text,extend=false,count=1) {
    const at=await runPoint(text);
    for(let step=1;step<=count;step++) {
      await mouse('mousePressed',at,extend?4:0,step);
      await mouse('mouseReleased',at,extend?4:0,step);
    }
  }
  async function handle() {
    return until(()=>evaluate('(() => {const node='+ui(move)+';if(!node)return;const b=node.getBoundingClientRect();'
      +'const x=b.left+b.width/2,y=b.top+b.height/2;return node.contains(document.elementFromPoint(x,y)) && {x,y};})()'),
      'locate the main block move handle');
  }
  const pageScale=()=>evaluate(ui(paper)+'.getBoundingClientRect().width/612');
  const baseline=await (async()=>{
    await resize(1630,1080);
    await openOffice(fixture,paper);
    await hit('fit the full PDF page','button[aria-label="适应整页"]');
    await hit('enable native editing','button.document-mode[aria-label="编辑"]');
    await hit('switch to PDF content editing','.document-ribbon [role=tab][aria-label="编辑"]');
    const lines=await read();
    assert.equal(lines.length,3);
    return names.map(name=>lines.find(item=>item.text===name));
  })();
  await choose(names[0]);
  await choose(names[1],true);
  await group();
  assert.equal(await evaluate('document.querySelectorAll('+JSON.stringify(frame+' [data-pdf-text-block-handle]')+').length'),1);
  await shot('pdf-native-text-block-group');

  let from=await handle();
  let scale=await pageScale();
  const conflict={x:from.x+(baseline[2].x-baseline[1].x)*scale,y:from.y+(baseline[1].y-baseline[2].y)*scale};
  await mouse('mousePressed',from);
  await mouse('mouseMoved',conflict,1);
  await until(()=>evaluate(ui('.pdf-text-overlap-message:not([hidden])')+'?.textContent.includes("正文重叠")'),'signal the temporary overlap with an unselected block');
  await shot('pdf-native-text-block-overlap');
  await key('Escape','Escape',27);
  await mouse('mouseReleased',conflict,1);
  assert.equal((await status()).cursor,0);

  from=await handle();
  scale=await pageScale();
  const aligned={...from,x:from.x-(baseline[1].x-1.2)*scale};
  await mouse('mousePressed',from);
  await mouse('mouseMoved',aligned);
  await until(()=>evaluate('Boolean('+ui(stage+' .pdf-alignment-guides line[x1="0"][x2="0"]')+')'),
    'show a guide at the actual page edge before moving the text group');
  await shot('pdf-native-text-group-page-edge-guide');
  await key('Escape','Escape',27);
  await mouse('mouseReleased',aligned);
  await until(()=>evaluate('!'+ui(stage+' .pdf-alignment-guides')),'cancel and clear the temporary native text guide');
  assert.equal((await status()).cursor,0);

  from=await handle();
  scale=await pageScale();
  const shifted={x:from.x+21*scale,y:from.y-14*scale};
  await mouse('mousePressed',from);
  await mouse('mouseMoved',shifted,1);
  await mouse('mouseReleased',shifted,1);
  const moved=await until(async()=>{
    const lines=await read();
    const actual=names.map(name=>lines.find(item=>item.text===name));
    return actual.slice(0,2).every((item,index)=>item && Math.abs(item.x-baseline[index].x-21)<.3
      && Math.abs(item.y-baseline[index].y-14)<.3) && actual;
  },'move only the two selected native blocks by the same amount');
  assert.deepEqual([moved[2].x,moved[2].y],[baseline[2].x,baseline[2].y]);
  assert.equal((await status()).cursor,1);
  await group();
  await hit('change the font size for the chosen text blocks',ribbon('设置文字块字号'));
  await valueOf('.form-popover input[aria-label="字号（pt）"]','15');
  await hit('apply text formatting across the group','.form-popover button[type=submit]');
  await waitForForm();
  await until(async()=> (await read()).filter(item=>names.slice(0,2).includes(item.text) && Math.abs(item.fontSize-15)<.01).length===2,
    'apply one native style transaction to both selected blocks');
  assert.equal((await read()).find(item=>item.text===names[2]).fontSize,baseline[2].fontSize);
  await hit('undo the group formatting',toolbar('撤销'));
  await until(async()=> (await read()).filter(item=>names.slice(0,2).includes(item.text) && Math.abs(item.fontSize-baseline[0].fontSize)<.01).length===2,
    'undo the native font changes as one operation');
  await group();
  await hit('request deletion of just the current block group',ribbon('删除所选文字块'));
  await hit('confirm the visible group count','[role=menuitem][aria-label="删除 2 个文字块"]');
  let deletionNotice;
  try {
    await until(async()=> {
      deletionNotice = await evaluate(ui('#notice')+'?.textContent') || deletionNotice;
      return (await read()).length===1;
    },'remove precisely the two chosen blocks');
  } catch (error) {
    await shot('pdf-native-text-group-deletion-failed');
    throw new Error((await read()).map(item=>item.text).join(' · ')+' (history '+(await status()).cursor+'). '+(deletionNotice||''),{cause:error});
  }
  assert.equal((await read())[0].text,names[2]);
  await hit('recover the deleted group',toolbar('撤销'));
  await until(async()=> (await read()).length===3,'restore the whole group before saving');
  await group();
  await hit('redo group deletion',toolbar('重做'));
  await until(async()=> (await read()).length===1,'remove the same blocks on redo');
  await hit('restore the selected objects again',toolbar('撤销'));
  await until(async()=> (await read()).length===3,'restore the original blocks after redo');
  await group();
  await shot('pdf-native-text-group-after-undo');
  await choose(names[0],false,2);
  const input=stage+' .pdf-inline-text-input';
  await until(()=>evaluate(ui(input)+'?.value.includes('+JSON.stringify(names[0])+') && document.activeElement==='+ui(input)),
    'enter only one block’s inline editor when double-clicked').catch(async error=>{
    await shot('pdf-native-text-group-insertion-failed');
    throw new Error(JSON.stringify(await evaluate('({input:'+ui(input)+'?.value,active:document.activeElement?.outerHTML.slice(0,160),'
      +'restriction:[...document.querySelectorAll('+JSON.stringify(native)+')].find(node=>node.textContent==='+JSON.stringify(names[0])+')?.title,'
      +'status:'+ui('.pdf-selection-status')+'?.textContent})')),{cause:error});
  });
  await key('Escape','Escape',27);
  assert.deepEqual(readFileSync(source),original);
  await saveDocument();
  if (savedChecklistSamples) copyFileSync(source,join(savedChecklistSamples,'pdf-native-text-group-reopened.pdf'));
  await reopenSavedOffice(fixture,paper);
  const reopened=await read();
  assert.deepEqual(reopened.map(item=>[item.text,item.x,item.y]),moved.map(item=>[item.text,item.x,item.y]));
  await shot('pdf-native-text-group-reopened');
  console.log('Verified native text group selection, overlap warning, joint move, selected formatting and deletion, history and actual reopened positions.');
}
