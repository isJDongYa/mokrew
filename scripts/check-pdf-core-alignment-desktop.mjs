import assert from 'node:assert/strict';
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';

const source='pdf-09-page-organization.pdf';
export const pdfCoreAlignmentFixtures=[source];
export async function checkPdfCoreAlignmentDesktop({openOffice,activeDocument,host,evaluate,resize,hit,ui,until,shot,project,savedChecklistSamples}){
  await resize(1460,948);
  const reference=join(project,'pdf-k207-middle-insert.pdf');
  const left=join(project,source);
  const bytes=readFileSync(left);
  copyFileSync(left,reference);
  await openOffice(source,'canvas.pdf-page');
  const main=await activeDocument();
  const send=(action,args)=>host.runtime.dispatch(action,args);
  const {id}=await send('document.open',{path:reference,editor:true});
  await send('document.mode',{id,edit:true});
  const status=id=>send('document.status',{id});
  const modify=async edit=>send('document.pdfEdit',{id,revision:(await status(id)).revision,edit});
  await modify({operation:'insertBlankPage',position:3,width:390,height:610});
  for(const direction of ['undo','redo'])await send('document.command',{id,direction});
  await send('document.save',{id});
  await send('document.discard',{id});
  const revised=readFileSync(reference);
  assert.ok(revised.subarray(0,bytes.length).equals(bytes));
  const before=await status(main);
  const dialog='.pdf-compare-dialog[open]';
  const button=title=>' button[aria-label='+JSON.stringify(title)+']:enabled';
  const state=()=>evaluate(`(()=>{const dialog=${ui(dialog)};
    if(!dialog||dialog.querySelector('.pdf-compare-content').ariaBusy!=='false')return;
    return {pages:[...dialog.querySelectorAll('.pdf-compare-sheet')].map(n=>Number(n.dataset.page)),
      status:dialog.querySelector('.pdf-compare-status').textContent};
  })()`);
  const result=[];
  const check=async(a,b,phrase)=>{
    const match=await until(async()=>{
      const row=await state();
      return row?.pages.join(',')===[a,b].join(',')&&row.status.includes(phrase)&&row;
    },'render comparison '+a+' to '+b+' '+phrase);
    result.push(match);
  };
  await hit('choose a second real file from the workspace','.document-reading-controls:not([hidden])'+button('比对 PDF'));
  const picker='.path-picker[open]';
  await hit('open the saved revision with an inserted page',picker+' .path-picker-row[data-path='+JSON.stringify(reference)+']');
  await hit('confirm the reference file',picker+button('确认'));
  await check(1,1,'变化像素');
  const compare=caption=>hit(caption,dialog+button(caption));
  await compare('自动对齐');await check(1,1,'本页相同');
  await compare('下一组页面');await check(2,2,'本页相同');
  await compare('下一组页面');await check(0,3,'插入');
  await shot('k207-inserted-page');
  await compare('下一组页面');await check(3,4,'本页相同');
  await shot('k207-matched-after-insertion');
  await compare('上一组页面');await check(0,3,'插入');
  await compare('自动对齐');await check(0,3,'变化像素');
  await compare('关闭比对');
  assert.equal((await status(main)).revision,before.revision);
  assert.deepEqual(readFileSync(left),bytes);
  assert.deepEqual(readFileSync(reference),revised);
  const dest=savedChecklistSamples??project;
  writeFileSync(join(dest,'pairs.json'),JSON.stringify(result,null,2));
  copyFileSync(reference,join(dest,'09-aligned-reference.pdf'));
  console.log('Measured PDF-K-207',JSON.stringify(result));
}
