import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';
import {sample} from './check-docx-paragraph-geometry-desktop.mjs';
import {clickWordRibbon} from './docx-ribbon-controls.mjs';

export const dualFiles=['docx-04-multilingual-formatting.docx'];
const labels=['Main focus 417','Second focus 912','Shared status draft'];
const amended='Shared status confirmed';
const targets=['A6290401','A6290402','A6290403'].map(k=>'word:para:'+k);
const line=id=>'p[data-paragraph="'+id+'"]';

export async function checkSharedViewport(ctx){
  const {evaluate,call,mouseClick,until,shot,passed,ui}=ctx;
  const {test,d,start,capture}=sample(ctx,dualFiles[0],'dual-viewport');
  const prefix=labels.map((text,i)=>'<w:p w14:paraId="'+targets[i].slice(-8)+'"><w:r><w:t>'+text+'</w:t></w:r></w:p>').join('');
  test.prepare(xml=>xml.replace('<w:body>','<w:body>'+prefix));
  await start();
  const initial=await d.status();
  const peerWindows=async()=>(await call('Target.getTargets')).targetInfos.filter(t=>t.type==='page'&&t.url==='about:blank');
  const existing=new Set((await peerWindows()).map(t=>t.targetId));
  await evaluate(`(()=>{
    const open=window.open;
    window.open=function(...args){
      const child=open.call(window,...args);
      if(args[1]?.startsWith('mokrew-word-')){
        window.secondaryProbe=child;
        window.open=open;
      }
      return child;
    };
  })()`);
  await mouseClick('.document-ribbon:not([hidden]) [data-office-tab="view"]');
  await clickWordRibbon(ctx,'button[aria-label="新建窗口"]:enabled');
  const child=await until(async()=>(await peerWindows()).find(t=>!existing.has(t.targetId)),'a new native child window');
  const childDocument='window.secondaryProbe.document';
  const select=(document,index,start,end)=>evaluate(`(()=>{
    const doc=${document},p=doc.querySelector(${JSON.stringify('.document-body '+line(targets[index]))});
    const text=doc.createTreeWalker(p,NodeFilter.SHOW_TEXT).nextNode();
    doc.getSelection().setBaseAndExtent(text,${start},text,${end});
    return doc.getSelection().toString();
  })()`);
  const observe=()=>evaluate(`(()=>{
    const sample=doc=>{
      const selection=doc.getSelection();
      const paragraph=selection.anchorNode?.parentElement?.closest('[data-paragraph]')?.dataset.paragraph;
      const page=doc.querySelector('.document-body .office-page');
      const text=doc.querySelector(${JSON.stringify('.document-body '+line(targets[2]))})?.textContent;
      const zoom=doc.querySelector('.word-zoom-controls input[data-zoom]')?.value||
        [...doc.querySelectorAll('.panel-toolbar button')].find(button=>button.textContent.includes('%'))?.textContent;
      return {selection:selection.toString(),paragraph,zoom,scale:page?.getBoundingClientRect().width,text};
    };
    return {primary:sample(document),secondary:sample(${childDocument})};
  })()`);
  const press=label=>evaluate(childDocument+'.querySelector('+JSON.stringify('button[aria-label="'+label+'"]')+').click()');
  const state=async(label,text)=>{
    const view=await until(async()=>{
      const both=await observe();
      return both.primary.text===text&&both.secondary.text===text&&both;
    },'both views show the committed paragraph '+label);
    const agent=await test.read({scope:'paragraph',id:targets[2]});
    assert.equal(agent.text,text);
    console.log(label,JSON.stringify(view));
    await capture(label,{...view,agent:agent.text,child:child.targetId,primaryId:initial.id});
    return view;
  };
  await until(()=>evaluate('Boolean('+childDocument+'.querySelector('+JSON.stringify(line(targets[1])+'[data-word-child-editor]')+'))'),'mount the independent child text editor');
  assert.equal(await select('document',0,0,4),'Main');
  assert.equal(await select(childDocument,1,0,6),'Second');
  const base=await state('initial',labels[2]);
  assert.equal(base.primary.selection,'Main');assert.equal(base.primary.paragraph,targets[0]);
  assert.equal(base.secondary.selection,'Second');assert.equal(base.secondary.paragraph,targets[1]);
  assert.equal(await select(childDocument,1,13,16),'912');
  await press('放大');
  await until(async()=>(await observe()).secondary.scale>base.secondary.scale,'only the child zooms in');
  const zoomed=await state('zoom',labels[2]);
  assert.deepEqual(zoomed.primary,base.primary);
  assert.equal(zoomed.secondary.selection,'912');
  assert.equal(zoomed.secondary.zoom,'110%');
  assert.notEqual(zoomed.secondary.scale,zoomed.primary.scale);
  const unchanged=await d.status();
  for(const key of ['id','revision','cursor','dirty','historyNode'])assert.equal(unchanged[key],initial[key]);
  await shot('dual-view-zoom');
  await test.edit({kind:'word.editTextSelection',paragraphId:targets[2],startOffset:14,endOffset:19,text:'confirmed'});
  const edit=await state('edit',amended);
  assert.equal(edit.secondary.zoom,zoomed.secondary.zoom);
  assert.equal((await d.status()).revision,initial.revision+1);
  await press('撤销');await state('undo',labels[2]);
  await press('重做');await state('redo',amended);
  const rapid = amended + ' 123';
  // Do not yield to the first command before the last input and Save have been sent.
  const issued = await evaluate(`(() => {
    const doc = ${childDocument}, p = doc.querySelector(${JSON.stringify(line(targets[2])+'[data-word-child-editor]')});
    if (!p) return false;
    p.focus();
    const selection = doc.getSelection();
    selection.selectAllChildren(p);
    selection.collapseToEnd();
    for (const value of [' 1', '2', '3']) if (!doc.execCommand('insertText', false, value)) return false;
    document.querySelector('.office-quick-actions button[aria-label="保存"]').click();
    return p.textContent;
  })()`);
  assert.equal(issued, rapid);
  try {
    await state('child input before save', rapid);
  } catch (error) {
    const raw = strFromU8(unzipSync(readFileSync(join(ctx.project,dualFiles[0])))['word/document.xml']);
    const pos = raw.indexOf(targets[2].slice(-8));
    const agent = await test.read({scope:'paragraph',id:targets[2]});
    const details = { ...await observe(), text: agent.text, issued, archived: raw.slice(pos, pos + 240),
      notice: await evaluate('document.querySelector("#notice")?.innerText') };
    await capture('inconsistent child write', details);
    console.error(JSON.stringify(details));
    throw error;
  }
  await until(async () => !(await d.status()).dirty, 'a single save drains all child edits');
  const onDisk = strFromU8(unzipSync(readFileSync(join(ctx.project,dualFiles[0])))['word/document.xml']);
  const written = onDisk.split('w14:paraId="' + targets[2].slice(-8) + '"')[1]?.split('</w:p>')[0];
  assert.equal([...(written ?? '').matchAll(/<w:t(?: [^>]*)?>([^<]+)<\/w:t>/gu)].map(m => m[1]).join(''), rapid);
  await capture('all child edits persisted', { text: rapid });
  await press('关闭窗口');
  await until(async()=>!(await peerWindows()).some(p=>p.targetId===child.targetId),'close only the child');
  await ctx.reopenSavedOffice(dualFiles[0], '.document-body .office-page');
  const xml = strFromU8(unzipSync(readFileSync(join(ctx.project,dualFiles[0])))['word/document.xml']);
  assert.ok(xml.includes('confirmed'));
  const cold=await test.read({scope:'paragraph',id:targets[2]});
  assert.equal(cold.text,rapid);
  await until(()=>evaluate(ui('.document-body '+line(targets[2]))+'?.textContent==='+JSON.stringify(rapid)),'reopen the shared edit');
  await capture('cold',{agent:cold.text,closed:true});
  await shot('dual-view-reopened');
  passed('DOCX-07-BD-11');
}
