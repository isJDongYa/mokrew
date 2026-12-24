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
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';

export const flowFixtures=['arch07-flow-d0660ee7.docx'];
export async function checkDocxFlow(ctx) {
  const {openOffice,reopenSavedOffice,saveDocument,resize,hit,until,evaluate,activeDocument,host,
    savedChecklistSamples,project,workspace,shot}=ctx;
  const [name]=flowFixtures;
  const path=join(project,name);
  const digest=()=>createHash('sha256').update(readFileSync(path)).digest('hex');
  const original=digest();
  const paper='.document-body .office-page[data-document-page]';
  const first=paper+' p[data-paragraph]';
  await resize(1560,980);
  await openOffice(name,first);
  let id=await activeDocument();
  const dispatch=(op,args)=>host.runtime.dispatch('document.'+op,{id,workspace:workspace.id,...args});
  const ready=()=>evaluate('document.fonts.ready.then(()=>new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true)))))');
  const mode=async()=>{
    await ready();
    if ((await dispatch('status')).mode!=='edit') await hit('edit D','button.document-mode[aria-label="编辑"]');
    await until(()=>evaluate('!!document.querySelector(".document-body[data-word-paper-editor] p[data-paragraph]")'),'paper editing',60000);
    await ready();
  };
  await mode();
  if (!await evaluate('!!document.querySelector(".office-page[data-word-reflow]")')) {
    await hit('settle fonts','button.document-mode[aria-label="只读"]');
    await until(async()=> (await dispatch('status')).mode==='read','read mode');
    await mode();
  }
  const inspect=async(label,expected)=>{
    await until(()=>evaluate('document.querySelectorAll('+JSON.stringify(first)+').length>='+expected),'complete D flow',60000);
    await ready();
    const data=await evaluate(`(()=>{
      const pages=[...document.querySelectorAll('${paper}')];
      const sample=pages[15].querySelector('p[data-paragraph]');
      const css=getComputedStyle(sample);
      const metrics={line:css.lineHeight,style:sample.style.lineHeight,rule:sample.dataset.wordLineRule,
        actual:sample.getBoundingClientRect().height,before:css.marginTop,after:css.marginBottom,
        column:sample.parentElement.getBoundingClientRect().height,page:pages[15].getBoundingClientRect().height};
      return {metrics,stats:JSON.parse(pages[0].dataset.wordReflow||'null'),pages:pages.map(page=>
        [...page.querySelectorAll('p[data-paragraph]')].map(p=>({id:p.dataset.paragraph,
        start:Number(p.dataset.wordFragmentStart||0),text:p.textContent})))};
    })()`);
    const flat=data.pages.flat();
    const state=await dispatch('status');
    const all=[...new Set(flat.map(p=>p.id))];
    const flow=flat.filter(p=>p.text.startsWith('FLOW'));
    const location=text=>data.pages.findIndex(page=>page.some(p=>p.text.includes(text)))+1;
    const summary={label,metrics:data.metrics,pages:data.pages.length,paragraphs:all.length,flow:flow.length,
      tail:location('paragraph 3965'),end:location('paragraph 4000'),cursor:state.cursor,
      revision:state.revision,digest:digest(),stats:data.stats};
    if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples,label+'.json'),JSON.stringify({summary,pages:data.pages}));
    console.log(JSON.stringify(summary));
    assert.equal(all.length,expected);
    assert.equal(flow.length,4000);
    for (const [index,item] of flow.entries()) assert.ok(item.text.endsWith('paragraph '+String(index+1).padStart(4,'0')));
    return {flat,summary,signature:data.pages.map(page=>page.map(p=>[p.start,p.text]))};
  };
  const base=await inspect('baseline',4122);
  if (process.env.MOKREW_DOCX_417_EDIT==='constraints') {
    const plan=['WIDOW','ORPHAN','KEEP'].map(label=>({
      kind:'word.setParagraphFormat',paragraphId:base.flat.find(p=>p.text.startsWith(label+'   block A')).id,
      paragraphFormat:label==='KEEP'?{keepLines:false}:{widowControl:false},
    }));
    function fragments(view) {
      return ['WIDOW','ORPHAN','KEEP'].map(word=>view.signature.flatMap((page,i)=>{
        const hits=page.filter(([,text])=>text.includes(word+'   block '));
        return hits.map(([start,text])=>[i+1,start,(text.match(/block [A-D]/gu)??[]).length]);
      }));
    }
    const grouped=view=>fragments(view).map(group=>group.map(([page,,count])=>[page,count]));
    assert.deepEqual(grouped(base),[[[4,4]],[[5,2],[6,2]],[[8,4]]]);
    const waitForLayout=async enabled=>{
      const expected=enabled?1:2;
      const selector='p[data-paragraph="'+plan[0].paragraphId+'"]';
      await until(()=>evaluate('document.querySelectorAll('+JSON.stringify(selector)+').length==='+expected),
        'reflow after the widow-control edit',60000);
    };
    let result=await host.runtime.dispatch('tool.invoke',{workspace:workspace.id,name:'document_edit',
      input:{id,revision:base.summary.revision,requestId:'paragraph-controls',command:{kind:'document.batch',commands:plan}}});
    if(result.detailResource)result=JSON.parse(host.runtime.resources.bytes(result.detailResource));
    assert.ok(result.ok,result.text);
    await waitForLayout(false);
    const off=await inspect('disabled',4122);
    const evidence={plan,enabled:fragments(base),disabled:fragments(off)};
    console.log('controls',JSON.stringify(evidence));
    assert.deepEqual(grouped(off),[[[3,1],[4,3]],[[5,3],[6,1]],[[7,2],[8,2]]]);
    assert.equal(digest(),original);
    await hit('undo controls','.office-quick-actions button[aria-label="撤销"]');
    await waitForLayout(true);
    assert.deepEqual((await inspect('undo',4122)).signature,base.signature);
    await hit('redo controls','.office-quick-actions button[aria-label="重做"]');
    await waitForLayout(false);
    assert.deepEqual((await inspect('redo',4122)).signature,off.signature);
    await saveDocument();
    await reopenSavedOffice(name,first);
    id=await activeDocument();
    await mode();
    const cold=await inspect('reopen',4122);
    assert.deepEqual(cold.signature,off.signature);
    assert.notEqual(digest(),original);
    if (savedChecklistSamples) {
      copyFileSync(path,join(savedChecklistSamples,name));
      writeFileSync(join(savedChecklistSamples,'controls.json'),JSON.stringify({...evidence,original,output:digest()},null,2));
    }
    return;
  }
  const start=base.flat[0].id;
  const tail=base.flat.find(p=>p.text.includes('paragraph 3965')).id;
  const insert=afterParagraphId=>({kind:'word.insertParagraph',afterParagraphId,position:'before',text:''});
  const command={kind:'document.batch',commands:[insert(start),insert(start),insert(tail)]};
  let r=await host.runtime.dispatch('tool.invoke',{workspace:workspace.id,name:'document_edit',
    input:{id,revision:base.summary.revision,requestId:'two-dirty-ranges',command}});
  if(r.detailResource)r=JSON.parse(host.runtime.resources.bytes(r.detailResource));
  assert.ok(r.ok,r.text);
  const changed=await inspect('changed',4125);
  assert.equal(digest(),original);
  const modified=changed.signature.flatMap((page,i)=>JSON.stringify(page)===JSON.stringify(base.signature[i])?[]:[i+1]);
  const compare={modified,baseline:base.summary,changed:changed.summary};
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples,'comparison.json'),JSON.stringify(compare,null,2));
  await shot('flow-changed');
  await hit('undo both edits','.office-quick-actions button[aria-label="撤销"]');
  await until(()=>evaluate('new Set([...document.querySelectorAll('+JSON.stringify(first)+')].map(p=>p.dataset.paragraph)).size===4122'),'undo',60000);
  assert.deepEqual((await inspect('undo',4122)).signature,base.signature);
  await hit('redo both edits','.office-quick-actions button[aria-label="重做"]');
  assert.deepEqual((await inspect('redo',4125)).signature,changed.signature);
  await saveDocument();
  await reopenSavedOffice(name,first);
  id=await activeDocument();
  await mode();
  const cold=await inspect('reopen',4125);
  assert.deepEqual(cold.signature,changed.signature);
  assert.notEqual(digest(),original);
  if (savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,name));
  console.log('Verified two distant inserts with undo, redo and cold layout');
}
