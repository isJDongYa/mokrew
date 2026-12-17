import assert from 'node:assert/strict';
import {existsSync} from 'node:fs';
import {join} from 'node:path';
import {sample} from './check-docx-paragraph-geometry-desktop.mjs';
import {linkedFieldFixtures} from './docx-linked-field-cases.mjs';

export const offlineFiles=linkedFieldFixtures.slice(0,1);
export const lockedFiles=['docx-05-tracked-changes-comments.docx'];

export async function checkOfflineFields(ctx){
  const {evaluate,until,shot,passed}=ctx;
  const {test,d,start,reopen,capture}=sample(ctx,offlineFiles[0],'offline-links');
  const inputs=linkedFieldFixtures.slice(1);
  for(const file of inputs)assert.ok(!existsSync(join(ctx.project,file)));
  const remote='https://example.invalid/standby.docx';
  const entry='<w:p><w:fldSimple w:instr="INCLUDETEXT &quot;'+remote+'&quot; RemotePath">'+
    '<w:r><w:t>Prior local record</w:t></w:r></w:fldSimple></w:p>';
  test.prepare(xml=>xml.replace('<w:body>','<w:body>'+entry));
  // Capture attempts at expanding the remote field. Linked local sources
  // are deliberately absent from this isolated project.
  await evaluate(`(()=>{
    const direct=window.fetch.bind(window);
    window.linkAttempts=[];
    window.fetch=async function(url,...args){
      if(String(url?.url??url).includes('example.invalid')){
        window.linkAttempts.push(String(url));throw new TypeError('offline');
      }
      return direct(url,...args);
    };
  })()`);
  await start();
  const base=(await d.word()).blocks.find(p=>p.text==='Linked berth operations register');
  const values=[base.text,base.text+' copy'];
  const linked=async(label,n)=>{
    await until(async()=>(await test.read({scope:'paragraph',id:base.id})).text===values[n]&&
      await evaluate('document.querySelector(".document-body").textContent.includes('+JSON.stringify(values[n])+')'),label+' heading');
    const fields=(await test.read({scope:'fields'})).items.filter(f=>/^(INCLUDETEXT|RD|LINK|INCLUDEPICTURE) /u.test(f.instruction));
    const items=[];
    for(const f of fields){
      const {field}=await test.read({scope:'fields',id:f.id});
      items.push({instruction:field.instruction,result:field.result,cache:field.cache,hasCachedResult:field.hasCachedResult});
    }
    const visible=await evaluate('document.querySelector(".document-body").textContent');
    const attempts=await evaluate('window.linkAttempts.concat(performance.getEntriesByType("resource").map(r=>r.name).filter(s=>s.includes("example.invalid")))');
    const pages=await test.pages('offline-'+label);
    await capture(label,{items,visible,attempts,pages:pages.length});
    assert.equal(items.length,6);
    assert.equal(items[0].result,'Prior local record');
    assert.ok(items[0].instruction.includes(remote));
    assert.deepEqual(attempts,[]);
    for(const f of items){
      if(f.result)assert.ok(visible.includes(f.result),f.result);
      if(f.cache)assert.equal(f.cache.lastRefresh,'unknown');
    }
    for(const file of inputs)assert.ok(!existsSync(join(ctx.project,file)));
    return items;
  };
  const original=await linked('initial',0);
  await shot('offline-fields');
  await test.edit({kind:'word.editTextSelection',paragraphId:base.id,startOffset:base.text.length,endOffset:base.text.length,text:' copy'});
  assert.deepEqual(await linked('nearby',1),original);
  await d.history('撤销');
  assert.deepEqual(await linked('undo',0),original);
  await d.history('重做');
  assert.deepEqual(await linked('redo',1),original);
  const xml=await reopen();
  assert.deepEqual(await linked('cold',1),original);
  for(const file of [...inputs,remote])assert.ok(xml.includes(file));
  for(const field of original)assert.ok(xml.includes(field.result));
  await shot('offline-fields-reopened');
  passed('DOCX-07-OUT-07');
}

export async function checkLockedViews(ctx){
  const {evaluate,until,mouseClick,shot,passed}=ctx;
  const {test,d,start,reopen,capture}=sample(ctx,lockedFiles[0],'locked-views');
  const prefix='<w:p><w:fldSimple w:instr="QUOTE &quot;Override&quot;" w:fldLock="true">'+
    '<w:r><w:t>Protected</w:t></w:r></w:fldSimple><w:r><w:t> / </w:t></w:r>'+
    '<w:fldSimple w:instr="QUOTE &quot;Current&quot;"><w:r><w:t>stale</w:t></w:r></w:fldSimple></w:p>';
  test.prepare(xml=>xml.replace('<w:body>','<w:body>'+prefix));
  await start();
  const original=(await test.read({scope:'fields'})).items;
  const [locked,unlocked]=original;
  assert.equal(locked.result,'Protected');
  assert.equal(unlocked.result,'stale');
  const projection=async(label,mode,n)=>{
    await d.observe('.document-body[data-word-review-mode="'+mode+'"]');
    const live=await until(async()=>{
      const paper=await evaluate(`(()=>{
        const root=document.querySelector('.document-body');
        const deleted=root.querySelector('[data-word-revision-visible="true"]');
        return {text:root.innerText,mode:root.dataset.wordReviewMode,deleted:deleted?.textContent,
          reflow:root.querySelector('.office-page')?.dataset.wordReflow};
      })()`);
      return paper.text.includes(n?'Current':'stale')&&paper.mode===mode&&(mode==='markup')===Boolean(paper.deleted)&&paper;
    },label+' locked content and revisions');
    const {field}=await test.read({scope:'fields',id:locked.id});
    const second=(await test.read({scope:'fields',id:unlocked.id})).field;
    const readPage=page=>test.read({scope:'page',page,reviewMode:mode,limit:100});
    const first=await until(async()=>{
      try{
        const result=await readPage(1);
        return result.environment?.startsWith(mode+'/')&&result;
      }catch(e){if(!/布局|版本|分页|排版/u.test(e.message))throw e}
    },label+' published '+mode+' projection');
    const pages=[first];
    for(let i=2;i<=first.pageCount;i++)pages.push(await readPage(i));
    test.report('revisions-'+label,pages);
    if(mode==='final'){
      const marked=await test.read({scope:'page',page:1,reviewMode:'markup',limit:100});
      assert.ok(marked.environment.startsWith('markup/'));
      assert.notEqual(first.layoutId,marked.layoutId);
    }
    const liveRecord={mode,visible:live.text,metrics:live.reflow,field,second,layout:pages[0].layoutId,environment:pages[0].environment};
    await capture(label,liveRecord);
    assert.equal(field.locked,true);
    assert.equal(field.result,'Protected');
    assert.equal(second.result,n?'Current':'stale');
    assert.ok(live.text.includes('Protected')&&!live.text.includes('Override'));
    return liveRecord;
  };
  const flip=async(label,mode)=>{
    await mouseClick('.document-ribbon:not([hidden]) button[aria-label="修订显示"]');
    const menu='[role=menuitem][aria-label="'+label+'"]';
    await d.observe(menu);
    await mouseClick(menu);
    return projection(mode,mode,1);
  };
  await projection('initial','markup',0);
  const update={kind:'word.refreshFields',fieldIds:[locked.id,unlocked.id],report:true};
  await test.edit(update);
  const refreshed=await projection('refresh','markup',1);
  await d.history('撤销');
  await projection('undo','markup',0);
  await d.history('重做');
  const restored=await projection('redo','markup',1);
  assert.equal(restored.visible,refreshed.visible);
  await mouseClick('.document-ribbon:not([hidden]) [role=tab][aria-label="审阅"]');
  const final=await flip('最终稿','final');
  await shot('final-locked');
  const markup=await flip('标记视图','markup');
  await shot('markup-locked');
  assert.notEqual(final.visible,markup.visible);
  assert.equal(markup.visible,restored.visible);
  assert.notEqual(final.layout,markup.layout);
  const xml=await reopen();
  const cold=await projection('cold','markup',1);
  assert.equal(cold.visible,markup.visible);
  assert.ok(xml.includes('w:fldLock=')&&xml.includes('Protected'));
  await shot('reopened-locked');
  passed('DOCX-07-FD-10');
}
