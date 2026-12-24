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
import { createHash } from 'node:crypto';
import { readFileSync, copyFileSync } from 'node:fs';
import { join } from 'node:path';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';
import { installMemoryClipboard } from './docx-memory-clipboard.mjs';

export const t065Fixtures=['docx-19-operating-procedures-numbering.docx','docx-51-heading-contents.docx'];
const ribbon='.document-ribbon:not([hidden])';
const button=label=>' button[aria-label="'+label+'"]';
const group='列表与段距';
const popup='.office-group-popup[data-word-popup]';
const form='.overlay-layer .form-popover';
const dialog='dialog.word-settings[open][aria-label="自定义多级编号"]';
const selectName=key=>dialog+' [name="'+key+'"]';
const label=b=>b.listMarker?.text;
const p=b=>'.document-body .office-page p[data-paragraph="'+b.id+'"]';
const hash=file=>createHash('sha256').update(readFileSync(file)).digest('hex');
const snapshot=w=>w.blocks.map(b=>({text:b.text,style:b.styleId,id:b.numberingId,level:b.numberingLevel,
  label:label(b),counters:b.listMarker?.fieldCounters,definition:b.numberingDefinition,
  left:b.paragraphFormat?.leftIndent,hanging:b.paragraphFormat?.hangingIndent}));
const key=w=>JSON.stringify(snapshot(w));

export async function checkDocxT065(context) {
  const {resize,mouseClick,evaluate,ui,until,shot,saveDocument,reopenSavedOffice,project,mediaFixture,
    savedChecklistSamples,passed,toggleMax,valueOf}=context;
  const {scenario,word,observe,status,cursor,clickGlyph,select,press,roundtrip,record,submit,fill}=localDocxDriver(context);
  const clipboard=await installMemoryClipboard(context);
  const click=async selector=>{await observe(selector);await mouseClick(selector)};
  const visible=selector=>evaluate('Boolean('+ui(selector)+'?.offsetWidth)');
  const idle=()=>evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  const close=async selector=>{
    await press('Escape','Escape',27);
    await until(()=>evaluate('!'+ui(selector)),'dismiss '+selector);
  };
  const home=()=>click(ribbon+' [data-office-tab=home]');
  const evidence=[];
  let name,source,digest,initial;
  const begin=async file=>{
    name=file;
    source=join(mediaFixture,'__echoink_document_fixtures__','docx',name);
    digest=hash(source);
    assert.equal(hash(join(project,name)),digest);
    await scenario(name);
    await home();
    initial=await word();
  };
  const focus=async(index,offset=2)=>{
    const b=(await word()).blocks[index];
    await clickGlyph(p(b),2);
    if (!offset) await select(p(b),p(b),0,0);
    await until(async()=>{const c=await cursor();return c?.id===b.id && (offset!==0 || c.offset===0)},'focus paragraph '+index);
    await idle();
  };
  const actions=async(index,canContinue,canRestart,stage)=>{
    await focus(index);
    let base=ribbon;
    const trigger=ribbon+' .office-group-trigger[aria-label="'+group+'"]';
    const mode=await evaluate(ui(trigger)+'.closest(".office-group-slot").dataset.officeGroup');
    if(mode==='hidden'||mode==='compact') {
      if(mode==='compact') await click(trigger);
      else {
        await click(ribbon+' .office-group-overflow[aria-label="更多功能组"]');
        await click('.overlay-layer [role=menu]'+button(group));
      }
      base=popup;
    }
    const resume=base+button('继续编号');
    const restart=base+button('重新编号');
    await observe(resume+(canContinue?':enabled':':disabled'));
    await observe(restart+(canRestart?':enabled':':disabled'));
    await until(()=>visible(resume),'reachable numbering actions');
    if(base===popup) await until(()=>evaluate('getComputedStyle('+ui(popup)+').opacity==="1"'),'open list group');
    if(stage) {
      await shot(stage);
      evidence.push({stage,index,canContinue,canRestart,base});
    }
    return {resume,restart,exit:async()=>{if(base===popup)await close(popup)}};
  };
  const markers=async w=>{
    const items=w.blocks.filter(b=>label(b));
    const rows=await until(async()=>{
      const labels=await evaluate('('+painted.toString()+')('+JSON.stringify(items.map(b=>b.id))+')');
      return labels.every((v,i)=>v?.label===label(items[i]) && v.visible) && labels;
    },'all numbering markers match the AST');
    for (const [i,row] of rows.entries()) {
      assert.equal(JSON.parse(row.drawn),label(items[i]));
      assert.equal(row.text,items[i].text);
    }
    return rows;
  };
  const edit=async(stage,run,verify)=>{
    const prior=await word(),before=key(prior),n=(await status()).cursor;
    await run();
    await until(async()=>(await status()).cursor===n+1,stage+' one AST edit');
    const model=await word(),after=key(model);
    assert.notEqual(after,before);
    verify(model,prior);
    const rows=await markers(model);
    await shot(stage);
    await roundtrip(w=>key(w)===before,w=>key(w)===after);
    assert.deepEqual(await markers(await word()),rows);
    evidence.push({stage,before:snapshot(prior),after:snapshot(model),rows});
  };
  const save=async(stage,again=true)=>{
    const before=await word();
    await saveDocument();
    if(savedChecklistSamples)copyFileSync(join(project,name),join(savedChecklistSamples,stage+'.docx'));
    await reopenSavedOffice(name,'.office-page');
    const after=await word();
    assert.deepEqual(snapshot(after),snapshot(before));
    assert.deepEqual(after.blocks.map(b=>b.text),initial.blocks.map(b=>b.text));
    const ids=new Set(before.blocks.map(b=>b.numberingId).filter(Boolean));
    const lists=w=>w.numbering.instances.filter(n=>ids.has(n.id));
    assert.deepEqual(lists(after),lists(before));
    await markers(after);
    assert.equal(hash(source),digest);
    await shot(stage+'-reopened');
    record(stage,name,{name,digest,changes:evidence.splice(0),reopened:snapshot(after)});
    if(again){await click('button.document-mode[aria-label="编辑"]');await home()}
    else await toggleMax(false);
  };
  const restart=async(index,title,check)=>{
    const start=form+' [aria-label="起始编号"]';
    const enter=async()=>{
      const controls=await actions(index,false,true);
      await click(controls.restart);
      await observe(start);
      await valueOf(start,'3');
      assert.equal(await evaluate(ui(start)+'.value'),'3');
    };
    const baseline=(await status()).cursor;
    await enter();
    await shot(title+'-draft');
    await close(form);
    if(await visible(popup))await close(popup);
    assert.equal((await status()).cursor,baseline);
    await enter();
    await edit(title,()=>click(form+' button[type=submit]'),check);
  };
  const sample=async()=>evaluate('Array.from('+ui(dialog)+'.querySelectorAll(".word-numbering-preview > span"),r=>r.textContent)');
  const openCustom=async(index,end=index)=>{
    await focus(index);
    const model=await word();
    if(end!==index)await select(p(model.blocks[index]),p(model.blocks[end]),0,4,true);
    await click(ribbon+button('多级编号'));
    await click('.word-numbering-menu'+button('自定义列表'));
    await observe(dialog);
    await click(dialog+' [role=tab][aria-label="2 级"]');
    await observe(dialog+' [role=tabpanel]:not([hidden]) [name=previous2]');
  };
  const setup=async (index,separator,start,stage,end=index)=>{
    await openCustom(index,end);
    await fill('scope',index===end?'following':'selected');
    await fill('previous2','');
    await observe(selectName('separator2')+':disabled');
    assert.equal((await sample())[1],'1');
    await fill('previous2','1');
    await observe(selectName('separator2')+':enabled');
    await fill('separator2',separator);
    await fill('start2',start);
    const parent=Number(await evaluate(ui(selectName('start1'))+'.value'));
    const title=dialog+' [role=tabpanel]:not([hidden]) details';
    await click(title+' summary');
    await observe(title+'[open]');
    await fill('restart2','0');
    await fill('style2','Heading2');
    await click(dialog+' [role=tab][aria-label="3 级"]');
    await click(dialog+' [role=tab][aria-label="2 级"]');
    assert.equal(await evaluate(ui(selectName('pattern2'))+'.value'),'%1'+separator+'%2');
    assert.equal(await evaluate(ui(selectName('restart2'))+'.value'),'0');
    assert.equal(await evaluate(ui(selectName('style2'))+'.value'),'Heading2');
    assert.equal(await evaluate(ui(selectName('scope'))+'.value'),index===end?'following':'selected');
    assert.equal((await sample())[1],parent+separator+start);
    assert.equal(await evaluate(ui(dialog)+'.querySelectorAll(".word-numbering-preview")[1].querySelector("small")?.textContent'),'H2');
    await shot(stage+'-preview');
    evidence.push({stage,index,end,separator,start,preview:await sample()});
  };
  const level2=(b,separator,start)=>{
    assert.equal(b.styleId,'Heading2');
    assert.equal(b.numberingLevel,1);
    const d=b.numberingDefinition;
    assert.deepEqual([d.levelText,d.start,d.restartAfterLevel,d.paragraphStyleId],['%1'+separator+'%2',start,null,'Heading2']);
    assert.deepEqual([b.paragraphFormat.leftIndent,b.paragraphFormat.hangingIndent],[48,18]);
  };
  try {
    await resize(1860,1002);
    await begin(t065Fixtures[0]);
    const first=(await status()).cursor;
    for (const [index,enabled,key] of [[3,false,'heading'],[4,true,'first'],[13,true,'same']]) {
      const controls=await actions(index,false,enabled,'t066-'+key);
      await controls.exit();
    }
    assert.equal((await status()).cursor,first);
    const tools=await actions(15,true,true,'t066-resume');
    await edit('t066-joined',()=>click(tools.resume),(w,prior)=>{
      assert.deepEqual(prior.blocks.slice(15,17).map(label),['7.','8.']);
      assert.deepEqual(w.blocks.slice(15,17).map(label),['4.','5.']);
      assert.ok(w.blocks.slice(15,17).every(b=>b.numberingId===prior.blocks[13].numberingId));
      const other=doc=>snapshot(doc).filter((_,i)=>i!==15 && i!==16);
      assert.deepEqual(other(w),other(prior));
    });
    await save('t066');
    passed('DOCX-T-066');
    await restart(9,'t067-parent',(w,prior)=>{
      assert.deepEqual(w.blocks.slice(9,12).map(label),['3.','3.A)','i.']);
      assert.deepEqual(snapshot(w).slice(0,9),snapshot(prior).slice(0,9));
      assert.deepEqual(w.blocks.slice(12).map(label),prior.blocks.slice(12).map(label));
      assert.notEqual(w.blocks[9].numberingId,prior.blocks[9].numberingId);
      assert.ok(w.blocks.slice(9,12).every(b=>b.numberingId===w.blocks[9].numberingId));
    });
    await save('t067-parent');
    await restart(10,'t067-child',(w,prior)=>{
      assert.deepEqual(w.blocks.slice(9,12).map(label),['3.','3.C)','i.']);
      assert.deepEqual(snapshot(w).slice(0,10),snapshot(prior).slice(0,10));
      assert.deepEqual(snapshot(w).slice(12),snapshot(prior).slice(12));
      assert.equal(w.blocks[10].numberingId,w.blocks[11].numberingId);
      const instance=w.numbering.instances.find(n=>n.id===w.blocks[10].numberingId);
      assert.deepEqual(instance.overrides.map(o=>[o.index,o.startOverride]),[[0,3],[1,3]]);
    });
    await save('t067-child');
    passed('DOCX-T-067');
    const c=(await status()).cursor,before=key(await word());
    await setup(5,'-',3,'t065-cancel');
    await close(dialog);
    assert.equal((await status()).cursor,c);
    assert.equal(key(await word()),before);
    await setup(5,'-',3,'t065-19');
    await edit('t065-linked',submit,(w,prior)=>{
      assert.deepEqual(snapshot(w).slice(0,5),snapshot(prior).slice(0,5));
      assert.deepEqual(snapshot(w).slice(9),snapshot(prior).slice(9));
      assert.deepEqual(w.blocks.slice(5,9).map(label),['1-3','1.3.1','1.3.2','1-4']);
      assert.ok(w.blocks.slice(5,9).every(b=>b.numberingId===w.blocks[5].numberingId));
      assert.notEqual(w.blocks[5].numberingId,w.blocks[4].numberingId);
      for(const i of [5,8])level2(w.blocks[i],'-',3);
    });
    await save('t065-19',false);
    await begin(t065Fixtures[1]);
    await setup(13,'.',1,'t065-51-base',17);
    await edit('t065-51-heading',submit,(w,prior)=>{
      assert.deepEqual(snapshot(w).slice(0,13),snapshot(prior).slice(0,13));
      assert.deepEqual(w.blocks.slice(13,18).map(label),['1','2','2.1','3','4']);
      level2(w.blocks[15],'.',1);
    });
    await focus(17,0);
    await edit('t065-51-level',()=>press('Tab','Tab',9),w=>{
      assert.deepEqual(w.blocks.slice(13,18).map(label),['1','2','2.1','3','3.2']);
    });
    await setup(15,'／',3,'t065-51');
    await edit('t065-51-following',submit,(w,prior)=>{
      assert.deepEqual(snapshot(w).slice(0,15),snapshot(prior).slice(0,15));
      assert.deepEqual(w.blocks.slice(13,18).map(label),['1','2','2／3','3','3／4']);
      assert.notEqual(w.blocks[15].numberingId,w.blocks[14].numberingId);
      assert.ok(w.blocks.slice(15,18).every(b=>b.numberingId===w.blocks[15].numberingId));
      for(const i of [15,17])level2(w.blocks[i],'／',3);
    });
    await save('t065-51',false);
    passed('DOCX-T-065');
    assert.deepEqual(await clipboard.read(),{});
  } finally {await clipboard.dispose()}
}

function painted(ids) {
  return ids.map(id=>{
    const p=document.querySelector('.document-body .office-page p[data-paragraph="'+id+'"]');
    const mark=p?.querySelector('.word-list-marker');
    if (!mark) return;
    return {label:mark.dataset.listMarker,drawn:getComputedStyle(mark,'::before').content,text:p.textContent,
      visible:!!mark.getClientRects().length};
  });
}
