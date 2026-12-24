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
import { press } from './pdf-desktop-workbench.mjs';
import assert from 'node:assert/strict';
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {action,editReady,tool} from './check-pdf-core-metrics-desktop.mjs';

const file='pdf-48-canal-issue-copy-page-decoration.pdf';
export const decorationFixtures=[file];
const panel='.pdf-decoration-form ';
const field=label=>panel+'[aria-label="'+label+'"]';
const button=label=>'.document-ribbon '+action(label);
export async function checkDecorations(ctx) {
  const {activeDocument,host,project,savedChecklistSamples:out,shot,hit,valueOf,evaluate,ui,
    saveDocument,reopenSavedOffice,until}=ctx;
  const path=join(project,file),original=readFileSync(path),events=[];
  await editReady(ctx,file,1);
  const send=async(method,args={})=>host.runtime.dispatch('document.'+method,{id:await activeDocument(),...args});
  const status=()=>send('status');
  const page=async n=>(await send('preview',{view:'workbench',page:n})).content;
  const initial=await page(1);
  const labels=initial.pageLabels;
  const links=initial.pageLinks;
  const nav=initial.outline;
  const snapshot=async()=>{
    const values=[];
    for(const n of [1,2,3]){
      const p=await page(n);
      assert.deepEqual(p.pageLabels,labels);
      assert.deepEqual(p.pageLinks,links);
      assert.deepEqual(p.outline,nav);
      const sheet=p.pages[0];
      const ast=(await tool(ctx,'document_read',{id:await activeDocument(),pdf:{scope:'page',page:n}})).content;
      const marks=(ast.decorations??[]).map(({decoration,text,x,y,rotationDegrees})=>
        ({role:decoration.role,group:decoration.id,text,x,y,rotationDegrees}));
      values.push({number:n,marks,words:sheet.textItems.map(t=>t.text)});
    }
    return values;
  };
  const mode=async()=>{
    if((await status()).mode!=='edit')await hit('edit author-owned decoration groups','button.document-mode[aria-label="编辑"]');
    await hit('page tools','.document-ribbon [role=tab][aria-label="页面"]');
  };
  const wait=async()=>{
    const revision=(await page(1)).astRevision.revision;
    await until(()=>evaluate(ui('.pdf-stage[data-page="1"] .pdf-surface')+'?.dataset.pdfRevision==="'+revision+'"'),'paint the edited page');
  };
  const step=async(label,action,check)=>{
    const old=await snapshot(),start=await status();
    console.log('Page furniture',label,start.cursor);
    await action();
    const at=async n=>until(async()=> (await status()).cursor===n,'history '+label+' '+n);
    await at(start.cursor+1);
    await wait();
    const current=await snapshot();
    assert.notDeepEqual(current,old);
    check(current);
    await hit('undo '+label,'.office-quick-actions button[aria-label="撤销"]:enabled');
    await at(start.cursor);
    assert.deepEqual(await snapshot(),old);
    await hit('redo '+label,'.office-quick-actions button[aria-label="重做"]:enabled');
    await at(start.cursor+1);
    await wait();
    assert.deepEqual(await snapshot(),current);
    events.push({label,old,current});
    writeFileSync(join(out,'decoration-changes.json'),JSON.stringify(events,null,2));
    await shot('pdf-decorations-'+label);
  };
  const change=(name,fields={},preview=1)=>async()=>{
    const state=await status();
    await hit(name,button(name)+':enabled');
    await until(()=>evaluate('!!'+ui(field('起始页'))),'open '+name);
    for(const [label,value] of Object.entries({'起始页':1,'结束页':3,...fields,'预览页':preview})){
      await valueOf(field(label),String(value));
    }
    await press(ctx,field('预览实际页面'));
    const draft=panel+'img:not([hidden])';
    await until(()=>evaluate(ui(draft)+'?.naturalWidth>0 && '+ui(draft)+'.alt.startsWith("第 '+preview+' 页")'),'review page '+preview)
      .catch(async error=>{throw new Error(error.message+' '+await evaluate(ui(panel+'[role=status]')+'?.innerText'))});
    assert.deepEqual(await status(),state);
    await shot('pdf-draft-'+state.cursor);
    await evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
    await press(ctx,field('应用')+':enabled');
    await until(()=>evaluate('!'+ui(panel.trim())),'close the applied page decoration')
      .catch(async error=>{
        throw new Error(error.message+' '+await evaluate(ui(panel+'[role=status]')+'?.innerText'));
      });
  };
  const words=(pages,role)=>pages.map(p=>p.marks.filter(m=>m.role===role).map(m=>m.text));
  const assertRole=(role,expected)=>pages=>assert.deepEqual(words(pages,role),expected.map(text=>text?[text]:[]));
  const persist=async label=>{
    const before=await snapshot();
    await saveDocument();
    copyFileSync(path,join(out,label+'.pdf'));
    await reopenSavedOffice(file,'canvas.pdf-page');
    assert.deepEqual(await snapshot(),before);
    await shot('pdf-decorations-reopened-'+label);
  };
  await mode();
  await step('same-number',async()=>send('pdfEdit',{revision:(await status()).revision,
    edit:{operation:'appendText',x:120,y:177,text:'8',fontSize:16,pageNumber:1}}),s=>assert.ok(s[0].words.includes('8')));
  await step('number',change('插入页面编号',{'从此编号开始':3}),assertRole('page-number',['3','4','5']));
  await step('renumber',change('插入页面编号',{'从此编号开始':8},2),pages=>{
    assertRole('page-number',['8','9','10'])(pages);
    assert.equal(pages[0].words.filter(t=>t==='8').length,2);
  });
  for(const [role,name] of [['header','页眉'],['footer','页脚']]){
    await step(role,change('添加'+name,{'文字':'2026-12-18 {page}/{pages}'},3),assertRole(role,[1,2,3].map(n=>'2026-12-18 '+n+'/3')));
    await step(role+'-update',change('添加'+name,{'文字':'2026-12-20 {page}/{pages}','对齐方式':'right'},2),pages=>{
      assertRole(role,[1,2,3].map(n=>'2026-12-20 '+n+'/3'))(pages);
      const original=events.at(-1).current;
      for(const [index,page] of pages.entries()){
        const mark=s=>s.marks.find(m=>m.role===role);
        const a=mark(original[index]),b=mark(page);
        assert.ok(Math.hypot(a.x-b.x,a.y-b.y)>100);
      }
    });
  }
  assert.deepEqual(readFileSync(path),original);
  await persist('added');
  await mode();
  const targets=async role=>(await send('preview',{view:'page-decorations',role})).content.targets;
  const wrong=(await targets('header'))[0];
  const state=await status();
  await assert.rejects(send('pdfEdit',{revision:state.revision,edit:{operation:'removePageDecoration',...wrong,role:'footer'}}),/页面装饰/);
  assert.deepEqual(await status(),state);
  await step('remove-numbers',change('删除页面编号'),pages=>{
    assertRole('page-number',['','',''])(pages);
    assert.equal(pages[0].words.filter(t=>t==='8').length,1);
  });
  for(const [role,name] of [['header','页眉'],['footer','页脚']]){
    await step(role+'-remove',change('删除'+name,{'起始页':2,'结束页':2},2),assertRole(role,['2026-12-20 1/3','','2026-12-20 3/3']));
  }
  await persist('removed');
}
