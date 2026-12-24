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
import {existsSync,readFileSync,writeFileSync,readdirSync} from 'node:fs';
import {join} from 'node:path';
import {owner,tool,page,action,stage} from './check-pdf-core-metrics-desktop.mjs';
import {inputs} from './pdf-redaction-region-fixture.mjs';

export const areaFixtures=inputs.map(([,name])=>name);
const sha=b=>createHash('sha256').update(b).digest('hex');
const dialog='dialog.pdf-text-redaction[open] ';
export async function checkRegionReports(ctx){
  const {tree,project,call,resize,openOffice,activeDocument,host,evaluate,ui,hit,shot,until,
    saveDocument,reopenSavedOffice,toggleMax,savedChecklistSamples:out}=ctx;
  const evidence={build:sha(readFileSync(join(tree,'tree-lock.json'))),cases:[]};
  const record=()=>writeFileSync(join(out,'regions.json'),JSON.stringify(evidence,null,2));
  const state=async()=>{
    const id=await activeDocument();
    const {cursor,revision,historyNode,dirty,mode}=await host.runtime.dispatch('document.status',{id});
    return {id,cursor,revision,historyNode,dirty,mode};
  };
  const marks=async()=>{
    const annotations=await tool(ctx,'document_read',{id:await activeDocument(),pdf:{scope:'annotations',page:1}});
    return annotations.content.items.filter(a=>a.annotation.subtype==='Redact').length;
  };
  const text=async()=>(await tool(ctx,'document_read',{id:await activeDocument(),pdf:{scope:'text',page:1,glyphDetails:true}}))
    .content.items.map(({text,glyphs})=>({text,glyphs:glyphs?.map(({baseline,endPoint})=>[baseline,endPoint])}));
  const edit=async()=>{
    if((await state()).mode!=='edit')await hit('enter editor','button.document-mode[aria-label="编辑"]');
    await until(async()=>(await state()).mode==='edit','editable');
  };
  const history=async(label,n)=>{
    await hit(label,'.office-quick-actions '+action(label)+':enabled');
    await until(async()=>await marks()===n,'mark count after '+label);
  };
  const control=name=>hit(name,dialog+action(name)+':enabled');
  await owner(ctx);
  await resize(1510,980);
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:project});
  for(const [type,name,[x,y,width,height]] of inputs){
    const source=join(project,name),download=name.replace('.pdf','-redacted.pdf'),result=join(project,download);
    console.log('Region',type);
    const row={type,name,source:sha(readFileSync(source))};
    evidence.cases.push(row);
    await openOffice(name,page(1));
    await edit();
    const before=await state();
    assert.equal(await marks(),0);
    if(type==='array')row.before=await text();
    await tool(ctx,'document_edit',{id:before.id,revision:before.revision,edit:{
      operation:'addRedactAnnotation',pageNumber:1,x,y,width,height,text:'area '+type}});
    await until(async()=>await marks()===1,'add one real mark');
    const added=await state();
    assert.equal(added.cursor,before.cursor+1);
    await history('撤销',0);
    await history('重做',1);
    assert.equal((await state()).historyNode,added.historyNode);
    await saveDocument();
    row.withMark=sha(readFileSync(source));
    writeFileSync(join(out,type+'-marked.pdf'),readFileSync(source));
    await reopenSavedOffice(name,page(1));
    assert.equal(await marks(),1);
    await edit();
    await hit('protect','[role=tab][aria-label="保护"]');
    const stable=await state();
    const files=()=>readdirSync(project).filter(n=>n.endsWith('-redacted.pdf')).sort();
    row.prior=files();
    const select=async()=>{
      await hit('choose one mark','.document-ribbon '+action('导出脱敏副本')+':enabled');
      const box=ui(dialog+'input[type=checkbox]');
      await until(()=>evaluate('Boolean('+box+')'),'mark listed');
      if(!await evaluate(box+'.checked'))await hit('select mark',dialog+'input[type=checkbox]');
    };
    await select();
    const check=async()=>{
      await control('核对所选范围');
      await until(()=>evaluate('!'+ui(dialog+action('核对所选范围'))+'.disabled'),'inspection returned',18000);
      return evaluate(ui(dialog+'section.pdf-redaction-areas')+'.innerText');
    };
    row.report=await check();
    assert.deepEqual(await state(),stable);
    assert.deepEqual(files(),row.prior);
    await shot(type+'-coverage');
    const save='下载脱敏副本';
    if(type==='unknown'){
      const refusal=ui(dialog+'[role=status]');
      row.error=await evaluate(refusal+'.innerText');
      assert.match(row.error,/无法安全移除/);
      await control(save);
      await until(()=>evaluate('!'+ui(dialog+action(save))+'.disabled && !'+refusal+'.hidden'),'cannot deliver');
      assert.deepEqual(files(),row.prior);
      assert.deepEqual(await state(),stable);
      await control('关闭');
      record();
      break;
    }
    assert.match(row.report,/待移除标记/);
    assert.match(row.report,/区域 1/);
    if(type==='layers'){
      assert.match(row.report,/默认隐藏内容/);
      assert.ok(row.report.includes('26 / 13 / 0') && row.report.includes('0 / 1 / 0'));
    }
    if(type==='screen')assert.ok(row.report.includes('0 / 1 / 1') && row.report.includes('1 / 0 / 0'));
    if(type==='ligature'){
      assert.match(row.report,/无法单独移除/);
      assert.equal(await evaluate(ui(dialog+action(save))+'.hidden'),true);
      await control('关闭');
      assert.deepEqual(files(),row.prior);
      await select();
      await control(save);
      await until(()=>evaluate(ui(dialog+action('确认移除完整字形'))+'?.offsetWidth>0'),'whole glyph confirmation');
      assert.deepEqual(files(),row.prior);
      await shot('whole-glyph-confirmation');
      await control('确认移除完整字形');
    }else{
      await hit('clear selection',dialog+'input[type=checkbox]');
      assert.equal(await evaluate(ui(dialog+action(save))+'.disabled'),true);
      assert.equal(await evaluate(ui(dialog+'section.pdf-redaction-areas')+'.hidden'),true);
      await hit('reselect mark',dialog+'input[type=checkbox]');
      await control(save);
    }
    await until(()=>existsSync(result) && readFileSync(result).subarray(-128).toString('latin1').includes('%%EOF'),'complete copy '+type,20000);
    assert.deepEqual(await state(),stable);
    assert.equal(sha(readFileSync(source)),row.withMark);
    row.delivered=sha(readFileSync(result));
    writeFileSync(join(out,type+'-released.pdf'),readFileSync(result));
    await toggleMax(false);
    await evaluate(ui('.file-list')+'.dispatchEvent(new KeyboardEvent("keydown",{key:"F10",shiftKey:true,bubbles:true}))');
    await hit('refresh files','[role=menuitem][aria-label="刷新"]');
    await openOffice(download,page(1));
    assert.equal(await marks(),0);
    assert.notEqual(await activeDocument(),stable.id);
    row.after=await text();
    if(type==='array'){
      assert.deepEqual(row.before.map(v=>v.text),['RIGHT','B','AX','LEFT']);
      assert.deepEqual(row.after.map(v=>v.text),['RIGHT','B','A','LEFT']);
      const positions=r=>r.flatMap(v=>v.glyphs.slice(0,v.text==='AX'?1:v.glyphs.length));
      const a=positions(row.before),b=positions(row.after);
      assert.equal(a.length,b.length);
      row.errorMax=Math.max(...a.flat(2).map((v,i)=>Math.abs(v-b.flat(2)[i])));
      assert.ok(row.errorMax<.001);
    }
    if(type==='ligature')assert.ok(row.after.every(v=>!v.text.includes('fi')));
    if(type==='layers')assert.ok(row.after.every(v=>!v.text.includes('DUPLICATE-195')));
    await until(()=>evaluate('Boolean('+ui(stage(1)+' canvas.pdf-page')+'?.width)'),'reopened canvas');
    await shot(type+'-reopened');
    await toggleMax(false);
    record();
  }
}
