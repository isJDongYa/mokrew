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
import { readFileSync,writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createHash } from 'node:crypto';
import { strFromU8,unzipSync } from 'fflate';
import { capture,independent } from './check-docx-compile-inputs.mjs';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';
import { clickWordRibbon } from './docx-ribbon-controls.mjs';

const main='word/document.xml',styles='word/styles.xml';
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const look=xml=>xml.match(/<w:tblLook\b[^>]*\/>/u)?.[0];
const formula='=SUM(ABOVE)';
const cache='1234';
export function tableCase(xml,field) {
  let table=xml.match(/<w:tbl>[\s\S]*?<\/w:tbl>/u)[0];
  if(field) {
    const rows=table.match(/<w:tr>[\s\S]*?<\/w:tr>/gu);
    const target=rows[4].replaceAll('4300012','4300013').replace('Canal yard','Total')
      .replace('<w:r><w:t xml:space="preserve">14</w:t></w:r>',
        '<w:fldSimple w:instr="'+formula+'"><w:r><w:rPr><w:b/></w:rPr><w:t>'+cache+'</w:t></w:r></w:fldSimple>');
    table=table.replace('>26<','>2<').replace('>9<','>3<')
      .replace('>14<','><').replace('>14<','>4<').replace('>Canal north<','><').replace('>Read twice<','><')
      .replace('</w:tbl>',target+'</w:tbl>');
  } else {
    const height='<w:trHeight w:val="600" w:hRule="exact"/>';
    table=table.replace('<w:trPr>','<w:trPr>'+height)
      .replaceAll('<w:tr><w:tc>','<w:tr><w:trPr>'+height+'</w:trPr><w:tc>');
  }
  return xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+table+
    '<w:sectPr><w:pgSz w:w="9600" w:h="'+(field?10000:3750)+'"/>'+
    '<w:pgMar w:top="600" w:bottom="600" w:left="600" w:right="600" w:header="300" w:footer="300"/>'+
    '</w:sectPr></w:body>');
}

export async function tableCondition(ctx,test,name,field) {
  const {project,savedChecklistSamples:out,shot,until,evaluate,activeDocument,hit}=ctx;
  const file=join(project,name);
  test.prepare(xml=>tableCase(xml,field));
  const prior=readFileSync(file),source=unzipSync(prior);
  const d=localDocxDriver(ctx),events=[];
  const record=()=>test.report('table-operations',{source:hash(prior),style:hash(source[styles]),events});
  await test.open();
  const active=async()=>ctx.host.runtime.tree.startById('mokrew.document.docx').get(await activeDocument()).native;
  const table=async()=>{
    const id=(await test.read({scope:'body'})).items.find(b=>b.type==='table').id;
    return test.read({scope:'table',id,explainFormat:true,limit:12});
  };
  const checkPackage=bytes=>{
    const parts=unzipSync(bytes);
    assert.deepEqual(parts[styles],source[styles]);
    const xml=strFromU8(parts[main]);
    assert.equal(look(xml),look(strFromU8(source[main])));
    assert.equal((xml.match(/<w:shd\b/gu)??[]).length,0);
    assert.equal((xml.match(/<w:tblStyle w:val="ShiftGrid"/gu)??[]).length,1);
    if(field){
      assert.equal((xml.match(/w:instr="=SUM\(ABOVE\)"/gu)??[]).length,1);
      assert.ok(/<w:fldSimple\b[^>]+>[\s\S]*?<w:b(?: [^>]*)?\/>[\s\S]*?>9<\/w:t>/u.test(xml));
    }
    return hash(bytes);
  };
  const persist=async()=>{
    const session=await active(),frozen=capture(session);
    const result=independent(frozen);
    const digest=checkPackage(result.bytes.incremental);
    assert.equal(frozen.ast,session.ast());
    assert.equal(hash(readFileSync(file)),hash(prior));
    writeFileSync(join(out,'compiled.docx'),result.bytes.incremental);
    await test.reopen();
    events.push({action:'compiled-saved',snapshot:result.snapshot,digest,actual:checkPackage(readFileSync(file))});
    record();
  };
  const edit=async()=>{
    const selector='button.document-mode[aria-label="编辑"]';
    if(await evaluate('Boolean('+ctx.ui(selector)+')'))await hit('Resume paper editing',selector);
  };
  const change=async action=>{
    const before=(await d.status()).cursor;
    await action();
    await until(async()=>(await d.status()).cursor===before+1,'one new operation');
  };
  if (field)return formulaCondition(ctx,test,{events,d,record,edit,persist,table,change});
  const initial=await table();
  const baseIds=initial.items.map(r=>r.id);
  const template=['firstRow','band1Horz','band1Horz','band2Horz','lastRow'];
  const colors={firstRow:'#D8E5EA',band1Horz:'#F0F5F6',band2Horz:'#F5F0E6',lastRow:'#E2EEE4'};
  const state=async(action,added)=>{
    await until(async()=>(await table()).items.length===(added?6:5),action+' row count');
    const grid=await table();
    const expected=[...template];
    if(added)expected.splice(3,0,'band2Horz');
    const middle=grid.items.map(row=>row.cells[1]);
    assert.deepEqual(middle.map(c=>c.styleTrace.shadingSource),expected);
    assert.deepEqual(middle.map(c=>c.shading.fill),expected.map(r=>colors[r]));
    const rows=grid.items.map(i=>i.id),ids=middle.map(c=>c.firstBlock.id);
    assert.equal(new Set(rows).size,rows.length);
    assert.deepEqual(rows.filter((_,i)=>!added||i!==2),baseIds);
    const rendered=()=>evaluate('Array.from(document.querySelectorAll(".document-body .office-page p[data-paragraph]"),p=>({id:p.dataset.paragraph,page:Number(p.closest("[data-document-page]").dataset.documentPage),rgb:p.closest("td,th")&&getComputedStyle(p.closest("td,th")).backgroundColor})).filter(p=>'+JSON.stringify(ids)+'.includes(p.id))');
    await until(async()=>(await rendered()).length===ids.length+1,action+' repeated header');
    const pages=await test.pages('pages-'+action);
    const painted=await rendered();
    events.push({action,rows,ids,expected,painted,grid,status:await d.status()});record();
    assert.equal(pages.length,2);
    assert.equal(pages[1].items.filter(i=>i.repeated&&i.paragraphId===ids[0]).length,1);
    const [header,...data]=ids;
    assert.deepEqual(painted.filter(i=>i.id!==header).map(i=>i.id),data);
    assert.deepEqual(painted.filter(i=>i.id===header).map(i=>i.page),[1,2]);
    for(const p of painted) {
      const rgb=colors[expected[ids.indexOf(p.id)]].slice(1).match(/../gu).map(n=>Number.parseInt(n,16));
      assert.equal(p.rgb,'rgb('+rgb.join(', ')+')');
    }
    return grid;
  };
  const insert=grid=>test.edit({kind:'word.insertTableRow',tableId:grid.table.id,referenceRowId:grid.items[1].id,position:'after'});
  await state('original',false);
  await change(()=>insert(initial));await state('automatic',true);
  await d.history('撤销');await state('undo',false);
  await d.history('重做');await state('redo',true);
  await d.history('撤销');await state('restored',false);
  const selector='.document-body p[data-paragraph="'+initial.items[1].cells[0].firstBlock.id+'"]';
  await d.clickGlyph(selector,1);
  await hit('Open table tools','.document-ribbon:not([hidden]) [data-office-tab="table"]');
  await change(()=>clickWordRibbon(ctx,'button[aria-label="下方插入行"].office-action:enabled'));
  await state('manual',true);
  await shot('condition-after-insert');
  await persist();
  const cold=await state('cold',true);
  await edit();
  await change(()=>test.edit({kind:'word.deleteTableRow',tableId:cold.table.id,rowId:cold.items[2].id}));
  await state('delete',false);
  await d.history('撤销');await state('undo-delete',true);
  await shot('condition-repeat');
  ctx.passed('DOCX-07-DS-06');
}

async function formulaCondition(ctx,test,{events,d,record,edit,persist,table,change}) {
  const {until,shot,hit,evaluate}=ctx;
  const fields=async()=>{
    const items=(await test.read({scope:'fields'})).items;
    assert.equal(items.length,1);
    return test.read({scope:'fields',id:items[0].id});
  };
  const read=async(action,values,stored,expected)=>{
    await until(async()=>(await fields()).field.result===stored,action+' cached result');
    const grid=await table();
    const detail=await fields();
    const {field,tableFormula:trace}=detail;
    const actual=grid.items.map(r=>r.cells[1].firstBlock.preview);
    events.push({action,actual,detail,target:grid.items.at(-1).cells[1],status:await d.status()});
    record();
    assert.deepEqual(actual,['Pressure',...values,stored]);
    assert.equal(field.instruction,formula);
    assert.equal(field.representation,'simple');
    assert.equal(field.paragraphId,'word:para:43000131');
    assert.equal(trace.target,'B'+actual.length);
    assert.equal(trace.range,'B1:B'+(actual.length-1));
    assert.equal(trace.result,expected);
    assert.equal(trace.blankHandling,'skip');
    assert.equal(trace.blank,values.filter(v=>v==='').length);
    assert.equal(trace.numeric,3);
    assert.deepEqual(trace.cells.items,actual.slice(0,-1).map((v,i)=>({address:'B'+(i+1),kind:i===0?'text':v===''?'blank':'number'})));
    assert.equal(grid.items.at(-1).cells[1].styleTrace.shadingSource,'lastRow');
    assert.equal(grid.items.at(-1).cells[1].shading.fill,'#E2EEE4');
    await until(()=>evaluate('document.querySelector(\'p[data-paragraph="word:para:43000131"]\')?.textContent.trim()==='+JSON.stringify(stored)),action+' in table');
    return grid;
  };
  const refresh=async()=>{
    await test.pages('before-refresh-'+events.length);
    await evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
    await hit('Open field controls','[role=tab][aria-label="引用"]');
    await d.command('更新所有正文域');
  };
  const agent=async()=>test.edit({kind:'word.refreshFields',fieldIds:[(await fields()).field.id],report:true});
  const remove=async index=>{
    const grid=await table();
    assert.ok(grid.items[index].cells.every(c=>!c.firstBlock.preview));
    await test.edit({kind:'word.deleteTableRow',tableId:grid.table.id,rowId:grid.items[index].id});
  };
  const fill=async text=>test.edit({kind:'word.editTextSelection',paragraphId:'word:para:43000121',startOffset:0,endOffset:1,text});
  const a=['2','3','','4'],b=['2','','3','4'],c=['2','3','4'],e=['2','3','5'];
  await read('stale',a,cache,'9');
  await change(refresh);await read('paper',a,'9','9');
  await d.history('撤销');await read('undo',a,cache,'9');
  await d.history('重做');await read('redo',a,'9','9');
  await d.history('撤销');await read('stale-again',a,cache,'9');
  await change(agent);await read('agent',a,'9','9');
  await change(()=>remove(3));
  const contiguous=await read('close-gap',c,'9','9');
  await change(()=>test.edit({kind:'word.insertTableRow',tableId:contiguous.table.id,referenceRowId:contiguous.items[1].id,position:'after'}));
  await read('gap-moved',b,'9','9');
  await shot('blank-moved');
  await change(()=>remove(2));await read('contiguous',c,'9','9');
  await change(()=>fill('5'));await read('changed',e,'9','10');
  await change(refresh);await read('ten',e,'10','10');
  await change(()=>fill('4'));await read('pending-nine',c,'10','9');
  await change(agent);await read('nine',c,'9','9');
  await persist();
  await read('cold',c,'9','9');
  await shot('total-reopened');
  await edit();await change(()=>fill('5'));
  await change(agent);await read('continue',e,'10','10');
  await d.history('撤销');await read('undo-refresh',e,'9','10');
  await d.history('撤销');await read('undo-source',c,'9','9');
  ctx.passed('DOCX-07-DF-06');
}
