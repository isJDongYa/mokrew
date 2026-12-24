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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {pathToFileURL} from 'node:url';
import {checkSessionDesktop} from './check-document-session-desktop.mjs';

const priority=process.env.MOKREW_XLSX_BOOK_CASE==='priority';
const name=priority?'arch07-priority-714d84129691.xlsx':'arch07-input-b5c6407dfdfe.xlsx';
export const ruleEventFixtures=[name];
export async function checkRuleEvents(ctx){
  const {activeDocument,host,evaluate,hit,pressEnter,ui,gridValue}=ctx;
  const until=(fn,description)=>ctx.until(fn,description,120000);
  const tab=priority?'Cold chain':'Data',ref=priority?'D5':'A3';
  const colors=()=>evaluate(`Object.fromEntries(['D1','D3','D4','D5','D6'].map(ref=>[ref,getComputedStyle(document.querySelector('.worksheet-grid td[data-cell="'+ref+'"]')).color]))`);
  const grid='.worksheet-grid:not([hidden])';
  const sheetId='workbook:sheet:1';
  let initialPaint,initialRules;
  const paint=async()=>{
    const id=await activeDocument();
    const {revision}=await host.runtime.dispatch('document.status',{id});
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision==='+JSON.stringify(String(revision))),'paint committed workbook rules');
  };
  const original=priority?readFileSync(join(ctx.project,name)):undefined;
  const session=priority?ctx:{...ctx,until,openOffice:(name,surface)=>ctx.openOffice(name,surface,120000),
    saveDocument:()=>ctx.saveDocument(120000),
    reopenSavedOffice:(name,surface)=>ctx.reopenSavedOffice(name,surface,120000)};
  await checkSessionDesktop(session,{
    name,surface:grid,initial:priority?false:1,changed:priority?true:2,
    async show(expected){
      await paint();
      if(priority){
        await gridValue(tab,'D5','10.2');
        const color=expected?'rgb(255, 224, 155)':'rgb(245, 182, 177)';
        await until(()=>evaluate('getComputedStyle('+ui(grid+' td[data-cell="D5"]')+').backgroundColor==='+JSON.stringify(color)),'stop rule color');
      }else{
        await gridValue(tab,'D1','-1254');
        await gridValue(tab,'D3',expected===1?'-1254':'1257');
        await gridValue(tab,'D4','1257');
        await gridValue(tab,'D5','-1260');
        const style=await colors();
        initialPaint??=style;
        console.log('color',style);
        assert.equal(initialPaint.D3,'rgb(179, 56, 36)');
        assert.equal(initialPaint.D5,initialPaint.D3);
        assert.notEqual(initialPaint.D1,initialPaint.D3);
        assert.notEqual(initialPaint.D3,initialPaint.D4);
        assert.equal(style.D3,expected===1?initialPaint.D3:initialPaint.D4);
        for(const addr of ['D1','D4','D5','D6'])assert.equal(style[addr],initialPaint[addr]);
        const snapshot=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'})).content;
        const rules=snapshot.workbook.sheets[0].conditionalFormattingRules;
        initialRules??=rules;
        assert.deepEqual(rules,initialRules);
      }
    },
    async query(read){
      const inspect=(cell,scope='cell')=>read({xlsx:{scope,sheetId,cell}});
      const reply=await inspect(ref);
      if(priority){
        const rules=(await inspect('D5','details')).content.xlsx.items;
        const stop=rules.find(v=>v.kind==='conditional'&&v.stopIfTrue);
        const objects=(await read({xlsx:{scope:'objects',sheetId}})).content.xlsx.items;
        const moving=objects.find(v=>v.kind==='conditionalFormattingRule'&&v.type==='cellIs');
        const validation=rules.find(v=>v.kind==='validation');
        assert.equal(validation.formula1,'AND(ISNUMBER(D5),D5>0)');
        assert.equal(validation.enforced,true);
        assert.equal(!!stop,true);assert.equal(!!moving,true);
        assert.equal(moving.priority+stop.priority,3);
        return {reply,value:moving.priority===1,moving,rules,objects};
      }
      const value=reply.content.xlsx.cell.value,neighbors={};
      for(const [cell,v] of Object.entries({D1:-1254,D3:value===1?-1254:1257,D4:1257,D5:-1260,D16002:49251})){
        const neighbor=await inspect(cell);
        assert.equal(neighbor.document.revision,reply.document.revision);
        const c=neighbor.content.xlsx.cell;
        assert.equal(c.value,v);
        neighbors[cell]=c;
      }
      return {reply,value,neighbors};
    },
    async manual(){
      await paint();
      await pressEnter('.worksheet-formula > input:first-child',ref);
      await until(()=>evaluate(ui('td.worksheet-active-cell')+'?.dataset.cell==='+JSON.stringify(ref)),'select '+ref);
      if(!priority)return pressEnter('.worksheet-formula-input','2');
      await hit('open home','.document-ribbon [role=tab][aria-label="开始"]');
      await hit('open rule manager','.document-ribbon button[aria-label="条件格式"]:not(:disabled)');
      await hit('select rule two','.sheet-conditional-manager [role=option][data-rule-priority="2"]');
      await hit('raise priority','.sheet-conditional-manager button[aria-label="提高优先级"]:not(:disabled)');
    },
    agent({moving}){
      return priority?{kind:'sheet.setConditionalFormattingRule',sheetId,ruleId:moving.id,priority:1,
        type:'cellIs',operator:'greaterThanOrEqual',formulas:['8'],ranges:['D5:D14'],dxfId:1,stopIfTrue:false}:
        {kind:'sheet.setCell',cell:'A3',sheet:sheetId,value:2};
    },
    compare(a,b){assert.deepEqual(a.rules??a.neighbors,b.rules??b.neighbors)},
  });
  if(priority){
    const {createXlsxDocumentSession:open}=await import(pathToFileURL(join(ctx.tree,
      'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')));
    const proof=[];
    for(const [stage,bytes] of [['original',original],['saved',readFileSync(join(ctx.project,name))]]){
      for(const preview of [true,false]){
        const s=open(name,bytes,{preview,calculateOnOpen:false});
        try{
          const before=s.state(),ast=s.ast();
          const query=scope=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,sheetId,cell:ref}}).xlsx;
          const stop=query('details').items.find(x=>x.kind==='conditional'&&x.stopIfTrue).priority;
          assert.equal(stop,stage==='original'?1:2);
          assert.throws(()=>s.apply({kind:'sheet.setCell',sheet:sheetId,cell:ref,value:-1}),{code:'XLSX_VALIDATION'});
          assert.equal(s.ast(),ast);assert.deepEqual(s.state(),before);
          assert.equal(query('cell').cell.value,10.2);
          proof.push({stage,preview,stop,ref,invalid:-1,retained:10.2,code:'XLSX_VALIDATION'});
        }finally{s.close()}
      }
    }
    if(ctx.savedChecklistSamples)writeFileSync(join(ctx.savedChecklistSamples,'validation.json'),JSON.stringify(proof,null,2));
  }
}
