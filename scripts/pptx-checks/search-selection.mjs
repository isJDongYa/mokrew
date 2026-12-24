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
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { installed } from '../document-check.mjs';
import { decks, session } from './support/deck.mjs';

const { build, output, read } = decks('search-selection');
const { createPptxDocumentSession: open } = await session();
const { pptxSearchMatches } = await installed('growth.document.pptx/dist/engine/pptxRuntime/ast/search.js');
const { readPptxAgentView } = await installed('growth.document.pptx/dist/engine/pptxRuntime/ast/agentView.js');
const report = { build, search:0, lookup:0, invalid:[], inputs:{} };
const inputs = {
  P058: 'pptx-12-native-text-search.pptx',
  P068: 'pptx-21-text-ranges-symbols-and-fields.pptx',
  P130: 'pptx-85-nested-connected-drawing-groups.pptx',
};
const searches = createHash('sha256'), selections = createHash('sha256');
function checkSearch(presentation,queries) {
  for (const query of queries) for (const notes of [true,false]) for (const page of [undefined,1,presentation.slides.length,0,999]) {
    const hits = [...pptxSearchMatches(presentation,query,page,notes)];
    if (!query || page === 0 || page > presentation.slides.length) assert.deepEqual(hits,[]);
    for (const hit of hits) {
      if (page !== undefined) assert.equal(hit.page,page);
      assert.equal(hit.slideId,presentation.slides[hit.page-1].id);
      assert.ok(hit.offset >= 0 && hit.length > 0);
      if (!notes) assert.ok(hit.shape);
    }
    if (presentation === simulated && page === undefined) {
      const offsets = hits.map(hit => hit.offset);
      if (query === 'ab') assert.equal(offsets.length,3);
      if (query === 'Notes') assert.equal(offsets.length,notes ? 1 : 0);
      if (query === '👨') assert.equal(offsets.length,0);
      if (query === '👨‍👩‍👧‍👦') assert.equal(offsets.length,1);
      if (query === '[A]') assert.equal(offsets.length,1);
    }
    searches.update(JSON.stringify({ query, notes, page, hits }));
    report.search++;
  }
}
const simulated=Object.freeze({slides:[{id:'test',notes:{text:'Notes café\r\n𐐷'},elements:[
  {id:'1',name:'Unicode',text:'a\u0301 and a + A, 𐐷 ab ab ab 🎵 👨‍👩‍👧‍👦'},
  {id:'2',text:'hidden',hidden:true},
  {id:'3',name:'table',rows:[{cells:[{id:'s',text:'a café* [A] \\ .?'},{id:'t',text:'hidden',horizontalMerge:true}]}]}
]}]});
checkSearch(simulated,['','a','a\u0301','\u0301','𐐷','ab','🎵','👨','👨‍👩‍👧‍👦','Notes','hidden','café','*','[A]','\\','.?','\r','\r\n']);
for(const file of ['P058','P068','P130']){
  const input=read(inputs[file]),doc=open(file+'.pptx',input);
  try{
    report.inputs[file]=createHash('sha256').update(input).digest('hex');
    const ast=doc.ast(),presentation=ast.presentation;
    checkSearch(presentation,['Calibration','Checklist','𐐷','Ω','SAFE','Gate','[A]','?']);
    const reject=(reason,state,selector,pattern)=>{
      assert.throws(()=>readPptxAgentView(state,selector),pattern);
      report.invalid.push(file+'-'+reason);
    };
    for(const [page,slide]of presentation.slides.entries()){
      function walk(items,parents=[]){
        for(const shape of items){
          const selector={scope:'shape',slideId:slide.id,page:page+1,shapeId:shape.id,groupPath:parents};
          const direct=readPptxAgentView(ast,selector);
          const response=doc.preview({view:'pptx-agent-ast',selector});
          assert.equal(response.kind,direct.kind);
          assert.deepEqual(response.pptx,direct.pptx);
          assert.equal(direct.pptx.shape.shapeId,shape.id);
          assert.deepEqual(direct.pptx.shape.groupPath,parents);
          assert.equal(direct.pptx.shape.slideId,slide.id);
          selections.update(JSON.stringify(direct));
          report.lookup++;
          if(shape.children)walk(shape.children,[...parents,shape.id]);
        }
      }
      walk(slide.elements);
    }
    const first=presentation.slides[0],roster=slides=>({...ast,presentation:{...presentation,slides}});
    reject('duplicate-page',roster([first,first]),{scope:'slide',slideId:first.id},/ID 重复/);
    reject('missing-page',ast,{scope:'slide',slideId:'9999999'},/不存在/);
    reject('position',ast,{scope:'slide',slideId:first.id,page:2},/不匹配/);
    if(file==='P130'){
      const slide=presentation.slides[2],selector={scope:'shape',slideId:slide.id,shapeId:'71'};
      const leaf=slide.elements.find(s=>s.id==='79').children.find(s=>s.id==='78').children.find(s=>s.id==='71');
      reject('duplicate-shape',roster([{...slide,elements:[leaf,...slide.elements]}]),selector,/ID 重复/);
      reject('wrong-owner',ast,{...selector,groupPath:['78']},/不匹配/);
      reject('missing-shape',ast,{...selector,shapeId:'9999999'},/不存在/);
    }
    assert.equal(doc.ast(),ast);
  }finally{doc.close()}
}
assert.deepEqual([report.search,report.lookup,report.invalid.length],[420,72,12]);
report.searchDigest=searches.digest('hex');
report.lookupDigest=selections.digest('hex');
writeFileSync(join(output,'search.json'),JSON.stringify(report,null,2)+'\n');
console.log(report);
