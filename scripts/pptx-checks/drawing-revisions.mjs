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
import { decks } from './support/deck.mjs';

const { output: folder, build } = decks('drawing-revisions');
const { drawingRevisionJournal, revisePptxDrawings } =
  await installed('growth.document.pptx/dist/engine/pptxRuntime/ast/drawingRevision.js');
const report = { build, comparisons:0, rejected:0, changed:0, unchanged:0, guards:[] };
const output=createHash('sha256');
const fixed=(...rows)=>Object.freeze(rows.map(r=>Object.freeze(r)));
const shape=(id,modificationId,children)=>({id,modificationId,children});
const slide=(id,tracked)=>{
  const elements=fixed(shape('2'),shape('3',tracked?0:undefined,
    fixed(shape('4',tracked?23:undefined),shape('5',tracked?4294967295:undefined,fixed(shape('7',tracked?1:undefined))))),
    shape('6',tracked?2:undefined));
  return {id,elements,directElements:elements};
};
const pages=fixed(slide('256',true),slide('257',false),slide('258',true),slide('259',true));
const ast=Object.freeze({presentation:Object.freeze({slides:pages}),
  dirtyFields:Object.freeze({'pptx:shape:256:3':Object.freeze(['text','modificationId'])}),
  dirtyNodeIds:Object.freeze(['pptx:shape:256:3','pptx:shape:259:2'])});
const original=JSON.stringify(ast);
function run(targets,replay){
  const order=[];
  let index=100;
  try{
    const journal=replay!==undefined?drawingRevisionJournal(replay):undefined;
    const next=revisePptxDrawings(ast,targets,occupied=>{
      order.push([...occupied]);
      return journal?journal.allocate(occupied):++index;
    });
    const values=journal?.finish();
    return {order,values,next,root:next===ast,
      same:pages.map((page,i)=>page===next.presentation.slides[i]),
      frozen:[next,next.presentation,next.presentation.slides,next.dirtyFields,next.dirtyNodeIds].map(Object.isFrozen)};
  }catch(e){return {order,reason:e.name+' '+e.message}}
}
function compare(targets,replay,expectedFailure=false){
  const result = run(targets, replay);
  if (!result.reason) {
    // Only these tracked nodes occur among the selected addresses. Descendants
    // are allocated in slide order even when the caller reverses its list.
    const edits = ['256:3','256:4','256:5','258:6','259:7'].filter(key => targets.includes('pptx:shape:' + key));
    assert.equal(result.root, edits.length === 0);
    assert.equal(result.order.length, edits.length);
    assert.deepEqual(result.frozen, [true,true,true,true,true]);
    assert.deepEqual(result.same, pages.map(page => !edits.some(key => key.startsWith(page.id + ':'))));
    for (const [index,key] of edits.entries()) {
      const [page,shape] = key.split(':');
      const slide = result.next.presentation.slides.find(item => item.id === page);
      for (const list of [slide.elements, slide.directElements]) {
        const group = list[1];
        const node = [group, ...group.children, ...group.children[1].children, list[2]].find(item => item.id === shape);
        assert.equal(node.modificationId, replay ? replay[index] : 101 + index);
      }
      const path = 'pptx:shape:' + key;
      assert.deepEqual(result.next.dirtyFields[path], ast.dirtyFields[path] ?? ['modificationId']);
      assert.ok(result.next.dirtyNodeIds.includes(path));
    }
  }
  assert.equal(!!result.reason,expectedFailure);
  assert.equal(original,JSON.stringify(ast));
  report.comparisons++;
  if(result.reason)report.rejected++;
  else if(result.root)report.unchanged++;
  else report.changed++;
  output.update(JSON.stringify({targets,replay,result}));
  return result;
}
const targets=['pptx:slide:256','pptx:shape:256:3','pptx:shape:256:4','pptx:shape:256:5','pptx:shape:257:4',
  'pptx:shape:259:7','pptx:shape:258:6','pptx:shape:256:2','pptx:shape:999:4','pptx:shape:256:missing'];
for(let i=0;i<2**targets.length;i++){
  const selected=targets.filter((_,n)=>i&(1<<n));
  if(i%7===0&&selected.length)selected.push(selected[0]);
  if(i%2)selected.reverse();
  compare(selected);
}
const pair=['pptx:shape:256:5','pptx:shape:256:3'];
for(const replay of [[0,100],[1,100],[23,100],[4294967295,100],[100,100],[100],[100,101,102],[-1,100],
  [4294967296,100],[1.1,100],[],null])compare(pair,replay,true);
const good=compare(pair,[101,102]);
assert.deepEqual(good.order,[[0,23,4294967295,1,2],[0,23,4294967295,1,2,101]]);
assert.equal(good.next.presentation.slides[0].elements[1].modificationId,101);
assert.equal(good.next.presentation.slides[0].directElements[1].children[1].modificationId,102);
assert.deepEqual(good.same,[false,true,true,true]);
report.guards=['depth-first','source-ids','duplicate-targets','direct-elements','unmodified-pages','replay-count','replay-range','duplicate-id'];
report.digest=output.digest('hex');
assert.deepEqual([report.comparisons,report.rejected,report.changed,report.unchanged],[1037,12,993,32]);
writeFileSync(join(folder,'plans.json'),JSON.stringify(report,null,2)+'\n');
console.log(report.comparisons,report.rejected,report.changed,report.unchanged);
