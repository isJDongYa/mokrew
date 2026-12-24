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
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {createHash} from 'node:crypto';
import {fixture,filename,groups,values,verify} from './docx-intrinsic-fields.mjs';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';

export const files=[filename];
const sha=path=>createHash('sha256').update(readFileSync(path)).digest('hex');
export async function checkIntrinsicFields(c){
  const file=join(c.project,filename),copy=assertTestCopy(c.project,filename);
  assert.ok(copy.hash.startsWith('2eef563838e1'));
  writeFileSync(file,fixture(readFileSync(file)));
  const d=localDocxDriver(c),selector='.document-body .office-page[data-document-page]:not(.word-measure):not([hidden]) p[data-paragraph] [data-word-field-id]';
  const evidence={source:copy.hash,input:sha(file),steps:[]};
  const labels=groups.flatMap(item=>item.expected),ink=groups.flatMap(item=>item.paint??item.expected);
  const inspect=async(step,updated)=>{
    await c.until(async()=>(await d.word()).fields.every(f=>updated?f.result!=='OLD':f.result==='OLD'),step+' refresh complete');
    const w=await d.word(),rows=values(w);verify(rows,labels,updated);
    const state=await d.status();
    const dom=await c.until(()=>c.evaluate(`(()=>{
      const fields=Array.from(document.querySelectorAll(${JSON.stringify(selector)}));
      if(fields.length!==${ink.length} || fields.some((n,i)=>Number(n.dataset.wordInlineLength)!==${JSON.stringify(rows.map(f=>f.cache.length))}[i])) return;
      return fields.map(node=>{
        const style=getComputedStyle(node);
        return {value:node.textContent,font:node.dataset.wordDeclaredFont,size:parseFloat(style.fontSize),
          line:style.lineHeight,source:node.dataset.wordInlineLength,paragraph:getComputedStyle(node.closest('p')).direction,
          direction:style.direction,advance:node.getBoundingClientRect().width};
      });
    })()`),step+' all field runs rendered');
    const record={step,rows,dom,disk:sha(file),session:state.id,cursor:state.cursor};
    evidence.steps.push(record);d.record('intrinsic-fields',null,evidence);
    assert.deepEqual(dom.map(item=>item.value),ink);
    assert.ok(dom.every(node=>node.advance>0));
    assert.deepEqual(dom.map(n=>Number(n.source)),rows.map(f=>f.cache.length));
    const bidi=dom.slice(-11,-6),symbols=dom.slice(-6);
    assert.deepEqual(bidi.map(x=>x.paragraph),['rtl','ltr','rtl','ltr','rtl']);
    assert.ok(bidi.every(x=>x.direction==='ltr'));
    assert.equal(symbols[2].font,'Arial');assert.ok(Math.abs(symbols[2].size-24)<0.1);
    assert.equal(symbols[4].font,'Missing Field Font 918');assert.ok(Math.abs(symbols[4].size-32)<0.1);
    assert.equal(symbols[4].line,'0px');assert.equal(symbols[5].font,'Symbol');
    await c.call('DOM.enable');await c.call('CSS.enable');
    const {root}=await c.call('DOM.getDocument');
    const {nodeIds}=await c.call('DOM.querySelectorAll',{nodeId:root.nodeId,selector});
    const fonts=[];
    for(const nodeId of nodeIds.slice(-6))fonts.push((await c.call('CSS.getPlatformFontsForNode',{nodeId})).fonts);
    record.fonts=fonts;d.record('intrinsic-fields',null,evidence);
    assert.ok(fonts.every(list=>list.some(face=>face.glyphCount>0&&face.familyName)));
    assert.ok(fonts[2].some(face=>face.familyName==='Arial'));
    assert.ok(fonts[4].every(face=>face.familyName!=='Missing Field Font 918'));
    await c.shot('intrinsic-'+step);
  };
  await c.resize(1650,1140);await d.scenario(filename);
  await inspect('source',false);await c.mouseClick('.document-ribbon:not([hidden]) [role=tab][aria-label="引用"]');
  await d.command('更新所有正文域');await inspect('refreshed',true);
  await d.history('撤销');await inspect('undo',false);
  await d.history('重做');await inspect('redo',true);
  assert.ok(evidence.steps.every(s=>s.disk===evidence.input));
  assert.deepEqual(evidence.steps.map(s=>s.cursor),[0,1,0,1]);
  await c.saveDocument();copyFileSync(file,join(c.savedChecklistSamples,'intrinsic-result.docx'));
  await c.reopenSavedOffice(filename,'.office-page');await inspect('reopened',true);
  assert.notEqual(sha(file),evidence.input);
  assert.notEqual(evidence.steps[0].session,evidence.steps.at(-1).session);
  copy.check();d.record('intrinsic-fields',filename,evidence);
  c.passed(...groups.map(item=>item.id));
}
