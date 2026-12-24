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
import {installMemoryClipboard} from './docx-memory-clipboard.mjs';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';
import {name,source,destination,fixture,legacy,summary,validate,glyph,font} from './docx-extended-symbol.mjs';
export const files=[name];
export async function checkExtendedSymbol(c){
  const file=join(c.project,name),copy=assertTestCopy(c.project,name);
  assert.ok(copy.hash.startsWith('629a721c6698'));
  const seed=fixture(readFileSync(file));writeFileSync(file,seed);
  const d=localDocxDriver(c),evidence={source:copy.hash,clipboard:'renderer',fallback:legacy(seed),steps:[]};
  const paragraph=id=>'.document-body .office-page:not(.word-measure):not([hidden]) p[data-paragraph="'+id+'"]';
  const selector=paragraph(source)+' [data-word-declared-font="'+font+'"],'+paragraph(destination)+' [data-word-declared-font="'+font+'"]';
  const inspect=async(step,edited)=>{
    await c.until(async()=>(await d.word()).blocks[1].text===(edited?'A'+glyph+'B':'Next'),step+' destination');
    const word=await d.word(),rows=word.blocks.slice(0,2).map(summary),status=await d.status();
    validate(rows[0]);if(edited)validate(rows[1]);
    await c.until(()=>c.evaluate('document.querySelectorAll('+JSON.stringify(selector)+').length==='+(edited?2:1)),step+' native symbol run');
    const {root}=await c.call('DOM.getDocument');
    const {nodeIds}=await c.call('DOM.querySelectorAll',{nodeId:root.nodeId,selector});
    const fonts=[];
    for(const nodeId of nodeIds)fonts.push((await c.call('CSS.getPlatformFontsForNode',{nodeId})).fonts);
    evidence.steps.push({step,rows,cursor:status.cursor,fonts});
    d.record('extended-symbol',null,evidence);
    assert.ok(fonts.every(list=>list.some(item=>item.glyphCount>0&&item.familyName===font)));
    await c.shot('extended-'+step);
  };
  const clipboard=await installMemoryClipboard(c);
  try{
    await c.resize(1650,1040);await d.scenario(name);
    await c.call('DOM.enable');await c.call('CSS.enable');
    await inspect('original',false);
    const first=paragraph(source),second=paragraph(destination),shown='.document-ribbon:not([hidden]) ';
    assert.equal(await d.select(first,first,0,4),'A'+glyph+'B');
    await c.mouseClick(shown+'button[aria-label="复制"]:enabled');
    const data=await c.until(async()=>{const clip=await clipboard.read();return clip['text/html']&&clip},'read rich copy');
    assert.equal(data['text/plain'],'A'+glyph+'B');assert.match(data['text/html'],/data-mokrew-clip/u);
    evidence.copy=data;
    assert.equal(await d.select(second,second,0,4),'Next');
    await c.mouseClick(shown+'.word-paste-split button[aria-label="粘贴"]:enabled');
    await inspect('pasted',true);
    await d.history('撤销');await inspect('undo',false);
    await d.history('重做');await inspect('redo',true);
    assert.deepEqual(evidence.steps.map(s=>s.cursor),[0,1,0,1]);
    await c.saveDocument();copyFileSync(file,join(c.savedChecklistSamples,'extended-symbol.docx'));
    evidence.savedFallback=legacy(readFileSync(file));
    assert.deepEqual(evidence.savedFallback,['AWaveB','A'+glyph+'B']);
    await c.reopenSavedOffice(name,'.office-page');await inspect('reopened',true);
    copy.check();c.passed('HX-16','MX-045');
  }finally{await clipboard.dispose()}
}
