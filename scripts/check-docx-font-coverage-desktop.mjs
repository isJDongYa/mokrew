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
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';
import { writeFileSync } from 'node:fs';
import { strFromU8, strToU8 } from 'fflate';
import { sample } from './check-docx-paragraph-geometry-desktop.mjs';
export const coverageFiles=['docx-04-multilingual-formatting.docx'];
const alias='Local Cluster Trial';
const target='word:para:78AA0701';
const p='.document-body .office-page p[data-paragraph="'+target+'"]';
const text='A\u0301\uf041校M';
const run=(font,value)=>'<w:r><w:rPr><w:rFonts w:ascii="'+font+'" w:hAnsi="'+font+'" w:eastAsia="'+font+'"/><w:sz w:val="36"/></w:rPr><w:t>'+value+'</w:t></w:r>';
export async function checkFontCoverage(ctx){
  assert.equal(process.platform,'darwin');
  const {evaluate,call,until,shot,passed,savedChecklistSamples:out}=ctx;
  const {test,d,start,capture}=sample(ctx,coverageFiles[0],'coverage');
  const group='<w:p w14:paraId="78AA0701">'+run('Arial',text.slice(0,2))+run(alias,text[2])+run('PingFang SC',text[3])+run('Missing Declared',text[4])+'</w:p>';
  const control='<w:p w14:paraId="78AA0702">'+run('Arial','Stable control')+'</w:p>';
  test.prepare((xml,parts)=>{
    const f='word/fontTable.xml';
    parts[f]=strToU8(strFromU8(parts[f]).replace('</w:fonts>','<w:font w:name="Missing Declared"><w:altName w:val="Arial"/></w:font></w:fonts>'));
    return xml.replace(/<w:body>[\s\S]*?<w:sectPr\b/u,'<w:body>'+group+control+'<w:sectPr');
  });
  await evaluate(`(async()=>{window.testFace=await new FontFace('${alias}','local("Wingdings-Regular")').load();document.fonts.add(window.testFace);await document.fonts.ready;return true})()`);
  await start();
  const logical=await test.read({scope:'paragraph',id:target});
  assert.equal(logical.text,text);
  const faces=async()=>{
    await call('DOM.enable',{});await call('CSS.enable',{});
    const {root}=await call('DOM.getDocument',{});
    const {nodeIds}=await call('DOM.querySelectorAll',{nodeId:root.nodeId,selector:p+' .word-run'});
    const result=[];
    for(const nodeId of nodeIds)result.push((await call('CSS.getPlatformFontsForNode',{nodeId})).fonts);
    return result;
  };
  const stats=()=>evaluate('JSON.parse(document.querySelector(".document-body [data-word-reflow]")?.dataset.wordReflow||"null")');
  const measure=async(label)=>{
    const devices=await faces();
    const report=await stats();
    assert.equal(await d.select(p,p,0,text.length),text);
    const selection=await until(async()=>{
      const v=await test.read({scope:'selection'}).catch(()=>undefined);
      return v?.items[0]?.text===text && v.glyphs?.length===4&&v;
    },label+' four selected clusters');
    await capture(label,{devices,report,selection});
    assert.deepEqual(selection.glyphs.map(g=>[g.start,g.end]),[[0,2],[2,3],[3,4],[4,5]]);
    assert.ok(selection.glyphs.every(g=>g.baseline>0&&g.advance>0));
    assert.equal(selection.glyphs[3].source,'fallback');
    assert.equal(selection.glyphs[3].family,'Arial');
    assert.equal(devices[3][0].postScriptName,'ArialMT');
    assert.equal(selection.metricUnit,'css-px');
    assert.deepEqual(await test.read({scope:'paragraph',id:target}),logical);
    await shot('glyphs-'+label);
    return {selection,devices,report};
  };
  const swap=async activate=>{
    const prior=await stats();
    const range=()=>evaluate('({text:getSelection().toString(),direction:getSelection().direction,body:document.activeElement?.matches(".document-body,[data-word-paper-text]")})');
    await d.select(p,p,0,text.length,true);
    const before=await range();
    assert.deepEqual(before,{text,direction:'backward',body:true});
    const readRange=()=>until(async()=>{
      try {
        return (await test.read({scope:'selection'})).items.map(
          ({paragraphId,startOffset,endOffset,text})=>({paragraphId,startOffset,endOffset,text}));
      } catch (error) {
        if(error.code!=='docx-layout-unavailable') throw error;
      }
    },'publish the paginated selection to the Agent');
    const agentBefore=await readRange();
    assert.deepEqual(agentBefore,[{paragraphId:target,startOffset:0,endOffset:text.length,text}]);
    await evaluate(`(async()=>{document.fonts.${activate?'add':'delete'}(window.testFace);await document.fonts.ready;window.dispatchEvent(new Event('focus'));return true})()`);
    await until(async()=> (await stats())?.generation>prior.generation,'reflow changed face');
    const after=await range();
    const agentAfter=await readRange();
    await capture(activate?'selection after font install':'selection after font removal',{before,after,agentBefore,agentAfter});
    assert.deepEqual(after,before);
    assert.deepEqual(agentAfter,agentBefore);
  };
  try {
    const first=await measure('installed');
    await swap(false);
    const fallback=await measure('removed');
    await swap(true);
    const restored=await measure('restored');
    assert.deepEqual(restored.selection.glyphs,first.selection.glyphs);
    assert.equal(first.selection.glyphs[1].source,'declared');
    assert.equal(fallback.selection.glyphs[1].source,'missing');
    for (const {report} of [fallback,restored]) {
      assert.equal(report.measured,1);assert.equal(report.reused,1);
      assert.ok(report.measuredKeys[0].endsWith(target));
    }
    assert.deepEqual(fallback.selection.glyphs[0],first.selection.glyphs[0]);
    assert.deepEqual(fallback.selection.glyphs.at(-1),first.selection.glyphs.at(-1));
    const names=[first,fallback,restored].map(s=>s.devices[1][0].postScriptName);
    const script=join(out,'coverage.swift');
    writeFileSync(script,`import Foundation
import CoreText
for name in CommandLine.arguments.dropFirst() {
    let f=CTFontCreateWithName(name as CFString,32,nil)
    var u: UniChar = 0xf041, glyph: CGGlyph = 0
    _ = CTFontGetGlyphsForCharacters(f,&u,&glyph,1)
    print(CTFontCopyPostScriptName(f), glyph)
}`);
    const data=execFileSync('swift',[script,...names],{encoding:'utf8'}).trim();
    test.report('native-glyphs',{names,data});
    const ids=data.split('\n').map(row=>Number(row.split(' ').at(-1)));
    assert.ok(ids[0]>0&&ids[1]===0&&ids[0]===ids[2]);
  } finally { await evaluate('document.fonts.delete(window.testFace)') }
  passed('DOCX-07-ST-04');
}
