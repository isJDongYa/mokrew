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
import {readFileSync, writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8, strToU8, unzipSync, zipSync} from 'fflate';
import {installMemoryClipboard} from './docx-memory-clipboard.mjs';
import {setup} from './check-docx-paper-boundaries-desktop.mjs';
import {assertTestCopy, paragraphView, styleByChar, transferFixtures} from './check-docx-t021-desktop.mjs';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';

export const stylePasteFixtures=transferFixtures;
const ribbon='.document-ribbon:not([hidden])';
const target=p=>'.document-body[data-word-paper-editor] p[data-paragraph="'+p.id+'"]';
const parts=[{text:'Cross-',points:13},{text:'document label',points:24}];
const text=parts.map(item=>item.text).join('');
const main='word/document.xml', styles='word/styles.xml';
const definitions=w=>w.styleSheet.styles.filter(s=>s.type==='character'&&s.name.startsWith('Intake Label'));
const styleXml=archive=>strFromU8(archive[styles]).match(/<w:style\s[^>]*>[\s\S]*?<\/w:style>/gu)
  .filter(s=>s.includes('w:styleId="IntakeLabel'));

function prepareSource(filename) {
  const source=unzipSync(readFileSync(filename));
  const xml=strFromU8(source[main]);
  const style='<w:rStyle w:val="IntakeLabel"/>';
  const sample='<w:r><w:rPr>'+style+'</w:rPr><w:t>'+text+'</w:t></w:r>';
  assert.equal(xml.split(sample).length,2);
  const replacement=parts.map(({text,points})=>'<w:r><w:rPr>'+style+'<w:szCs w:val="'+points*2+
    '"/></w:rPr><w:t>'+text+'</w:t></w:r>').join('');
  source[main]=strToU8(xml.replace(sample,replacement));
  assert.doesNotMatch(styleXml(source)[0],/<w:szCs\b/u);
  writeFileSync(filename,zipSync(source));
}

function checkOverrides(runs,id) {
  assert.deepEqual(runs.map(r=>[r.text,r.styleId,r.fontSize,r.complexScriptFontSize,r.directFormat?.complexScriptFontSize]),
    parts.map(p=>[p.text,id,16,p.points,p.points]));
}

function readStyles(root) {
  return Array.from(root.querySelectorAll('[data-echo-word-style]'),node=>{
    const {name,format,direct}=JSON.parse(node.dataset.echoWordStyle);
    const style=node.isConnected&&getComputedStyle(node);
    return {text:node.textContent,name,format,direct,...(style?{size:style.fontSize,ink:style.color,bold:Number(style.fontWeight)>=600}:{})};
  });
}

export async function checkStylePaste(context) {
  const {project,mouseClick,until,resize,toggleMax,shot,evaluate,passed}=context;
  const [src,dst]=stylePasteFixtures;
  const source=assertTestCopy(project,src), destination=assertTestCopy(project,dst);
  prepareSource(join(project,src));
  const input=source.check();
  assert.notEqual(input,source.hash);
  const result={src,dst,source:source.hash,input,destination:destination.hash};
  const clip=await installMemoryClipboard(context);
  try {
    const driver=localDocxDriver(context);
    await resize(1530,965);
    await driver.scenario(src);
    const w=await driver.word(), first=w.blocks[1];
    assert.equal(first.text,text);
    checkOverrides(first.runs,'IntakeLabel');
    assert.equal(definitions(w).length,1);
    assert.equal(definitions(w)[0].runFormat.complexScriptFontSize,undefined);
    const beforeCopy=(await driver.status()).cursor;
    await driver.clickGlyph(target(first),2);
    assert.equal(await driver.select(target(first),target(first),0,text.length,true),text);
    await mouseClick(ribbon+' button[aria-label="复制"]:enabled');
    const copied=await until(async()=>{const data=await clip.read();return data['text/html']&&data},'two styled fragments in renderer clipboard');
    assert.equal(copied['text/plain'],text);
    assert.equal((await driver.status()).cursor,beforeCopy);
    result.clipboard=await evaluate('(()=>{const t=document.createElement("template");t.innerHTML='+JSON.stringify(copied['text/html'])+
      ';return ('+readStyles+')(t.content)})()');
    assert.deepEqual(result.clipboard.map(r=>[r.text,r.name,r.format.fontSize,r.format.complexScriptFontSize,r.direct?.complexScriptFontSize]),
      parts.map(p=>[p.text,'Intake Label',16,undefined,p.points]));
    await shot('style-paste-overrides-source');
    await toggleMax(false);
    const d=await setup(context,[dst],'style-overrides-history');
    const i=d.original.blocks.findIndex(p=>p.text.startsWith('Source style insertion'));
    assert.ok(i>0);
    const anchor=d.original.blocks[i], local=d.original.blocks.at(-1);
    assert.match(local.text,/retain destination definition/u);
    const original=definitions(d.original);
    assert.deepEqual(original.map(s=>s.id),['IntakeLabel']);
    const check=async doc=>{
      const p=doc.blocks[i], tail=doc.blocks.at(-1);
      assert.deepEqual(doc.blocks.map(p=>p.text),d.original.blocks.map((b,k)=>k===i?text+b.text:b.text));
      assert.deepEqual(paragraphView(tail),paragraphView(local));
      assert.equal(tail.runs.at(-1).styleId,'IntakeLabel');
      assert.deepEqual(styleByChar(p),[...styleByChar(first),...styleByChar(anchor)]);
      checkOverrides(p.runs.slice(0,2),'IntakeLabel2');
      const found=definitions(doc);
      assert.deepEqual(found.map(s=>s.id).sort(),['IntakeLabel','IntakeLabel2']);
      assert.deepEqual(found.find(s=>s.id==='IntakeLabel'),original[0]);
      const imported=found.find(s=>s.id==='IntakeLabel2');
      assert.equal(imported.name,'Intake Label (2)');
      assert.equal(imported.runFormat.fontSize,16);
      assert.equal(imported.runFormat.complexScriptFontSize,undefined);
      await d.idle();
      const spans=await evaluate('('+readStyles+')(document.querySelector('+JSON.stringify(target(p))+'))');
      assert.deepEqual(spans.map(r=>[r.text,r.name,r.direct?.complexScriptFontSize,r.ink,r.bold]),
        parts.map(item=>[item.text,'Intake Label (2)',item.points,'rgb(135, 61, 116)',true]));
      assert.equal(spans[0].size,spans[1].size,'English text still uses the common Latin size');
      return {spans,styles:found.map(s=>({id:s.id,name:s.name,format:s.runFormat}))};
    };
    await d.clickGlyph(target(anchor),0);
    await mouseClick(ribbon+' .word-paste-split button[aria-label="粘贴选项"]');
    const action='.overlay-layer [role=menuitem][aria-label="保留源格式"]:enabled';
    await d.observe(action);
    await mouseClick(action);
    await until(async()=>(await d.status()).cursor===d.baseline+1,'one transaction for the style and both overrides');
    const pasted=await d.capture('paste');
    result.paste=await check(pasted);
    d.record('style-paste-overrides',null,result);
    await shot('style-paste-overrides-retained');
    await d.replay('撤销',d.original);
    const undone=await d.word();
    assert.deepEqual(definitions(undone),original);
    assert.deepEqual(paragraphView(undone.blocks[i]),paragraphView(anchor));
    result.undoStyles=definitions(undone).map(s=>s.id);
    assert.equal((await d.status()).cursor,d.baseline);
    await d.replay('重做',pasted);
    result.redo=await check(await d.word());
    const saved=await d.reopen(pasted,target(anchor),['word/numbering.xml']);
    const xml=strFromU8(saved[main]);
    const importedRuns=xml.match(/<w:r(?:\s[^>]*)?>[\s\S]*?<\/w:r>/gu).filter(r=>r.includes('w:val="IntakeLabel2"'));
    assert.equal(importedRuns.length,2);
    for (const [i,run] of importedRuns.entries()) {
      assert.equal(run.match(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/u)?.[1],parts[i].text);
      assert.deepEqual(Array.from(run.matchAll(/<w:szCs\b[^>]*w:val="(\d+)"/gu),m=>Number(m[1])),[parts[i].points*2]);
    }
    const [own]=styleXml(d.before), pair=styleXml(saved);
    assert.equal(styleXml(d.before).length,1);
    assert.equal(pair.length,2);
    assert.ok(pair.includes(own),'local character style is byte-identical');
    const added=pair.find(s=>s.includes('w:styleId="IntakeLabel2"'));
    assert.match(added,/<w:name w:val="Intake Label \(2\)"/u);
    assert.match(added,/<w:sz w:val="32"/u);
    assert.doesNotMatch(added,/<w:szCs\b/u);
    result.savedXml={importedRuns,added,local:own};
    await mouseClick('button.document-mode[aria-label="编辑"]');
    await d.observe(target(anchor));
    result.reopened=await check(await d.word());
    assert.deepEqual(await clip.read(),copied);
    assert.equal(source.check(),input);
    result.saved=destination.check();
    assert.notEqual(result.saved,destination.hash);
    d.record('style-paste-overrides',null,result);
    passed('DOCX-paperStyleOverrides-one-imported-style-distinct-direct-szCs');
  } finally { await clip.dispose() }
}
