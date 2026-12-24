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
import { localDocxDriver, chooseWorkbenchTheme } from './check-docx-visual-desktop.mjs';
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import {setup} from './check-docx-region-transfer-desktop.mjs';
import {mappedThemeCopy} from './docx-theme-preset-input.mjs';

const name='docx-73-south-reach-theme-schemes.docx';
export const themeFixtures=[name];
const paper='.document-body .office-page[data-document-page="1"]';
const run = item => paper+' p[data-paragraph="word:para:0000735'+item+'"] .word-run:not(:empty)';
const design='.document-ribbon:not([hidden]) [role=tab][aria-label="设计"]';
const command = name => '.document-ribbon button[data-office-command-id='+JSON.stringify(name)+']:not(:disabled)';
const field = label => '.form-popover [aria-label='+JSON.stringify(label)+']';
const q = selector => 'document.querySelector('+JSON.stringify(selector)+')';

export async function checkDocxTheme(context) {
  const driver=localDocxDriver(context);
  const { openOffice,activeDocument,reopenSavedOffice,saveDocument,evaluate,until,shot,hit,
  passed,valueOf,toggleMax,resize,project,savedChecklistSamples,host } = context;
  const rendered = item => evaluate('(() => {const n='+q(run(item))+';const s=getComputedStyle(n);return [s.color,s.fontFamily,n.getBoundingClientRect().width]})()');
  const awaitPaint = (item,color) => until(async () => (await rendered(item))[0]===color,'the themed text color is rendered for paragraph '+item);
  const belongs = async (item,font) => assert.ok((await rendered(item))[1].includes(font),'paragraph '+item+' renders in '+font);
  const changeFonts = async group => {
    await belongs(2,group.major);
    await belongs(3,group.body);
    await belongs(4,group.east);
    await belongs(5,group.complex);
    await belongs(7,'Times New Roman');
  };
  const submit = () => evaluate(q('.form-popover form')+'.requestSubmit()');
  const contents = () => unzipSync(readFileSync(join(project,name)));
  const themePart = 'word/theme/theme1.xml';
  const themeXml = archive => Buffer.from(archive[themePart]).toString();
  const formatBlock = archive => themeXml(archive).match(/<a:fmtScheme\b[\s\S]*?<\/a:fmtScheme>/u)?.[0];

  await resize(1560,960);
  await openOffice(name,paper);
  await awaitPaint(2,'rgb(55, 102, 152)');
  const originalTint=(await rendered(6))[0];
  const source=readFileSync(join(project,name));
  const id73=await activeDocument();
  const compareTheme=async mode=>{
    await chooseWorkbenchTheme({hit,until,evaluate},mode);
    await awaitPaint(2,'rgb(55, 102, 152)');
    const paint=await evaluate(`(async()=>{
      await document.fonts.ready;
      const page=${q(paper)}, style=getComputedStyle(page);
      const runs=[...page.querySelectorAll('p[data-paragraph] .word-run:not(:empty)')].map(node=>{
        const s=getComputedStyle(node),r=node.getBoundingClientRect();
        return [node.textContent,s.color,s.fontFamily,s.fontSize,s.backgroundColor,s.borderColor,r.width,r.height];
      });
      return {paper:[style.backgroundColor,style.width,style.height],runs};
    })()`);
    assert.ok(paint.runs.length>=7);
    const reply=await host.runtime.dispatch('document.preview',{id:id73,view:'word-agent-ast',selector:{scope:'digest'}});
    const {layout,...digest}=reply.content.word;
    const {revision,dirty,cursor}=await host.runtime.dispatch('document.status',{id:id73});
    assert.deepEqual(readFileSync(join(project,name)),source);
    await shot('docx-73-app-'+mode);
    return {paint,digest,revision,dirty,cursor};
  };
  const light=await compareTheme('light'),dark=await compareTheme('dark');
  assert.deepEqual(dark,light);
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'k088-themes.json'),JSON.stringify({dark,light},null,2));
  const pageColor = () => evaluate(q(paper)+'.style.backgroundColor');
  const originalPaper = await pageColor();
  assert.match(originalPaper,/^rgb\(/u,'the themed paper tint is authored and visible');
  const manualColor=(await rendered(7))[0];
  assert.equal(manualColor,'rgb(43, 105, 56)');
  await changeFonts({major:'Arial',body:'Arial',east:'Hiragino Sans GB',complex:'Geeza Pro'});
  const previousLine=(await rendered(3))[2];
  const before=contents();

  await hit('open native DOCX edit mode','button.document-mode[aria-label="编辑"]');
  await hit('open design theme tools',design);
  await hit('open native Word palette form',command('Theme colors'));
  assert.equal(await evaluate(q(field('颜色方案名称'))+'.value'),'South Reach Base');
  assert.equal(await evaluate(q(field('强调色 1'))+'.value'),'#376698');
  await valueOf(field('颜色方案名称'),'南闸巡检');
  await valueOf(field('强调色 1'),'#b44918');
  await submit();
  await awaitPaint(2,'rgb(180, 73, 24)');
  assert.notEqual((await rendered(6))[0],originalTint,'the explicit tint follows the revised theme color');
  assert.notEqual(await pageColor(),originalPaper,'the theme palette also updates an authored page background');
  const finalPaper = await pageColor();
  assert.equal((await rendered(7))[0],manualColor,'manual direct formatting keeps its authored color');
  await until(() => evaluate('!'+q('.form-popover')),'the palette updates from the revised native snapshot');
  await driver.history('撤销');
  await awaitPaint(2,'rgb(55, 102, 152)');
  assert.equal(await pageColor(),originalPaper);
  assert.equal((await rendered(6))[0],originalTint);
  await driver.history('重做');
  await awaitPaint(2,'rgb(180, 73, 24)');
  assert.equal(await pageColor(),finalPaper);
  await shot('docx-73-native-theme-colors');

  await hit('open native Word typeface scheme form',command('Theme fonts'));
  assert.equal(await evaluate(q(field('字体方案名称'))+'.value'),'South Reach Types');
  await valueOf(field('字体方案名称'),'三语巡检字体');
  await valueOf(field('标题西文字体'),'Georgia');
  await valueOf(field('正文西文字体'),'Courier New');
  await valueOf(field('正文东亚字体'),'Hiragino Mincho ProN');
  await valueOf(field('正文复杂文字字体'),'Arial');
  await submit();
  await until(async () => (await rendered(2))[1].includes('Georgia'),'named theme face switches in the native canvas');
  const result={major:'Georgia',body:'Courier New',east:'Hiragino Mincho ProN',complex:'Arial'};
  await changeFonts(result);
  assert.ok(Math.abs((await rendered(3))[2]-previousLine)>15,'the substituted mono font changes the painted glyph advance');
  await driver.history('撤销');
  await until(async () => (await rendered(2))[1].includes('Arial'),'restore original faces');
  await changeFonts({major:'Arial',body:'Arial',east:'Hiragino Sans GB',complex:'Geeza Pro'});
  await driver.history('重做');
  await until(async () => (await rendered(2))[1].includes('Georgia'),'reapply authored faces');
  await changeFonts(result);
  await saveDocument();

  const after=contents();
  const changed=Object.keys(after).filter(part=>!before[part]||!Buffer.from(before[part]).equals(Buffer.from(after[part])));
  assert.deepEqual(changed,[themePart],'theme editing touches only the native DrawingML theme part');
  assert.equal(formatBlock(after),formatBlock(before));
  assert.match(themeXml(after),/<a:clrScheme name="南闸巡检">[\s\S]*?<a:accent1>\s*<a:srgbClr val="B44918"\/>\s*<\/a:accent1>/u);
  assert.match(themeXml(after),/<a:fontScheme name="三语巡检字体">[\s\S]*?<a:majorFont>\s*<a:latin typeface="Georgia"\/>/u);
  assert.match(themeXml(after),/<a:minorFont>\s*<a:latin typeface="Courier New"\/>\s*<a:ea typeface="Hiragino Mincho ProN"\/>\s*<a:cs typeface="Arial"\/>/u);
  await reopenSavedOffice(name,paper);
  await awaitPaint(2,'rgb(180, 73, 24)');
  await changeFonts(result);
  assert.equal(await pageColor(),finalPaper);
  assert.equal((await rendered(7))[0],manualColor);
  const id=await activeDocument();
  const ast=(await host.runtime.dispatch('document.preview',{id,view:'workbench'})).content.word;
  assert.equal(ast.themePalette.palette.accent1,'B44918');
  assert.equal(ast.themePalette.colorName,'南闸巡检');
  assert.equal(ast.themePalette.fontName,'三语巡检字体');
  assert.deepEqual(ast.blocks.find(block => block.id === 'word:para:00007352').runs[0].fontReferences,
    { asciiTheme: 'majorAscii', hAnsiTheme: 'majorHAnsi' });
  await shot('docx-73-native-theme-reopened');
  if (savedChecklistSamples) copyFileSync(join(project,name),join(savedChecklistSamples,'docx-theme-saved.docx'));
  passed('DOCX-P097', 'DOCX-P137', 'DOCX-P253', 'DOCX-E147', 'DOCX-E148');
  await toggleMax(false);
  await resize(1280,900);
}

export const directFiles=['docx-38-intake-typography-log.docx',name];
export async function direct(c){
  for(const [index,file] of directFiles.entries()){
    if(index)await c.toggleMax(false);
    const tag=index?'mapped-theme':'incomplete-theme';
    const d=await setup(c,file,tag,index?bytes=>{
      const copy=mappedThemeCopy(bytes);
      writeFileSync(join(c.savedChecklistSamples,tag+'-input.docx'),copy);
      return copy;
    }:undefined);
    const target=d.original.blocks[index];
    const selector=paper+' p[data-paragraph="'+target.id+'"]';
    const initial=target.runs[0].color;
    const check=async(stage,edited)=>{
      const word=await d.word();
      const ink=word.blocks[index].runs[0];
      assert.equal(ink.color,edited?'#0070C0':initial);
      assert.equal(ink.themeColor,index&&!edited?'accent1':undefined);
      const rgb=edited?'rgb(0, 112, 192)':index?'rgb(192, 80, 77)':undefined;
      const state=await c.until(()=>c.evaluate('('+function(selector,rgb){
        const n=document.querySelector(selector+' .word-run:not(:empty)');
        if(!n||rgb&&getComputedStyle(n).color!==rgb)return;
        const shapes=[...document.querySelectorAll('.document-body [data-word-native-shape] svg.word-native-shape-outline path')];
        return {color:getComputedStyle(n).color,font:getComputedStyle(n).fontFamily,text:n.textContent,
          shapes:shapes.map(node=>[getComputedStyle(node).stroke,getComputedStyle(node).fill])};
      }+')('+JSON.stringify(selector)+','+JSON.stringify(rgb??null)+')'),tag+' '+stage);
      assert.equal(state.text,target.text);
      if(index){
        assert.equal(word.blocks[0].runs[0].color,'#C0504D');
        assert.equal(word.blocks[5].runs[0].color,'#DFA7A6');
        assert.deepEqual(state.shapes,[['rgb(192, 80, 77)','rgb(55, 102, 152)'],['rgb(82, 18, 32)','rgb(152, 67, 43)']]);
      }
      await d.step(stage,{state,color:ink.color,reference:ink.themeColor});
      return state;
    };
    const first=await check('before',false);
    await c.shot(tag+'-before');
    await d.clickGlyph(selector,1);
    await d.select(selector,selector,0,target.text.length);
    const arrow='.document-ribbon:not([hidden]) button[aria-label="字体颜色选项"]:enabled';
    await d.observe(arrow);await c.mouseClick(arrow);
    const blue='.word-font-palette button[aria-label="#0070C0"]';
    await d.observe(blue);await c.mouseClick(blue);
    await d.count(1);
    const changed=await check('changed',true);
    assert.deepEqual(changed,{...first,color:'rgb(0, 112, 192)'});
    await d.back('撤销',0);assert.deepEqual(await check('undo',false),first);
    await d.back('重做',1);assert.deepEqual(await check('redo',true),changed);
    const saved=await d.save(/^word\/document\.xml$/u);
    assert.deepEqual(saved['word/theme/theme1.xml'],d.before['word/theme/theme1.xml']);
    assert.deepEqual(await check('cold',true),changed);
  }
  c.passed('DR-03');
}
