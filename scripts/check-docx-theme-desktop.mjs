import assert from 'node:assert/strict';
import { chooseWorkbenchTheme } from './check-docx-visual-desktop.mjs';
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const name='docx-73-south-reach-theme-schemes.docx';
export const themeFixtures=[name];
const paper='.document-body .office-page[data-document-page="1"]';
const run = item => paper+' p[data-paragraph="word:para:0000735'+item+'"] .word-run:not(:empty)';
const design='.document-ribbon:not([hidden]) [role=tab][aria-label="设计"]';
const command = name => '.document-ribbon button[data-office-command-id='+JSON.stringify(name)+']:not(:disabled)';
const field = label => '.form-popover [aria-label='+JSON.stringify(label)+']';
const q = selector => 'document.querySelector('+JSON.stringify(selector)+')';

export async function checkDocxTheme({ openOffice,activeDocument,reopenSavedOffice,saveDocument,evaluate,until,shot,hit,
  passed,valueOf,toggleMax,resize,project,savedChecklistSamples,host }) {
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
