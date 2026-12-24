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
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const name='docx-77-south-reach-header-watermarks.docx';
export const watermarkFixtures=[name];
const paper = page => '.document-body .office-page[data-document-page="'+page+'"]';
const center = page => paper(page)+' [data-paragraph="word:para:0000770'+(page===1 ? 2 : 4)+'"]';
const watermark=page => paper(page)+' [data-word-watermark]';
const header=page => paper(page)+' .word-page-story:is(header)';
const design = '.document-ribbon:not([hidden]) [role=tab][aria-label="设计"]';
const action = name => '.document-ribbon button[data-office-command-id='+JSON.stringify(name)+']:not(:disabled)';
const field = label => '.form-popover [aria-label='+JSON.stringify(label)+']';
const q=selector=>'document.querySelector('+JSON.stringify(selector)+')';
const markText='REVIEW COPY';
const headerText='South Reach maintenance header';

export async function checkDocxWatermark({openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,shot,
  passed,hit,click,valueOf,toggleMax,resize,project,savedChecklistSamples,host}) {
  const waitMark = (page, kind, label='') => until(() => evaluate(
     'Boolean('+q(watermark(page))+'?.dataset.wordWatermark==='+JSON.stringify(kind)
     +(label ? '&&'+q(watermark(page))+'.textContent==='+JSON.stringify(label) : '')+')'),
     kind+' watermark is visible on native paper '+page);
  const story = page => evaluate(q(header(page))+'?.textContent.trim()');
  const enterDesign = async () => {
    await hit('open native Word edit mode','button.document-mode[aria-label="编辑"]');
    await hit('activate the Word Design tab',design);
  };
  async function assertStack(page) {
    const result=await evaluate('(() => {const w='+q(watermark(page))+';const p='+q(center(page))+';const root=w.closest(".office-page");'+
      'const words=p.querySelector(".word-run").getBoundingClientRect();const frame=w.getBoundingClientRect();const paper=root.getBoundingClientRect();'+
      'const css=getComputedStyle(w);const box=getComputedStyle(root);'+
      'return {plane:css.zIndex, events:css.pointerEvents, isolation:box.isolation, opacity:Number(css.opacity),'+
      'overlap:frame.left < words.right && frame.right > words.left && frame.top < words.bottom && frame.bottom > words.top,'+
      'centered:Math.abs((frame.left+frame.right-paper.left-paper.right)/2)<2};})()');
    assert.deepEqual([result.plane,result.events,result.isolation,result.overlap,result.centered],['-1','none','isolate',true,true]);
    return result.opacity;
  }
  const saved = () => unzipSync(readFileSync(join(project,name)));
  const nativeHeaders = none => Object.keys(none).filter(path=>/^word\/header\d+\.xml$/u.test(path))
    .map(path=>Buffer.from(none[path]).toString());
  const currentWord = async () => (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'})).content.word;
  const copy = file => { if (savedChecklistSamples) copyFileSync(join(project,name),join(savedChecklistSamples,file)); };

  await resize(1560,960);
  await openOffice(name,paper(1));
  await waitMark(1,'text','LEGACY REVIEW');
  await waitMark(2,'text','LEGACY REVIEW');
  assert.equal(await story(1),headerText);
  assert.ok(Math.abs(await assertStack(1)-.33)<.01,'the source opacity is used under the first section text');
  await shot('docx-77-imported-vml-watermark-layer');
  const readOriginal = await currentWord();
  assert.equal(readOriginal.sections[1].headers[0].inherited,true);

  await enterDesign();
  await hit('open text watermark design',action('Text watermark'));
  await valueOf(field('水印文字'),markText);
  await valueOf(field('水印颜色'),'#265083');
  await valueOf(field('不透明度（%）'),'34');
  await valueOf(field('旋转角度（°）'),'-28');
  await evaluate(q('.form-popover form')+'.requestSubmit()');
  await waitMark(1,'text',markText);
  await waitMark(2,'text',markText);
  assert.ok(Math.abs(await assertStack(1)-.34)<.01);
  await saveDocument();

  const textArchive=saved();
  const textHeader=nativeHeaders(textArchive)[0];
  assert.match(textHeader,/<wp:anchor[^>]+behindDoc="1"/u);
  assert.match(textHeader,/<wp:docPr[^>]+name="MokrewWatermarkText"/u);
  assert.match(textHeader,/<w:t[^>]*>REVIEW COPY<\/w:t>/u);
  assert.match(textHeader,/<w14:alpha w14:val="34000"/u);
  assert.ok(!textHeader.includes('PowerPlusWaterMarkObject077'));
  await reopenSavedOffice(name,paper(1));
  await waitMark(1,'text',markText);
  await waitMark(2,'text',markText);
  assert.equal(await story(1),headerText);
  copy('docx-watermark-text-saved.docx');
  passed('DOCX-R054','DOCX-E143');

  await enterDesign();
  await hit('open picture watermark scope',action('Picture watermark'));
  await hit('apply an image to the entire document','[role=menuitem][aria-label="整个文档"]');
  const picker='.path-picker[open]';
  const address=picker+' .path-picker-toolbar input';
  const folder=join(project,'files');
  const picture=join(folder,'monalisa-500x500.png');
  await until(()=>evaluate('Boolean('+q(address)+')'),'picture watermark opens the native workbench file picker');
  await evaluate('(() => {const a='+q(address)+';a.value='+JSON.stringify(folder)+';a.form.requestSubmit()})()');
  await hit('select the fixture image',picker+' .path-picker-row[data-path='+JSON.stringify(picture)+']');
  await hit('attach the selected file from the workspace',picker+' .path-picker-accept');
  await waitMark(1,'picture');
  await waitMark(2,'picture');
  await until(()=>evaluate(q(watermark(1)+' img')+'?.naturalWidth===500'),'the actual local watermark picture is decoded');
  await saveDocument();
  const pictureArchive=saved();
  const pictureHeader=nativeHeaders(pictureArchive)[0];
  assert.match(pictureHeader,/<wp:docPr[^>]+name="MokrewWatermarkPicture"/u);
  assert.match(pictureHeader,/<a:alphaModFix amt="28000"\/>/u);
  const pictureBytes = readFileSync(picture);
  const mediaPart = Object.keys(pictureArchive).find(path => path.startsWith('word/media/')
    && Buffer.from(pictureArchive[path]).equals(pictureBytes));
  assert.ok(mediaPart, 'the isolated picture is stored as an unmodified native embedded part');
  const imageReference = 'Target="' + mediaPart.slice('word/'.length) + '"';
  const hasImageReference = archive => Object.entries(archive).some(([path, value]) =>
    /^word\/_rels\/header\d+\.xml\.rels$/u.test(path) && Buffer.from(value).toString().includes(imageReference));
  assert.equal(hasImageReference(pictureArchive), true);
  await reopenSavedOffice(name,paper(1));
  await waitMark(1,'picture');
  await waitMark(2,'picture');
  await until(()=>evaluate(q(watermark(1)+' img')+'?.naturalWidth===500'),'the picture watermark loads from the reopened native header');
  copy('docx-watermark-picture-saved.docx');
  passed('DOCX-E144');

  await enterDesign();
  await evaluate(q(center(1))+'.scrollIntoView({block:"center"});'+q(center(1))+'.focus({preventScroll:true})');
  await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
  await hit('remove only the first selected section watermark',action('Remove section watermark'));
  await until(()=>evaluate('!'+q(watermark(1))+'&&Boolean('+q(watermark(2))+')'),
    'removing the original header mark leaves the inheriting section watermarked');
  assert.equal(await story(1),headerText);
  assert.equal(await story(2),headerText);
  await hit('check watermarks in output','.document-ribbon:not([hidden]) button[aria-label="导出 PDF"]');
  await until(()=>evaluate('document.querySelectorAll(".word-print-sheets .word-print-paper").length>=2'),'print both sections');
  const preview=await evaluate('Array.from(document.querySelectorAll(".word-print-sheets .word-print-paper"),paper=>({header:paper.querySelector("header")?.textContent,watermarks:paper.querySelectorAll("[data-word-watermark]").length,pages:[...paper.querySelectorAll("[data-word-page-field]")].map(el=>el.textContent)}))');
  assert.deepEqual(preview.slice(0,2).map(p=>p.watermarks),[0,1]);
  assert.ok(preview.slice(0,2).every(p=>p.header?.includes(headerText)));
  await shot('section-watermark-output');
  await evaluate('document.querySelector("dialog.word-print-preview[open]").close()');
  await saveDocument();

  const finalArchive=saved();
  const remaining=nativeHeaders(finalArchive);
  assert.ok(remaining.some(value=>value.includes(headerText) && !value.includes('MokrewWatermark')));
  assert.ok(remaining.some(value=>value.includes(headerText) && value.includes('MokrewWatermarkPicture')));
  assert.equal(remaining.filter(value=>value.includes('MokrewWatermarkPicture')).length,1);
  await reopenSavedOffice(name,paper(1));
  await waitMark(2,'picture');
  assert.equal(await evaluate('Boolean('+q(watermark(1))+')'),false);
  const readFinal=await currentWord();
  assert.ok(!readFinal.sections[0].headers[0].watermarks?.length);
  assert.equal(readFinal.sections[1].headers[0].watermarks[0].kind,'picture');
  assert.equal(readFinal.sections[1].headers[0].inherited,false);
  assert.equal(await story(1),headerText);
  assert.equal(await story(2),headerText);
  await evaluate(q(center(2))+'.scrollIntoView({block:"center"})');
  await shot('docx-77-section-watermark-isolated-reopen');
  copy('docx-watermark-final-saved.docx');
  passed('DOCX-E145');
  passed('DOCX-K-197');

  await enterDesign();
  await evaluate(`(()=>{
    const p=${q(center(2))};
    p.scrollIntoView({block:'center'});
    p.closest('.document-body').focus({preventScroll:true});
    getSelection().collapse(p,0);
    p.dispatchEvent(new PointerEvent('pointerup',{bubbles:true,button:0}));
  })()`);
  await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
  await hit('remove the final section watermark',action('Remove section watermark'));
  const noPictures = () => evaluate('!'+q(watermark(1))+'&&!'+q(watermark(2)));
  await until(noPictures, 'removing the last owner removes both visible watermarks');
  await saveDocument();
  const withoutImage = saved();
  assert.equal(withoutImage[mediaPart], undefined);
  assert.equal(hasImageReference(withoutImage), false);
  await reopenSavedOffice(name,paper(2));
  await until(noPictures, 'reopening the saved document keeps both headers clear of watermarks');
  assert.equal(await story(1),headerText);
  assert.equal(await story(2),headerText);
  copy('docx-watermark-without-assets-saved.docx');
  passed('DOCX-C015');
  await toggleMax(false);
  await resize(1280,900);
}
