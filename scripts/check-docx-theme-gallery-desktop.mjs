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
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';
import {layoutRibbonScenario} from './check-docx-ribbon-breaks-desktop.mjs';
import {chooseWorkbenchTheme} from './check-docx-visual-desktop.mjs';
import {themedCopy} from './docx-theme-preset-input.mjs';

export const theme=['docx-73-south-reach-theme-schemes.docx'];
const clean=o=>JSON.parse(JSON.stringify(o));
const read=(c,fn,...args)=>c.evaluate('('+fn+')('+args.map(a=>JSON.stringify(a)).join(',')+')');
const sha=value=>createHash('sha256').update(value).digest('hex');
const project=w=>clean({sections:w.sections.map(s=>s.pageLayout),palette:w.themePalette,fonts:w.themeFonts,blocks:w.blocks.map(b=>[
  b.type,b.text,b.drawingId,b.outerShadow,b.strokeWidth,b.fill,b.runs?.map(r=>[r.text,r.color,r.eastAsiaFont,r.asciiFont])])});
async function scene(c,key){
  let source;
  const d=await layoutRibbonScenario(c,key,theme[0],project,path=>{
    source=themedCopy(readFileSync(path));writeFileSync(path,source);
    writeFileSync(join(c.savedChecklistSamples,key+'-input.docx'),source);
  });
  const view=async tag=>{
    const state=await read(c,ids=>{
      const main=document.querySelector('.document-pane .document-body');
      const selected=ids.map(id=>main.querySelector('p[data-paragraph="'+id+'"] .word-run:not(:empty)'));
      const runs=selected.map(el=>{const s=getComputedStyle(el);return {font:s.fontFamily,color:s.color,text:el.textContent}});
      const shapes=['88','89'].map(id=>{
        const frame=main.querySelector('[data-word-native-shape="'+id+'"]'),svg=frame.querySelector('svg.word-native-shape-outline');
        const shape=svg.querySelector('path'),styles=getComputedStyle(shape),r=frame.getBoundingClientRect();
        const page=frame.closest('.office-page'),p=page.getBoundingClientRect();
        return {id,stroke:styles.stroke,fill:styles.fill,width:styles.strokeWidth,shadow:getComputedStyle(svg).filter,
          position:[page.dataset.documentPage,r.x-p.x,r.y-p.y,r.width,r.height]};
      });
      return {runs,shapes,preview:main.closest('.document-pane').dataset.wordThemePreview??null};
    },[1,2,5,6,7,8].map(i=>d.original.blocks[i].id));
    d.note(tag+'-view',state);
    return state;
  };
  const save=async(tag,more=false)=>{
    const before=await view(tag);await d.cold(tag,more);
    assert.deepEqual(await view(tag+'-cold'),before);
    const bytes=readFileSync(join(c.project,theme[0])),file=key+'-'+tag+'.docx';
    writeFileSync(join(c.savedChecklistSamples,file),bytes);
    const original=unzipSync(source),current=unzipSync(bytes);
    assert.deepEqual(Object.keys(original).sort(),Object.keys(current).sort());
    const changed=Object.keys(original).filter(name=>sha(original[name])!==sha(current[name]));
    assert.deepEqual(changed,['word/theme/theme1.xml']);
    d.note(tag+'-file',{file,hash:sha(bytes),changed,input:sha(source)});
  };
  const apply=async(tag,title,name)=>{
    await d.choose(1,3);
    return d.edit(tag,()=>d.action('layout',title,name,tag));
  };
  return {...d,view,save,apply};
}
export async function preset(c){
  const d=await scene(c,'theme-preset');
  await d.choose(1,3);const before=await d.view('baseline'),initial=await d.status();
  await d.open('layout','文档主题','preview');
  await read(c,()=>document.querySelector('.menu[role=menu] button[aria-label="山林"]').focus());await d.idle();
  const sample=await d.view('hover');
  assert.ok(sample.preview);assert.notEqual(sample.runs[0].font,before.runs[0].font);
  assert.equal(sample.runs[0].color,'rgb(38, 104, 71)');assert.notEqual(sample.shapes[0].shadow,before.shapes[0].shadow);
  assert.deepEqual(sample.runs[3],before.runs[3]);await c.shot('theme-gallery-preview');
  await d.press('Escape','Escape',27);await d.idle();assert.deepEqual(await d.view('cancel'),before);
  assert.deepEqual(project(await d.word()),project(d.original));assert.equal((await d.status()).cursor,initial.cursor);
  const {after}=await d.apply('forest','文档主题','山林');
  const actual=await d.view('applied');assert.equal(actual.preview,null);
  assert.equal(after.themePalette.colorName,'Forest');assert.equal(after.themePalette.formats.name,'Raised');
  assert.match(actual.runs[0].font,/Georgia/u);assert.equal(actual.runs[0].color,'rgb(38, 104, 71)');
  assert.notEqual(actual.shapes[0].shadow,before.shapes[0].shadow);assert.equal(actual.shapes[0].stroke,'rgb(38, 104, 71)');
  assert.deepEqual(actual.runs[3],before.runs[3]);await d.save('L058');d.finish('L058');
}
export async function palettes(c){
  const d=await scene(c,'theme-colors');
  const before=await d.view('baseline');
  const {after}=await d.apply('blue','主题配色','墨蓝');
  const actual=await d.view('palette');
  assert.equal(after.themePalette.colorName,'Ink blue');
  assert.equal(actual.runs[0].color,'rgb(40, 66, 124)');assert.notEqual(actual.runs[2].color,before.runs[2].color);
  assert.deepEqual(actual.runs[3],before.runs[3]);assert.equal(actual.shapes[0].stroke,actual.runs[0].color);
  assert.deepEqual(actual.shapes[1],before.shapes[1]);assert.deepEqual(after.themeFonts,d.original.themeFonts);
  const active=await c.evaluate('document.documentElement.dataset.theme'),depth=(await d.status()).cursor;
  for(const mode of [active==='light'?'dark':'light',active]){
    await chooseWorkbenchTheme(c,mode);await d.idle();assert.equal((await d.status()).cursor,depth);
    assert.deepEqual(await d.view(mode),actual);await c.shot('theme-palette-'+mode);
  }
  await d.save('L059');d.finish('L059');
}
export async function fonts(c){
  const d=await scene(c,'theme-fonts'),before=await d.view('baseline');
  const {after}=await d.apply('harbor','主题字体方案','海港');
  assert.equal(after.themePalette.fontName,'Harbor');assert.deepEqual(after.themePalette.palette,d.original.themePalette.palette);
  const current=await d.view('font-change');
  assert.match(current.runs[0].font,/Cambria/u);assert.match(current.runs[1].font,/Calibri/u);
  assert.deepEqual(current.runs[3],before.runs[3]);
  for(const i of [4,5]){
    assert.equal(after.blocks[i+3].runs[0].eastAsiaFont,'宋体');
    assert.notEqual(current.runs[i].font,before.runs[i].font);
  }
  await d.save('L060');d.finish('L060');
}
export async function effects(c){
  const d=await scene(c,'theme-effects'),before=await d.view('baseline');
  for(const [title,scheme,width] of [['简洁','Minimal',6350],['柔和','Soft',12700],['立体','Raised',19050]]){
    const {after}=await d.apply(scheme,'主题效果',title);
    const actual=await d.view(scheme);
    assert.equal(after.themePalette.formats.name,scheme);
    assert.deepEqual(actual.runs,before.runs);assert.deepEqual(actual.shapes[0].position,before.shapes[0].position);
    assert.equal(parseFloat(actual.shapes[0].width),width);
    assert.notEqual(actual.shapes[0].shadow,before.shapes[0].shadow);
    assert.equal(actual.shapes[0].shadow==='none',scheme==='Minimal');
    assert.deepEqual(actual.shapes[1],before.shapes[1]);
    await d.save('L061-'+scheme,scheme!=='Raised');
  }
  d.finish('L061');
}
