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
import { copyFileSync } from 'node:fs';
import { join } from 'node:path';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';

export const t053Fixtures = [
  'docx-04-multilingual-formatting.docx', 'docx-16-character-formatting.docx',
  'docx-01-operations-handbook.docx', 'docx-14-embedded-font-and-paragraph-flow.docx',
];
const ribbon = '.document-ribbon:not([hidden])';
const action = label => ribbon + ' button[aria-label=' + JSON.stringify(label) + ']';
const dialog = 'dialog.word-settings[open]';
const field = key => dialog+' [name="'+key+'"]';
const line = id => '.document-body .office-page p[data-paragraph="'+id+'"]';

const fontKeys = ['fontSize','complexScriptFontSize','asciiFont','highAnsiFont','eastAsiaFont','complexScriptFont',
  'language','eastAsiaLanguage','bidiLanguage','underlineStyle','href'];
const charactersOf = block => block.runs.flatMap(r=>Array.from(r.text,c=>({
  c,bold:!!r.bold,italic:!!r.italic,complexBold:!!r.complexBold,complexItalic:!!r.complexItalic,
  color:r.color?.toLowerCase(),...Object.fromEntries(fontKeys.map(key=>[key,r[key]])),
})));
const rows = w => w.blocks.slice(2,6).map(charactersOf);
const same = (w,expected) => JSON.stringify(rows(w))===JSON.stringify(expected);

async function platformFonts(call,selector) {
  await call('DOM.enable',{});
  await call('CSS.enable',{});
  const {root}=await call('DOM.getDocument',{});
  const {nodeIds}=await call('DOM.querySelectorAll',{nodeId:root.nodeId,selector});
  const result=[];
  for (const nodeId of nodeIds) result.push(...(await call('CSS.getPlatformFontsForNode',{nodeId})).fonts);
  return result.filter(f=>f.glyphCount>0);
}

export async function checkDocxT053(context) {
  const {call,resize,mouseClick,evaluate,shot,until,ui,saveDocument,reopenSavedOffice,passed,toggleMax} = context;
  const {scenario,observe,word,clickGlyph,typing,press,record,roundtrip,select,fill,submit,status} = localDocxDriver(context);
  const [mixed,characters,handbook,embedded] = t053Fixtures;
  await resize(1760,980);
  const openFile = async name => {
    await toggleMax(false);
    await scenario(name);
    await mouseClick(ribbon+' [data-office-tab=home]');
    return word();
  };
  const value = key => evaluate(ui(field(key))+'.value');
  const sample = dialog+' .word-font-sample';
  const readSample = () => evaluate(`(()=>{
    const p=${ui(sample)};
    return {text:p.textContent,hint:p.nextElementSibling.textContent,fonts:[...p.querySelectorAll('[data-word-font-role]')].map(el=>({
      text:el.textContent,role:el.dataset.wordFontRole,name:el.dataset.wordDeclaredFont,
      css:getComputedStyle(el).fontFamily,bold:getComputedStyle(el).fontWeight,italic:getComputedStyle(el).fontStyle,
      size:getComputedStyle(el).fontSize,color:getComputedStyle(el).color,
    }))};
  })()`);
  const openDialog = async () => {
    await observe(action('字体设置')+':enabled');
    await mouseClick(action('字体设置'));
    await observe(sample);
    assert.equal(await evaluate(ui(dialog)+'.scrollWidth>'+ui(dialog)+'.clientWidth'),false);
    assert.equal(await evaluate(ui(field('eastAsiaFont'))+'.getBoundingClientRect().right < '+ui(field('face'))+'.getBoundingClientRect().left && '+
      ui(field('face'))+'.getBoundingClientRect().right < '+ui(field('fontSize'))+'.getBoundingClientRect().left'),true);
  };
  const choose = async (w,index,from=0,to=w.blocks[index].text.length,last=index) => {
    const a=line(w.blocks[index].id), b=line(w.blocks[last].id);
    await clickGlyph(a,from);
    const chosen=await select(a,b,from,to,true);
    if (index===last) assert.equal(chosen,w.blocks[index].text.slice(from,to));
    else assert.ok(chosen.includes(w.blocks[index].text.slice(from)) && chosen.includes(w.blocks[last].text.slice(0,to)));
    await openDialog();
  };
  const confirm = async (before,after,label) => {
    await shot('docx-'+label);
    await submit();
    assert.deepEqual(rows(await word()),after,label);
    await roundtrip(w=>same(w,before),w=>same(w,after));
    assert.deepEqual(rows(await word()),after);
  };
  const reopen = async (name,expected,label) => {
    await saveDocument();
    await reopenSavedOffice(name,line('word:para:E0000004'));
    assert.deepEqual(rows(await word()),expected,label+' save, close and reopen');
    await shot('docx-'+label+'-reopened');
    record('docx-'+label,name,{expected});
  };
  // A colour-only change spans a heading, several styles, Latin, East Asian and RTL text.
  const first=await openFile(mixed);
  const source=rows(first);
  await choose(first,2,0,first.blocks[5].text.length,5);
  for (const key of ['face','fontSize','asciiFont','complexFace','complexScriptFontSize']) assert.equal(await value(key),'',key);
  const initialPreview=await readSample();
  assert.ok(initialPreview.fonts.some(f=>f.bold==='700') && initialPreview.fonts.some(f=>f.bold==='400'));
  assert.ok(initialPreview.fonts.some(f=>f.italic==='italic'));
  await fill('color','#2060c0');
  assert.ok((await readSample()).fonts.every(f=>f.color==='rgb(32, 96, 192)'));
  const colored=source.map(row=>row.map(c=>({...c,color:'#2060c0'})));
  await confirm(source,colored,'t054-mixed-colour');
  await reopen(mixed,colored,'t054-mixed');
  if (context.savedChecklistSamples) copyFileSync(join(context.project,mixed),join(context.savedChecklistSamples,'docx-t054-colour-only.docx'));
  passed('DOCX-T-054');

  await mouseClick('button.document-mode[aria-label="编辑"]');
  await observe(ribbon);
  await mouseClick(ribbon+' [data-office-tab=home]');
  const opened=await word();
  await choose(opened,2,0,opened.blocks[3].text.length,3);
  assert.equal(await value('complexFace'),'');
  assert.equal(await value('complexScriptFontSize'),'');
  await fill('face','italic');
  await fill('fontSize','15');
  const shared=colored.map((row,i)=>i<2?row.map(c=>({...c,bold:false,italic:true,fontSize:15})):row);
  await confirm(colored,shared,'t053-common-preserves-complex');

  await choose(opened,4,0,2);
  await fill('eastAsiaFont','PingFang SC');
  const east=structuredClone(shared);
  for (const c of east[2].slice(0,2)) c.eastAsiaFont='PingFang SC';
  assert.equal((await readSample()).fonts[0].name,'PingFang SC');
  await confirm(shared,east,'t053-east-asian');

  await choose(opened,5);
  await fill('complexScriptFont','Times New Roman');
  await fill('complexFace','both');
  await fill('complexScriptFontSize','16');
  const complex=structuredClone(east);
  for (const c of complex[3]) Object.assign(c,{complexScriptFont:'Times New Roman',complexBold:true,complexItalic:true,complexScriptFontSize:16});
  assert.ok((await readSample()).fonts.some(f=>f.role==='complex'&&f.name==='Times New Roman'&&f.bold==='700'&&f.italic==='italic'));
  await confirm(east,complex,'t053-complex');
  await reopen(mixed,complex,'t053-multilingual');
  const latin=await openFile(characters);
  const original=rows(latin);
  const index=latin.blocks[4].text.indexOf('gauge');
  await choose(latin,4,index,index+5);
  assert.equal((await readSample()).text,'gauge');
  assert.equal(await value('face'),'italic');
  assert.equal(await value('fontSize'),'13');
  await fill('asciiFont','Georgia');
  await fill('face','bold');
  await fill('fontSize','18');
  const styled=structuredClone(original);
  for (const c of styled[2].slice(index,index+5)) Object.assign(c,{asciiFont:'Georgia',highAnsiFont:'Georgia',bold:true,italic:false,fontSize:18});
  await confirm(original,styled,'t053-latin-selection');

  await choose(latin,2,0,0);
  const cursor=(await status()).cursor;
  await fill('asciiFont','Verdana');
  await fill('fontSize','14');
  await fill('face','both');
  await shot('docx-t053-insertion');
  await mouseClick(dialog+' button[type=submit]');
  await until(()=>evaluate('!'+ui(dialog)),'Pending typing format');
  assert.equal((await status()).cursor,cursor);
  assert.deepEqual(rows(await word()),styled);
  await typing('X');
  await until(async()=>(await word()).blocks[2].text==='X'+latin.blocks[2].text,'Type into original caret');
  const typed=structuredClone(styled);
  typed[0].unshift({...styled[0][0],c:'X',asciiFont:'Verdana',highAnsiFont:'Verdana',fontSize:14,bold:true,italic:true});
  assert.deepEqual(rows(await word()),typed);
  await roundtrip(w=>same(w,styled),w=>same(w,typed));
  await reopen(characters,typed,'t053-latin');
  passed('DOCX-T-053');
  for (const [name,id,idx,role,key,face,probe] of [
    [handbook,'01',4,'eastAsia','eastAsiaFont','Arial Unicode MS','Mokrew Missing East Face 057'],
    [embedded,'14',6,'ascii','asciiFont','Echo Ink Fixture Metric','Mokrew Missing Latin Face 057'],
  ]) {
    const w=await openFile(name), baseline=await status();
    const count=id==='01'?10:w.blocks[idx].text.length;
    await choose(w,idx,0,count);
    const prior=await readSample();
    assert.equal(prior.text,w.blocks[idx].text.slice(0,count).trim());
    assert.equal(await value(key),face);
    assert.ok(prior.fonts.some(font=>font.role===role && font.name===face));
    const css=sample+' [data-word-font-role="'+role+'"]';
    await evaluate('document.fonts.ready.then(()=>true)');
    const actual=await platformFonts(call,css);
    assert.ok(actual.length);
    if (id==='14') {
      assert.ok(actual.some(f=>f.isCustomFont),JSON.stringify(actual));
      assert.ok(!prior.hint.includes(face));
      assert.ok(prior.fonts.some(f=>f.italic==='italic' && f.bold==='700'));
    }
    await shot('docx-t057-original-'+id);
    await fill(key,probe);
    const changed=await readSample();
    assert.equal(changed.text,prior.text);
    assert.ok(changed.hint.includes('尚未安装此字体，打印时将采用最相近的有效字体。') && changed.hint.includes(probe+' → '),changed.hint);
    assert.ok(changed.fonts.some(font=>font.role===role && font.name===probe));
    const substitute=await platformFonts(call,css);
    assert.ok(substitute.length && substitute.every(f=>!f.isCustomFont && f.familyName!==probe));
    assert.equal(await evaluate(ui(dialog+' button[type=submit]')+'.disabled'),false);
    await shot('docx-t057-unavailable-'+id);
    await press('Escape','Escape',27);
    await until(()=>evaluate('!'+ui(dialog)+' && getSelection().direction==="backward"'),'Return to original selection');
    assert.equal(await evaluate('getSelection().toString()'),w.blocks[idx].text.slice(0,count));
    assert.equal((await status()).cursor,baseline.cursor);
    assert.equal((await status()).dirty,false);
    assert.deepEqual((await word()).blocks,w.blocks);
    record('docx-t057-'+id,name,{prior,changed,actual,substitute});
  }
  passed('DOCX-T-057');
}
