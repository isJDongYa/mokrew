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
import { localDocxDriver } from './check-docx-visual-desktop.mjs';

export const layoutAlignmentFixtures = ['docx-02-mixed-sections.docx','docx-69-tidal-intake-headers.docx'];

export async function checkDocxLayoutAlignment(context) {
  const {passed, resize, shot, mouseClick, mousePoint, saveDocument, reopenSavedOffice, until, evaluate, call}=context;
  const {scenario, word, clickGlyph, record, observe, command, roundtrip, modal, fill, submit, press, status}=localDocxDriver(context);
  const paper='.document-body .office-page';
  const ribbon='.document-ribbon:not([hidden])';
  const action=title=>ribbon+' button[aria-label="'+title+'"]';
  const item=title=>'[role=menuitem][aria-label="'+title+'"]';
  const query=selector=>'document.querySelector('+JSON.stringify(selector)+')';
  const body=block=>paper+' p[data-paragraph="'+block.id+'"]';
  const tab=title=>mouseClick(modal+' [role=tab][aria-label="'+title+'"]');
  const [mixed,headers]=layoutAlignmentFixtures;
  await resize(1960,1002);
  await scenario(mixed);
  const original=await word();
  const originalLayout=original.sections.map(s=>s.pageLayout);
  const middle=original.sections[1];
  const first=body(original.blocks[0]);
  const second=body(original.blocks[middle.startBlockIndex]);
  const third=body(original.blocks[original.sections[2].startBlockIndex]);
  const texts=w=>w.blocks.map(b=>b.text??b.type);
  const middleRemoved=texts(original).filter((_,i)=>i<middle.startBlockIndex || i>=middle.endBlockIndex);
  const removed=w=>w.sections.length===2 && JSON.stringify(texts(w))===JSON.stringify(middleRemoved);
  const setup=w=>w.sections[0].pageLayout.verticalAlignment==='center' && w.sections[0].differentFirstPage &&
    w.evenAndOddHeaders && w.sections[1].differentFirstPage===middle.differentFirstPage;
  await clickGlyph(first,2);
  await mouseClick(ribbon+' [data-office-tab=layout]');
  await observe(action('删除本节')+':disabled');
  await mouseClick(action('纸张大小'));
  await mouseClick(item('其他纸张大小'));
  await observe(modal+' [role=tab][aria-label="纸张"][aria-selected=true]');
  await fill('pageWidth',20);
  await fill('paperSize','21/29.7');
  await tab('页边距');
  await fill('orientation','landscape');
  await fill('binding','mirror');
  assert.deepEqual(await evaluate('[...document.querySelectorAll("dialog.word-settings [name=pageWidth],dialog.word-settings [name=pageHeight]")].map(e=>e.valueAsNumber)'),[29.7,21]);
  await observe(modal+' input[name=left][aria-label^="内侧"]');
  await shot('docx-t166-167-mirror-orientation');
  const cursor=(await status()).cursor;
  await press('Escape','Escape',27);
  await until(()=>evaluate('!'+query(modal)),'cancel page setup');
  assert.equal((await status()).cursor,cursor);
  assert.deepEqual((await word()).sections.map(s=>s.pageLayout),originalLayout);
  await command('页面设置');
  await tab('版式');
  await fill('firstPage',true);
  await fill('oddEven',true);
  await fill('verticalAlignment','center');
  await shot('docx-t168-setup');
  await submit();
  await until(async()=>setup(await word()),'first section layout and document-wide even/odd variant');
  await roundtrip(w=>!w.sections[0].differentFirstPage && !w.evenAndOddHeaders,setup);
  await until(()=>evaluate(query(paper+'[data-word-section="word:section:0"]')+'?.style.paddingBlockStart.length>0'),'vertical center on the physical page');
  await shot('docx-t168-center');
  await clickGlyph(second,2);
  await command('删除本节');
  const confirm=item('删除第 2 节及其正文');
  await observe(confirm);
  await shot('docx-t190-confirm-middle');
  await mouseClick(item('取消'));
  assert.deepEqual(texts(await word()),texts(original));
  await clickGlyph(second,2);
  await command('删除本节');
  await mouseClick(confirm);
  await until(async()=>removed(await word()),'only section 2 removed');
  await roundtrip(w=>setup(w) && JSON.stringify(texts(w))===JSON.stringify(texts(original)),removed);
  await saveDocument();
  await reopenSavedOffice(mixed,third);
  const reopened=await word();
  assert.ok(removed(reopened));
  assert.ok(reopened.sections[0].differentFirstPage && reopened.evenAndOddHeaders);
  assert.equal(reopened.sections[0].pageLayout.verticalAlignment,'center');
  assert.deepEqual(reopened.sections[1].pageLayout,originalLayout[2]);
  await shot('docx-t190-reopen');
  record('docx-layout-section',mixed,{before:original.sections.map(s=>s.startBlockIndex),after:reopened.sections.map(s=>s.startBlockIndex),first:reopened.sections[0].pageLayout});
  passed('DOCX-T166-167-draft','DOCX-T168-vertical-first-even','DOCX-T190-delete-section');

  await context.toggleMax(false);
  await scenario(headers);
  const initial=await word();
  const openNumber=async selector=>{
    await observe(selector);
    await evaluate(query(selector)+'.scrollIntoView({block:"center"})');
    const at=await mousePoint(selector);
    for (const clickCount of [1,2]) for (const type of ['mousePressed','mouseReleased'])
      await call('Input.dispatchMouseEvent',{type,...at,button:'left',buttons:type==='mousePressed'?1:0,clickCount});
    await observe('.word-page-number-actions:not([hidden])');
  };
  const floating=title=>'.word-page-number-actions:not([hidden]) button[aria-label="'+title+'"]';
  const marker=i=>paper+'[data-word-section="word:section:'+i+'"] header [data-word-page-field="PAGE"]';
  const active=i=>paper+'[data-word-section="word:section:'+i+'"] header[data-word-story-active]';
  const stories=w=>w.sections.map(s=>[...s.headers,...s.footers].map(f=>[f.type,!!f.inherited,f.partPath]));
  const fields=w=>w.sections.flatMap(s=>[...s.headers,...s.footers]).flatMap(f=>f.blocks.flatMap(b=>b.runs??[])).filter(r=>r.field==='PAGE').length;
  const beforeFields=fields(initial);
  assert.ok(beforeFields>1);
  await openNumber(marker(0));
  await observe(action('前一节')+':disabled');
  await mouseClick(action('后一节'));
  await observe(active(1));
  await observe(action('后一节')+':disabled');
  await shot('docx-t194-section-2');
  await mouseClick(action('前一节'));
  await observe(active(0));
  await mouseClick(action('返回正文'));
  await openNumber(marker(1));
  await mouseClick(floating('页码设置'));
  await fill('numberFormat','upperRoman');
  await fill('numbering','restart');
  await fill('start',7);
  await shot('docx-t203-roman');
  await submit();
  const roman=w=>w.sections[1].pageLayout.pageNumberStart===7 && w.sections[1].pageLayout.pageNumberFormat==='upperRoman';
  await until(()=>evaluate(query(marker(1))+'?.textContent==="VII"'),'numbering on the first physical page of the second section');
  await roundtrip(w=>!roman(w),roman);
  assert.deepEqual(stories(await word()),stories(initial));
  await mouseClick(action('返回正文'));
  await openNumber(marker(1));
  await mouseClick(floating('删除页码'));
  await shot('docx-t204-scope');
  await mouseClick(item('删除全文页码'));
  await until(async()=>fields(await word())===0,'remove only PAGE fields');
  await roundtrip(w=>fields(w)===beforeFields,w=>fields(w)===0 && roman(w));
  await mouseClick(action('返回正文'));
  await saveDocument();
  await reopenSavedOffice(headers,paper);
  const saved=await word();
  assert.equal(fields(saved),0);
  assert.ok(roman(saved));
  assert.deepEqual(stories(saved),stories(initial));
  assert.deepEqual(texts(saved),texts(initial));
  await shot('docx-t203-204-reopen');
  record('docx-layout-numbering',headers,{beforeFields,remaining:fields(saved),stories:stories(saved),layout:saved.sections[1].pageLayout});
  passed('DOCX-T194-section-hop','DOCX-T203-roman','DOCX-T204-document');
}

export const surfaceAlignmentFixtures=['docx-01-operations-handbook.docx'];
export async function checkDocxSurfaceAlignment(context){
  const {passed,resize,shot,mouseClick,saveDocument,reopenSavedOffice,until,evaluate}=context;
  const {scenario,word,line,clickGlyph,record,observe,command,roundtrip,modal,fill,submit}=localDocxDriver(context);
  const [name]=surfaceAlignmentFixtures;
  const paper='.document-body .office-page';
  await resize(1960,1002);
  await scenario(name);
  const initial=await word();
  const body=line('E0000004');
  await clickGlyph(body,2);
  await command('页面边框');
  await observe(modal);
  await fill('art','stars');
  await fill('artSize',15);
  await fill('scope','firstPage');
  await mouseClick(modal+' button[aria-label="选项…"]');
  const child=modal+'[aria-label="选项…"]';
  await observe(child);
  await fill('surroundHeader',false);
  await fill('surroundFooter',false);
  await fill('alignEdges',true);
  await shot('docx-t173-story-options');
  await mouseClick(child+' button[type=submit]');
  await until(()=>evaluate('!document.querySelector('+JSON.stringify(child)+')'),'close the options only');
  await shot('docx-t172-art');
  await submit();
  const surface=w=>{
    const page=w.sections[0].pageLayout.pageBorders;
    const flags=w.settings.flags;
    return page?.display==='firstPage' && page.edges.top.style==='stars' && page.edges.top.sizeValue===15 &&
      flags.bordersDoNotSurroundHeader && flags.bordersDoNotSurroundFooter && flags.alignBordersAndEdges;
  };
  await until(async()=>surface(await word()),'native art sizes and page border options');
  await roundtrip(w=>!w.sections[0].pageLayout.pageBorders,surface);
  const drawn=()=>until(()=>evaluate('(()=>{const images=[...document.querySelectorAll(".document-body [data-word-page-border-art] img")];return images.length===8 && images.every(img=>img.complete && img.naturalWidth>0)})()'),'four art edges and corners on the first page only');
  await drawn();
  await shot('docx-t173-drawn');
  await command('文档主题');
  const preset='.menu button[aria-label="海港"]';
  await observe(preset);
  await shot('docx-t181-presets');
  await mouseClick(preset);
  const theme=w=>w.themePalette?.colorName==='Harbor' && w.themePalette?.palette?.accent1==='14637D' &&
    w.themeFonts?.major?.latin==='Cambria' && w.themeFonts?.minor?.latin==='Calibri';
  await until(async()=>theme(await word()),'one local preset changes the color and font schemes');
  await roundtrip(w=>surface(w)&&!theme(w),theme);
  await saveDocument();
  await reopenSavedOffice(name,paper);
  const after=await word();
  assert.ok(surface(after) && theme(after));
  assert.deepEqual(after.blocks.map(b=>b.text),initial.blocks.map(b=>b.text));
  await drawn();
  await shot('docx-t173-181-reopen');
  record('docx-surfaces',name,{page:after.sections[0].pageLayout.pageBorders,flags:after.settings.flags,colorName:after.themePalette.colorName});
  passed('DOCX-T172-art','DOCX-T173-story-options','DOCX-T181-complete-theme');
}
