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
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync, strFromU8 } from 'fflate';
import { localDocxDriver, localPasteFixtures } from './check-docx-visual-desktop.mjs';
import { transferFixtures } from './check-docx-paper-boundaries-desktop.mjs';
import { installMemoryClipboard } from './docx-memory-clipboard.mjs';
import { assertTestCopy, paragraphView } from './check-docx-t021-desktop.mjs';
import { probe } from './check-docx-page-geometry-desktop.mjs';

export const headerReturnFixtures=[localPasteFixtures[0]];
export const emptyFooterFixtures=['docx-86-empty-paper.docx'];
export const regionTransferFixtures=[...transferFixtures,...localPasteFixtures.slice(0,2)];
const paper='.document-body .office-page[data-document-page]';
const body=p=>paper+' p[data-paragraph="'+p.id+'"]';
const active=tag=>tag+'[data-word-story-active]';
const action=name=>'.document-ribbon:not([hidden]) button[aria-label="'+name+'"]:enabled';
const archive=(context,name)=>unzipSync(readFileSync(join(context.project,name)));
const content=w=>w.blocks.map(p=>p.type==='paragraph'?paragraphView(p):p.type);
const para=w=>w.blocks.find(p=>p.type==='paragraph'&&p.text?.length>7);
const header0=paper+'[data-word-section="word:section:0"] header.word-page-story p:first-of-type';
const header1=paper+'[data-word-section="word:section:1"] header.word-page-story p:first-of-type';
const storyText=(word,section,side='headers')=>word.sections[section][side].find(s=>s.type==='default')?.blocks[0].text;
export async function setup(context,name,tag,prepareCopy) {
  const {resize,until,saveDocument,reopenSavedOffice,shot}=context;
  const d=localDocxDriver(context);
  const input=assertTestCopy(context.project,name);
  if (prepareCopy) {
    const copy=join(context.project,name);
    writeFileSync(copy,prepareCopy(readFileSync(copy)));
    assert.notEqual(input.check(),input.hash);
  }
  const before=archive(context,name);
  await resize(1570,960);
  await d.scenario(name);
  const original=await d.word(),baseline=(await d.status()).cursor;
  const log=[];
  const step=async(label,more={})=>{
    const s=await d.status();
    log.push({label,point:await d.cursor(),history:s.cursor-baseline,dirty:s.dirty,...more});
    d.record(tag,null,log);
  };
  const count=n=>until(async()=> (await d.status()).cursor===baseline+n,'expected '+n+' history entries');
  const back=async(direction,n,point)=>{
    await d.history(direction);
    await count(n);
    if(point) await until(async()=>{
      const at=await d.cursor();
      return at?.id===point.id && at.offset===point.offset && at.visible;
    },direction+' restores the local caret at '+point.id+' offset '+point.offset);
    await context.evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
    await step(direction);
  };
  const save=async(allowed)=>{
    await saveDocument();
    const bytes=archive(context,name);
    const changes=Object.keys({...bytes,...before}).filter(path=>!bytes[path]||!before[path]||!Buffer.from(bytes[path]).equals(before[path]));
    assert.ok(changes.length);
    assert.ok(changes.every(path=>allowed.test(path)),JSON.stringify(changes));
    input.check();
    const layout=original.settings?.view?.mode;
    if (layout==='web'||layout==='outline') {
      const flow='.document-body article[data-word-layout="'+layout+'"]';
      await reopenSavedOffice(name,flow);
      assert.equal((await d.word()).settings.view.mode,layout);
      await step('source-layout',{layout});
      await shot(tag+'-source-layout');
      const label=layout==='web'?'网页布局':'大纲视图';
      await context.mouseClick('.document-reading-controls button[aria-label="'+label+'"][aria-pressed="true"]');
      await d.observe(paper);
    } else await reopenSavedOffice(name,paper);
    await step('reopen',{changes});
    await shot(tag+'-reopened');
    d.record(tag,name,log);
    return bytes;
  };
  return {...d,step,count,back,save,original,before,baseline};
}

export async function checkHeaderReturn(context) {
  const {evaluate,until,shot,passed}=context;
  const d=await setup(context,headerReturnFixtures[0],'header-return');
  const {original,word,observe,clickGlyph,cursor,typing,step,count,back,save}=d;
  const first=para(original),at=3;
  const left=await d.text(header0),right=await d.text(header1);
  assert.ok(left.startsWith('Relay inspection'));
  const second=storyText(original,1);
  assert.ok(second.startsWith('Cabinet inspection'));
  assert.equal(right,second.repeat(await evaluate('document.querySelectorAll('+JSON.stringify(header1)+').length')));
  const offset='Relay inspection'.length;
  await clickGlyph(body(first),at);
  const anchor=await cursor();
  await clickGlyph(header0,offset,[1,2]);
  await observe(active('header'));
  assert.equal((await cursor()).offset,offset);
  const label=await evaluate('document.querySelector("header[data-word-story-active] .word-story-editor-label").textContent');
  assert.match(label,/页眉.*第 1 节/u);
  await step('header',{sectionLabel:label,left,right,anchor});
  const expected=left.slice(0,offset)+'记录'+left.slice(offset);
  await typing('记录');
  await count(1);
  await d.expect(header0,expected);
  await d.expect(header1,right);
  assert.deepEqual(content(await word()),content(original));
  await shot('header-return-first');
  await step('edit');
  await clickGlyph(body(first),4,[1,2]);
  await until(()=>evaluate('!document.querySelector("[data-word-story-active],[data-word-story-editing]")'),'return to body');
  assert.deepEqual(await cursor(),anchor);
  await typing('回');
  await count(2);
  const bodyText=first.text.slice(0,at)+'回'+first.text.slice(at);
  await d.expect(body(first),bodyText);
  await step('body');
  await shot('header-return-body');
  await back('撤销',1);
  await d.expect(body(first),first.text);
  await back('撤销',0);
  await d.expect(header0,left);
  await back('重做',1);
  await d.expect(header0,expected);
  await back('重做',2);
  await d.expect(body(first),bodyText);
  const current=await word();
  assert.equal(storyText(current,0),expected);
  assert.equal(storyText(current,1),second);
  const saved=await save(/^word\/(header1|document)\.xml$/u);
  assert.match(strFromU8(saved['word/header1.xml']),/记录/u);
  assert.deepEqual(saved['word/header2.xml'],d.before['word/header2.xml']);
  await d.expect(header0,expected);
  await d.expect(header1,right);
  assert.deepEqual(content(await word()),content(current));
  passed('UI-E063');
}

export async function checkEmptyFooter(context) {
  const {mouseClick,mousePoint,evaluate,call,until,shot,passed}=context;
  const d=await setup(context,emptyFooterFixtures[0],'empty-footer');
  const {original,word,observe,cursor,typing,step,count,back,save,status}=d;
  const empty=paper+' footer[data-word-story="footer"][data-empty]';
  const footer=active('footer')+' p:first-of-type';
  const open=async()=>{
    await observe(empty);
    await evaluate('document.querySelector('+JSON.stringify(empty)+').scrollIntoView({block:"center"})');
    const p=await mousePoint(empty);
    for(const clickCount of [1,2]) for(const type of ['mousePressed','mouseReleased']) {
      await call('Input.dispatchMouseEvent',{...p,type,button:'left',clickCount,buttons:type==='mousePressed'?1:0});
    }
    await observe(footer);
    assert.equal((await cursor()).offset,0);
  };
  const close=async()=>{
    await mouseClick(active('footer')+' button[aria-label="关闭页眉页脚编辑"]');
    await until(()=>evaluate('!document.querySelector("[data-word-story-active]")'),'close footer');
  };
  const snapshot=await status();
  await open();
  await step('enter');
  await close();
  await step('leave');
  assert.deepEqual((await word()).sections,original.sections);
  for(const k of ['dirty','revision','cursor']) assert.equal((await status())[k],snapshot[k]);
  await shot('empty-footer-no-edit');
  await open();
  await typing('空页脚');
  await count(1);
  await d.expect(footer,'空页脚');
  await step('written');
  await shot('empty-footer-first');
  await back('撤销',0);
  await d.expect(footer,'');
  await back('重做',1);
  await d.expect(footer,'空页脚');
  await close();
  const existing=paper+' footer.word-page-story p:first-of-type';
  await d.clickGlyph(existing,1,[1,2]);
  await observe(footer);
  await typing('白');
  await count(2);
  await d.expect(footer,'空白页脚');
  await back('撤销',1);
  await d.expect(footer,'空页脚');
  await back('重做',2);
  await d.expect(footer,'空白页脚');
  await close();
  const saved=await save(/^(word\/(document\.xml|footer\d+\.xml|_rels\/document\.xml\.rels)|\[Content_Types\]\.xml)$/u);
  assert.equal(Object.keys(saved).filter(k=>/^word\/footer\d+\.xml$/u.test(k)).length,1);
  await d.expect(existing,'空白页脚');
  assert.deepEqual(content(await word()),content(original));
  assert.equal(storyText(await word(),0,'footers'),'空白页脚');
  passed('UI-E066');
}

export async function checkRegionTransfer(context) {
  const {mouseClick,shot,toggleMax,until,evaluate,passed}=context;
  const clip=await installMemoryClipboard(context);
  const [src,...targets]=regionTransferFixtures;
  const driver=localDocxDriver(context);
  try {
    const source=assertTestCopy(context.project,src);
    await context.resize(1570,960);
    await driver.scenario(src);
    const [a,b]=(await driver.word()).blocks.slice(4,6);
    await driver.clickGlyph(body(a),3);
    await driver.select(body(a),body(b),0,b.text.length);
    await mouseClick(action('复制'));
    const data=await until(async()=>{const data=await clip.read();return data['text/html']&&data},'copy two formatted paragraphs');
    const text=a.text+'\n'+b.text;
    assert.equal(data['text/plain'].replaceAll('\r\n','\n'),text);
    assert.match(data['text/html'],/italic/u);
    assert.match(data['text/html'],/bold/u);
    await shot('region-source');
    assert.equal(source.check(),source.hash);
    for (const [i,name] of targets.entries()) {
      await toggleMax(false);
      const tag=i?'region-note':'region-header';
      const d=await setup(context,name,tag);
      const {word,clickGlyph,observe,cursor,original,back,save,step}=d;
      const ref='[data-word-note-key="footnote:2"]';
      const to=i?ref+'[data-word-footnote-continuation] [data-word-paper-text]':header0;
      await observe(to);
      await clickGlyph(body(para(original)),3);
      const originalPoint=await cursor();
      await clickGlyph(to,3,i?[1]:[1,2]);
      const at=await cursor();
      assert.ok(at?.id && at.id!==originalPoint.id);
      await step('target',{body:originalPoint,plain:text});
      const area=i?ref:'header.word-page-story';
      const inZone=()=>evaluate('('+function(selector) {
        return [...document.querySelectorAll(selector)].map(el=>el.textContent).join('');
      }+')('+JSON.stringify(area)+')');
      const originalZone=await inZone();
      const changed=async()=>{
        const value=await inZone();
        return value.includes('Upper transfer')&&value.includes('Lower transfer');
      };
      assert.ok(!await changed());
      await mouseClick('[role=tab][aria-label="开始"]');
      await shot(tag+'-home');
      await observe(action('粘贴'));
      await mouseClick(action('粘贴'));
      await d.count(1);
      await until(changed,'paste stays in '+tag);
      const after=await cursor();
      await step('paste',{at,after});
      assert.equal(after.id,at.id);
      assert.equal(after.offset,at.offset+text.length);
      assert.ok(after.visible);
      assert.deepEqual(content(await word()),content(original));
      await shot(tag+'-pasted');
      await back('撤销',0,at);
      await until(async()=>await inZone()===originalZone,'original zone restored');
      await back('重做',1,after);
      await until(changed,'restored zone');
      const part=i?'word/footnotes.xml':'word/header1.xml';
      const saved=await save(i?/^word\/footnotes\.xml$/u:/^word\/header1\.xml$/u);
      assert.deepEqual(saved['word/document.xml'],d.before['word/document.xml']);
      const value=strFromU8(saved[part]);
      assert.match(value,/<w:i\b[^>]*\/?>[\s\S]{0,350}Upper transfer/u);
      assert.match(value,/<w:b\b[^>]*\/?>[\s\S]{0,350}Lower transfer/u);
      assert.equal(value.split(a.text).length,2);
      assert.equal(value.split(b.text).length,2);
      await until(changed,'reopened zone');
      assert.deepEqual(content(await word()),content(original));
      assert.deepEqual(await clip.read(),data);
    }
  } finally { await clip.dispose(); }
  passed('UI-E052');
}

export const defaultHeaderFixtures=['docx-69-tidal-intake-headers.docx'];
export async function checkHeaderDefault(context) {
  const {mouseClick,evaluate,shot,until,passed}=context;
  const d=await setup(context,defaultHeaderFixtures[0],'header-default');
  const {original,clickGlyph,word,step,observe,typing,count,save,back}=d;
  const prefix='Tidal intake · ',suffix='odd watch · ';
  const header=page=>paper+'[data-document-page="'+page+'"] > header.word-page-story';
  const link=header(5)+'[data-word-story-active] button[aria-label="链接到上一节"]';
  const check=async(n)=>{
    const top=prefix+(n?'checked ':'')+suffix;
    const bottom=n===3?prefix+'local checked '+suffix:top;
    const wanted=[prefix+'first briefing · ',prefix+'even readings · ',top,
      prefix+'first briefing · ',bottom,prefix+'even readings · '];
    await until(()=>evaluate('('+function(titles){
      const headers=[...document.querySelectorAll('.document-body .office-page > header.word-page-story')];
      return headers.length===6 && headers.every((h,i)=>h.innerText.includes(titles[i]+(i+1))
        && h.querySelector('[data-word-page-field="PAGE"]')?.textContent===String(i+1)
        && (h.dataset.wordStoryType??h.parentElement.dataset.wordStoryType)===['first','even','default','first','default','even'][i]);
    }+')('+JSON.stringify(wanted)+')'),'all six real page headers at step '+n);
    const w=await word();
    assert.deepEqual(content(w),content(original));
    const types=w.sections[1].headers.filter(h=>!h.inherited).map(h=>h.type);
    assert.deepEqual(types,n<2?[]:['default']);
    await step('stage '+n,{wanted,local:types});
  };
  const enter=async page=>{
    const p=header(page)+' p';
    await clickGlyph(p,prefix.length,[1,2]);
    await observe(header(page)+'[data-word-story-active]');
    await clickGlyph(p,prefix.length);
    const pos=await d.cursor();
    assert.equal(pos.offset,prefix.length);
    return d.text(header(page)+' .word-story-editor-label');
  };
  await check(0);
  assert.match(await enter(3),/第 1 节.*奇数页/u);
  await typing('checked ');
  await count(1);
  await check(1);
  assert.match(await enter(5),/第 2 节.*奇数页.*与上一节相同/u);
  await observe(link+'[aria-pressed=true]');
  await shot('header-default-linked');
  await mouseClick(link);
  await count(2);
  await observe(link+'[aria-pressed=false]');
  await check(2);
  await clickGlyph(header(5)+' p',prefix.length);
  await typing('local ');
  await count(3);
  await check(3);
  await shot('header-default-unlinked');
  for(const n of [2,1,0,1,2,3]) {
    await back(n<(await d.status()).cursor-d.baseline?'撤销':'重做',n);
    await check(n);
  }
  const close=active('header')+' button[aria-label="关闭页眉页脚编辑"]';
  if(await evaluate('!!document.querySelector('+JSON.stringify(close)+')')) await mouseClick(close);
  const saved=await save(/^(word\/(document\.xml|header\d+\.xml|_rels\/document\.xml\.rels)|\[Content_Types\]\.xml)$/u);
  for(const part of ['word/header1.xml','word/header2.xml']) assert.deepEqual(saved[part],d.before[part]);
  const added=Object.keys(saved).filter(k=>/^word\/header\d+\.xml$/u.test(k)&&!d.before[k]);
  assert.equal(added.length,1);
  assert.match(strFromU8(saved[added[0]]),/local [\s\S]*?checked [\s\S]*?odd watch/u);
  assert.match(strFromU8(saved['word/header3.xml']),/checked [\s\S]*?odd watch/u);
  assert.doesNotMatch(strFromU8(saved['word/header3.xml']),/local /u);
  const links=strFromU8(saved['word/document.xml']).match(/<w:headerReference [^>]*w:type="(\w+)"[^>]*>/gu);
  assert.equal(links.length,4);
  assert.deepEqual(links.map(s=>s.match(/w:type="(\w+)"/u)[1]).sort(),['default','default','even','first']);
  const readHeaders=()=>evaluate('Array.from(document.querySelectorAll(".document-body .office-page > header.word-page-story"),h=>[h.innerText,h.dataset.wordStoryType??h.parentElement.dataset.wordStoryType,h.querySelector("[data-word-page-field]")?.textContent])');
  await step('reopened headers',{headers:await readHeaders()});
  await check(3);
  passed('UI-E065');
}

export const fieldReferenceFixtures=['docx-07-fields-drawing-math.docx'];
export async function checkFieldReference(context) {
  const {mouseClick,evaluate,shot,until,waitForForm,passed}=context;
  const d=await setup(context,fieldReferenceFixtures[0],'field-reference');
  const {original,step,clickGlyph,typing,press,count,word,back,observe,status,command,save}=d;
  const title='校准趋势图',updated='校准复核趋势图';
  const from=original.blocks.find(p=>p.text===title);
  const cross=original.blocks.find(p=>p.text?.startsWith('交叉引用'));
  const seq=original.blocks.find(p=>p.text?.startsWith('图号 ')&&p.runs.some(r=>r.fieldId));
  const mark=p=>body(p)+' [data-word-field-id]:not([hidden])';
  const field=mark(cross),number=mark(seq);
  const bg=selector=>evaluate('getComputedStyle(document.querySelector('+JSON.stringify(selector)+')).backgroundImage');
  const values=async(a,b)=>{
    await d.expect(body(from),a);
    await d.expect(field,b);
    await d.expect(number,'1');
    assert.notEqual(await evaluate('document.querySelector('+JSON.stringify(field)+').dataset.wordFieldId'),
      await evaluate('document.querySelector('+JSON.stringify(number)+').dataset.wordFieldId'));
  };
  await values(title,title);
  const start=await status();
  await mouseClick('[role=tab][aria-label="视图"]');
  await mouseClick(action('显示域底纹'));
  await observe('.office-workspace[data-word-field-shading]');
  assert.match(await bg(field),/gradient/u);
  await shot('field-reference-shading');
  await mouseClick('[role=tab][aria-label="引用"]');
  await command('显示域代码');
  const code=async p=>d.text(body(p)+' [data-word-field-code]');
  await until(async()=> (await code(cross)).includes('REF QAChart'),'show QAChart reference');
  assert.match(await code(seq),/SEQ Figure/u);
  await step('codes',{reference:await code(cross),number:await code(seq)});
  await shot('field-reference-instructions');
  await command('显示域代码');
  await values(title,title);
  assert.equal((await status()).cursor,start.cursor);
  await clickGlyph(body(from),2);
  await typing('复核');
  await count(1);
  await d.expect(body(from),updated);
  await step('bookmark text',{beforeUpdate:await d.text(field)});
  await command('更新选定域');
  const menu='.form-popover form select[aria-label="域"]';
  await observe(menu);
  await evaluate('('+function(selector){
    const select=document.querySelector(selector);
    const item=[...select.options].find(o=>o.text.trim()==='REF QAChart');
    if(!item) throw new Error('QAChart not available in '+[...select.options].map(o=>o.text));
    select.value=item.value;
    select.dispatchEvent(new Event('change',{bubbles:true}));
    select.form.requestSubmit();
  }+')('+JSON.stringify(menu)+')');
  await waitForForm();
  await count(2);
  await values(updated,updated);
  await shot('field-reference-updated');
  await back('撤销',1);
  await values(updated,title);
  await back('撤销',0);
  await values(title,title);
  await back('重做',1);
  await back('重做',2);
  await values(updated,updated);
  assert.match(await bg(field),/gradient/u);
  const print='.word-print-preview[open] .word-print-paper';
  await mouseClick(action('打印预览'));
  await observe(print);
  const paperRef=print+' p[data-paragraph="'+cross.id+'"]';
  await until(()=>evaluate('document.querySelector('+JSON.stringify(paperRef)+')?.textContent.includes("校准复核趋势图")'),'print updated reference');
  const marks=await evaluate('('+function(selector){
    const p=document.querySelector(selector);
    return [p,...p.querySelectorAll('*')].map(n=>getComputedStyle(n).backgroundImage);
  }+')('+JSON.stringify(paperRef)+')');
  assert.ok(marks.length>1 && marks.every(v=>v==='none'));
  await step('print',{marks});
  await shot('field-reference-print');
  await press('Escape','Escape',27);
  await until(()=>evaluate('!document.querySelector(".word-print-preview[open]")'),'close preview');
  const saved=await save(/^word\/document\.xml$/u);
  const xml=strFromU8(saved['word/document.xml']);
  assert.match(xml,/w:instr=" REF QAChart "/u);
  assert.match(xml,/w:instr="SEQ Figure"/u);
  const range=xml.match(/<w:bookmarkStart\b[^>]*w:name="QAChart"[^>]*>[\s\S]*?<w:bookmarkEnd w:id="3"/u)?.[0];
  assert.ok(range?.replace(/<[^>]*>/gu,'').includes(updated));
  await values(updated,updated);
  assert.equal((await word()).blocks.length,original.blocks.length);
  passed('UI-E069');
}

export async function checkFooterSearch(context) {
  const {evaluate,mouseClick,shot,until,passed}=context;
  const d=await setup(context,headerReturnFixtures[0],'footer-search');
  const {original,step,word,count,clickGlyph,select,press,observe,command,typing,back,save}=d;
  const editor=active('footer')+' p:first-of-type';
  const first=paper+'[data-document-page="1"] footer.word-page-story p:first-of-type';
  const panel='dialog.word-advanced-find[open]';
  const read=w=>w.sections[0].footers[0].blocks[0];
  const start=read(original);
  const weights=p=>p.runs.flatMap(r=>r.text.split('').map(()=>!!r.bold));
  const weight=weights(start);
  const change=weight.slice();
  change.fill(false,0,7);
  const written=weight.slice();
  written.splice(7,0,false);
  written.fill(false,0,7);
  const before=start.text,after='Service甲'+before.slice(7);
  const fieldValues=()=>evaluate('Array.from(document.querySelectorAll(".document-body .office-page > footer.word-page-story"),f=>f.querySelector(\'[data-word-page-field="NUMPAGES"]\')?.textContent)');
  const expected=await fieldValues();
  assert.ok(expected.length>=2);
  assert.deepEqual(expected,Array(4).fill('4'));
  assert.ok(before.startsWith('Service records'));
  assert.ok(weight.slice(0,7).every(Boolean));
  const verify=async n=>{
    const p=read(await word());
    await step('verify '+n,{text:p.text,weights:weights(p),pages:await fieldValues()});
    assert.equal(p.text,n===2?after:before);
    assert.deepEqual(weights(p),n===0?weight:n===1?change:written);
    assert.deepEqual(await fieldValues(),expected);
  };
  await clickGlyph(first,3,[1,2]);
  await observe(editor);
  await mouseClick('[role=tab][aria-label="开始"]');
  await clickGlyph(editor,3);
  await select(editor,editor,0,7,true);
  await step('select',{selected:await evaluate('getSelection().toString()'),buttons:await evaluate('Array.from(document.querySelectorAll(\'button[aria-label="加粗"]\'),n=>[n.disabled,n.title,n.offsetWidth])')});
  await shot('footer-search-selection');
  await observe(action('加粗'));
  await mouseClick(action('加粗'));
  await count(1);
  await verify(1);
  await shot('footer-search-weight');
  await command('高级查找');
  const input=panel+' [aria-label="查找内容"]';
  await observe(input);
  const scope=await evaluate('document.querySelector('+JSON.stringify(panel+' [aria-label="查找范围"]')+').selectedOptions[0].textContent');
  assert.match(scope,/页脚/u);
  await evaluate('('+function(selector){
    const box=document.querySelector(selector);
    box.value='Service';
    box.dispatchEvent(new Event('input',{bubbles:true}));
  }+')('+JSON.stringify(input)+')');
  await mouseClick(panel+' button[aria-label="查找"]');
  await observe(panel+' .word-find-status[data-word-find-count="1"]');
  await shot('footer-search-match');
  await mouseClick(panel+' [data-word-find-result]');
  await until(()=>evaluate('getSelection().toString()==="Service" && !!getSelection().focusNode?.parentElement.closest("footer[data-word-story-active]")'),'select exact footer result');
  await press('Escape','Escape',27);
  await until(()=>evaluate('!document.querySelector(".word-advanced-find[open]")'),'close footer search');
  await observe(editor);
  await count(1);
  await press('ArrowRight','ArrowRight',39);
  const point=await d.cursor();
  assert.match(point.id,/\/footer\//u);
  assert.equal(point.offset,7);
  await typing('甲');
  await count(2);
  await verify(2);
  await shot('footer-search-written');
  for(const n of [1,0,1,2]) {
    await back(n<(await d.status()).cursor-d.baseline?'撤销':'重做',n);
    await verify(n);
  }
  assert.deepEqual(content(await word()),content(original));
  await mouseClick(active('footer')+' button[aria-label="关闭页眉页脚编辑"]');
  const {edit}=probe(context,headerReturnFixtures[0]);
  const last=original.blocks.filter(p=>p.type==='paragraph'&&p.text).at(-1);
  await edit({kind:'word.setParagraphFormat',paragraphId:last.id,paragraphFormat:{pageBreakBefore:true}});
  const expanded=async()=>until(async()=>{
    const values=await fieldValues();
    return values.length===5 && values.every(v=>v==='5');
  },'the retained NUMPAGES field follows actual pagination');
  await expanded();
  await step('five pages',{fields:await fieldValues()});
  await shot('footer-search-five');
  await back('撤销',2);
  await verify(2);
  await back('重做',3);
  await expanded();
  await back('撤销',2);
  await verify(2);
  const saved=await save(/^word\/footer1\.xml$/u);
  const f=strFromU8(saved['word/footer1.xml']);
  assert.ok(f.includes(' NUMPAGES '));
  assert.deepEqual(saved['word/document.xml'],d.before['word/document.xml']);
  await verify(2);
  passed('UI-E064');
}
