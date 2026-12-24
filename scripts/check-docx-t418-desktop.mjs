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
import { createHash } from 'node:crypto';
import { readFileSync, statSync } from 'node:fs';
import { join } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';
import { setupWordRibbon } from './check-docx-top-desktop.mjs';
import { installMemoryClipboard } from './docx-memory-clipboard.mjs';

export const t418Fixtures = ['docx-01-operations-handbook.docx'];
const digest = value => createHash('sha256').update(value).digest('hex');
const fileHash = file => digest(readFileSync(file));
const cm = points => Number((points * 2.54 / 72).toFixed(2));
const ribbon = '.document-ribbon:not([hidden])';
const tab = id => ribbon+' [data-office-tab="'+id+'"]';
const action = name => ribbon+' button[aria-label="'+name+'"]:enabled';
const gallery = '.word-style-gallery[role=dialog]';
const style = n => gallery+' [data-word-paragraph-style="Heading'+n+'"]';
const form = 'dialog.word-settings[open][aria-label="页面设置"]';
const image = '.document-body [data-word-picture="1"]';
const crop = image+' .word-picture-crop-box';
const top = crop+' [data-word-crop-handle="top"]';
const picture = doc => doc.blocks.find(b=>b.type==='image' && b.drawingId==='1');
const margins = doc => doc.sections[0].pageLayout.margins;
const fingerprint = doc => digest(JSON.stringify([doc.blocks,doc.sections,doc.styleSheet]));

export async function checkDocxT418(context) {
  const { call, evaluate, mediaFixture, mouseClick, mousePoint, passed, project, reopenSavedOffice, saveDocument, shot, ui, until } = context;
  const clipboard = await installMemoryClipboard(context);
  const [name] = t418Fixtures;
  try {
    const { click, clickGlyph, exit, history, idle, observe, p, record, select, status, typing, word } = await setupWordRibbon(context,name);
    const copy = join(project,name), source = join(mediaFixture,'__echoink_document_fixtures__','docx',name);
    const src = statSync(source), dst = statSync(copy), originalHash = fileHash(source);
    assert.ok(src.dev!==dst.dev || src.ino!==dst.ino);
    assert.equal(fileHash(copy),originalHash);
    const original = await word(), originalParts = unzipSync(readFileSync(source));
    const entered = original.blocks[4].text.slice(0,14);
    const state = async () => {
      const { cursor, revision, dirty } = await status(), model = await word();
      return {cursor,revision,dirty,hash:fileHash(copy),ast:fingerprint(model),
        style:model.blocks[4].styleId,level:model.blocks[4].outlineLevel,size:model.blocks[4].runs[0].fontSize,
        margins:margins(model),crop:picture(model)?.crop};
    };
    const steps = [];
    const snapshot = async (phase,data,extra={}) => {
      steps.push({phase,...data,...extra});
      await shot('t418-'+phase);
    };
    const passive = async (phase,base,extra) => {
      const now = await state();
      assert.deepEqual(now,base,phase+' must not change AST, history or package');
      await snapshot(phase,now,extra);
    };
    const waitClosed = selector => until(()=>evaluate('!'+ui(selector)),'dismiss '+selector);
    const hover = async selector => call('Input.dispatchMouseEvent',{type:'mouseMoved',...await mousePoint(selector)});
    const visual = async () => evaluate(`(()=>{
      const line=${ui(p)}, run=getComputedStyle(line.querySelector('.word-run'));
      const page=getComputedStyle(line.closest('.office-page'));
      const photo=${ui(image)}.getBoundingClientRect();
      return {pt:Number((parseFloat(run.fontSize)*.75).toFixed(2)), color:run.color,
        left:parseFloat(page.paddingLeft),top:parseFloat(page.paddingTop),width:photo.width,height:photo.height};
    })()`);
    const starter = 'button.document-mode[aria-label="编辑"]';
    const clean = () => evaluate('!document.querySelector(".word-font-hover-preview,.word-style-gallery,.word-picture-crop-stage,dialog.word-settings[open]")');
    const confirm = async (phase,base,trigger,check) => {
      await trigger();
      const expect = async (after,dirty,ast) => {
        await until(async()=> {
          const now=await status();
          return now.cursor===base.cursor+Number(after) && now.dirty===dirty;
        },phase+' history position');
        await idle();
        const now = await state();
        assert.equal(now.hash,base.hash,phase+' saved prematurely');
        if (ast) assert.equal(now.ast,ast);
        assert.equal(await clean(),true);
        return now;
      };
      const changed = await expect(true,true);
      assert.notEqual(changed.ast,base.ast);
      const applied = await visual();
      check(changed,applied);
      await snapshot(phase+'-confirmed',changed,{applied});
      await history('撤销');
      const undo = await expect(false,base.dirty,base.ast);
      await snapshot(phase+'-undo',undo,{paper:await visual()});
      await history('重做');
      const redo = await expect(true,true,changed.ast);
      assert.deepEqual(await visual(),applied);
      await snapshot(phase+'-redo',redo,{paper:applied});
      await saveDocument();
      const saved = await state();
      assert.ok(!saved.dirty && saved.cursor===changed.cursor && saved.hash!==base.hash);
      assert.equal(saved.ast,changed.ast);
      const archive = unzipSync(readFileSync(copy));
      for (const key of ['word/styles.xml','word/media/image1.png']) assert.deepEqual(archive[key],originalParts[key]);
      const xml = strFromU8(archive['word/document.xml']);
      assert.match(xml,/<w:pStyle\b[^>]*w:val="Heading2"/u);
      if (phase!=='style') assert.ok(xml.includes('w:left="'+Math.round(changed.margins.left*20)+'"'));
      if (phase==='crop') assert.match(xml,/<a:srcRect\b[^>]* t="[1-9]\d*"/u);
      await reopenSavedOffice(name,phase==='crop'?image:p);
      await click(starter);
      const focus = phase==='crop'?image:p;
      await evaluate(ui(focus)+'.scrollIntoView({block:"center"})');
      await idle();
      const reopened = await state();
      assert.ok(!reopened.dirty && reopened.hash===saved.hash);
      assert.deepEqual((await word()).blocks.map(b=>b.text),original.blocks.map(b=>b.text));
      assert.deepEqual(reopened.margins,changed.margins);
      assert.deepEqual(reopened.crop,changed.crop);
      assert.equal(reopened.style,'Heading2');
      assert.equal(reopened.level,1);
      assert.deepEqual(await visual(),applied);
      check(reopened,applied);
      await snapshot(phase+'-reopened',reopened,{saved,paper:applied});
    };

    const initial = await state(), normal = await visual();
    const preview = p+' .word-font-hover-preview';
    const openGallery = async id => {
      await clickGlyph(p,2);
      assert.equal(await select(p,p,0,14,true),entered);
      await click(tab(id));
      await click(action('样式图库'));
      await observe(style(1));
    };
    const previewHeading = async n => {
      await hover(style(n));
      await observe(preview);
      const spans = await evaluate(`[...document.querySelectorAll(${JSON.stringify(preview)})].map(node=>{
        const style=getComputedStyle(node);
        return {text:node.textContent,size:parseFloat(style.fontSize)*.75,bold:Number(style.fontWeight)>=600,color:style.color};
      })`);
      assert.equal(spans.map(item=>item.text).join(''),original.blocks[4].text);
      assert.ok(spans.every(item=>item.bold && Math.abs(item.size-(n===1?17:13))<.01));
      return spans;
    };
    for (const id of ['home','design']) {
      await openGallery(id);
      const first = await previewHeading(1);
      await passive(id+'-hover',initial,{first});
      await hover(gallery+' input[type=search]');
      await waitClosed(preview);
      assert.deepEqual(await visual(),normal);
      await passive(id+'-leave',initial);
      const second = await previewHeading(2);
      assert.notEqual(first[0].color,second[0].color);
      await passive(id+'-changed',initial,{second});
      await exit(gallery);
      assert.equal(await evaluate('getSelection().toString()'),entered);
      assert.deepEqual(await visual(),normal);
      assert.ok(await clean());
      await passive(id+'-cancel',initial);
    }
    await openGallery('home');
    const second = await previewHeading(2);
    await confirm('style',initial,()=>mouseClick(style(2)),(model,paper)=>{
      assert.equal(model.style,'Heading2');
      assert.equal(model.size,13);
      assert.equal(model.level,1);
      assert.equal(paper.pt,13);
      assert.equal(paper.color,second[0].color);
    });

    const pageStart = await state(), oldPage = await visual();
    await clickGlyph(p,1);
    await click(tab('layout'));
    const draftPage = async () => {
      await click(ribbon+' .word-settings-launcher[aria-label="页面设置"]');
      await observe(form);
      const sample = () => evaluate(`(()=>{
        const style=getComputedStyle(${ui(form+' .word-page-sample')});
        return {top:parseFloat(style.paddingTop),left:parseFloat(style.paddingLeft)};
      })()`);
      const before = await sample();
      for (const [key,value] of [['top',2.62],['left',3.07]]) {
        const input = form+' input[name="'+key+'"]';
        assert.equal(await evaluate(ui(input)+'.valueAsNumber'),cm(pageStart.margins[key]));
        await click(input);
        await evaluate(ui(input)+'.select()');
        await typing(String(value));
        assert.equal(await evaluate(ui(input)+'.valueAsNumber'),value);
      }
      const after = await sample();
      assert.ok(after.left>before.left && after.top>before.top);
      assert.deepEqual(await visual(),oldPage);
      return {before,after};
    };
    const staged = await draftPage();
    await passive('page-draft',pageStart,staged);
    await click(form+' button[aria-label="取消"]');
    await waitClosed(form);
    assert.deepEqual(await visual(),oldPage);
    await passive('page-cancel',pageStart);
    assert.deepEqual(await draftPage(),staged);
    await confirm('page',pageStart,()=>mouseClick(form+' button[type=submit]'),(model,paper)=>{
      assert.equal(cm(model.margins.left),3.07);
      assert.equal(cm(model.margins.top),2.62);
      assert.ok(paper.left>oldPage.left && paper.top>oldPage.top);
    });

    const cropStart = await state();
    const draftCrop = async () => {
      await evaluate(ui(image)+'.scrollIntoView({block:"center"})');
      await click(image);
      await click(action('裁剪图片'));
      await observe(top);
      const size = ()=>evaluate(ui(crop)+'.getBoundingClientRect().height');
      const start = await mousePoint(top), end = {x:start.x,y:start.y+22}, before=await size();
      await call('Input.dispatchMouseEvent',{type:'mousePressed',...start,button:'left',buttons:1,clickCount:1});
      await call('Input.dispatchMouseEvent',{type:'mouseMoved',...end,button:'left',buttons:1});
      await call('Input.dispatchMouseEvent',{type:'mouseReleased',...end,button:'left',clickCount:1});
      const after = await until(async()=>{const h=await size();return h<before-16 && h},'crop overlay reacts before confirmation');
      return {before,after};
    };
    const cropDraft = await draftCrop();
    await passive('crop-draft',cropStart,cropDraft);
    await click(action('取消裁剪'));
    await waitClosed(crop);
    assert.equal((await visual()).height,cropDraft.before);
    await passive('crop-cancel',cropStart);
    assert.deepEqual(await draftCrop(),cropDraft);
    await confirm('crop',cropStart,()=>mouseClick(action('应用裁剪')),(model,paper)=>{
      assert.ok(model.crop.top>0);
      assert.ok(Math.abs(paper.height-cropDraft.after)<1);
    });

    assert.equal(fileHash(source),originalHash);
    assert.deepEqual(await clipboard.read(),{});
    record('t418-preview',name,{originalHash,steps});
    passed('DOCX-T-418');
  } finally { await clipboard.dispose() }
}
