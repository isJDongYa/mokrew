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
import { statSync } from 'node:fs';
import { join } from 'node:path';
import { setupWordRibbon } from './check-docx-top-desktop.mjs';

export const t101ActionFixtures = ['docx-01-operations-handbook.docx'];
const digest = model => createHash('sha256').update(JSON.stringify(model)).digest('hex');
const ribbon = '.document-ribbon:not([hidden])';
const button = label => ' button[aria-label="'+label+'"]';
const trigger = ribbon+' .word-quick-styles'+button('样式图库');
const gallery = '.word-style-gallery[role=dialog]';
const footer = gallery+' .word-style-gallery-actions';
const create = footer+button('新建样式');
const clear = footer+button('清除格式');
const save = footer+button('保存此文档为我的样式集');
const sets = '.word-style-sets';
const mine = sets+button('我的样式集');
const form = '.form-popover';
const field = label => form+' [aria-label="'+label+'"]';
const preview = '.word-font-hover-preview';

export async function checkDocxT101Actions(context) {
  const { call, evaluate, mediaFixture, mousePoint, passed, project, reopenSavedOffice, saveDocument, shot, ui, until } = context;
  const [name] = t101ActionFixtures;
  const source = join(mediaFixture,'__echoink_document_fixtures__','docx',name);
  const copy = join(project,name), src = statSync(source), dst = statSync(copy);
  assert.ok(src.dev!==dst.dev || src.ino!==dst.ino);
  const { click, clickGlyph, exit, history, idle, observe, p, read, record, select, status, type, word } =
    await setupWordRibbon(context,name);
  const initial = await word(), target = initial.blocks[4];
  const sample = target.text.slice(1,3);
  assert.equal(sample,'备交');
  assert.equal(target.runs[0].directFormat.bold,true);
  const steps = [];
  const state = async () => {
    const model = await word(), { cursor, revision, dirty } = await status();
    return {cursor,revision,dirty,ast:digest([model.blocks,model.styleSheet,model.sections]),mtime:statSync(copy).mtimeMs};
  };
  const baseline = await state();
  assert.equal(baseline.dirty,false);
  const capture = async (phase,data={}) => {
    steps.push({phase,...data});
    await shot('t101-actions-01-'+phase);
  };
  const unchanged = async phase => assert.deepEqual(await state(),baseline,phase+' leaves the document and undo stack unchanged');
  const absent = selector => until(()=>evaluate('!'+ui(selector)),'close '+selector);
  const hover = async selector => {
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...await mousePoint(selector)});
    await idle();
  };
  const open = async () => {
    await clickGlyph(p,2);
    assert.equal(await select(p,p,1,3,true),sample);
    await observe(ribbon+' [data-office-tab="home"][aria-selected=true]');
    await click(trigger+':enabled');
    for (const item of [create,clear,save]) await observe(item+':enabled');
  };
  const storedSet = () => evaluate(`(()=>{
    const keys=Object.keys(localStorage).filter(k=>k.startsWith('mokrew:') && k.endsWith(':word:style-set'));
    if(keys.length>1)throw Error('Expected an isolated desktop profile');
    return keys.length ? JSON.parse(localStorage.getItem(keys[0])) : null;
  })()`);
  const originalSet = await storedSet();
  const setIds = ['Normal','Title','Heading1','Heading2'];
  const expectedSet = setIds.map(id=>{
    const fmt = initial.styleSheet.styles.find(s=>s.type==='paragraph' && s.id===id).runFormat;
    return Object.fromEntries(['fontSize','fontFamily','color','bold','italic'].filter(k=>fmt[k]!=null).map(k=>[k,fmt[k]]));
  });
  const visibleRuns = () => evaluate(`[...${ui(p)}.querySelectorAll('.word-run')].map(el=>({
    text:el.textContent,bold:Number(getComputedStyle(el).fontWeight)>=600,
    color:getComputedStyle(el).color,size:getComputedStyle(el).fontSize
  }))`);
  const check = async (phase,cleared) => {
    const model = await word(), block = model.blocks[4];
    assert.equal(block.id,target.id);
    assert.equal(block.styleId,target.styleId);
    assert.deepEqual(block.paragraphFormat,target.paragraphFormat);
    assert.deepEqual(model.styleSheet.styles,initial.styleSheet.styles);
    assert.deepEqual(model.blocks.map(b=>b.text),initial.blocks.map(b=>b.text));
    const characters = b => b.runs.flatMap(r=>[...r.text].map(text=>({
      text,direct:{...r.directFormat},bold:!!r.bold,style:r.styleId,size:r.fontSize,color:r.color,family:r.fontFamily
    })));
    const expected = characters(target);
    if (cleared) for (const i of [1,2]) {
      expected[i].bold = false;
      delete expected[i].direct.bold;
    }
    assert.deepEqual(characters(block),expected,phase+' applies only to the two selected characters');
    const runs = await visibleRuns();
    const painted = runs.flatMap(r=>[...r.text].map(text=>[text,r.bold]));
    assert.deepEqual(painted.slice(0,4),expected.slice(0,4).map(c=>[c.text,c.bold]));
    await capture(phase,{state:await state(),runs});
  };

  await open();
  await click(create);
  const nameField = field('样式名称'), submit = form+' button[type=submit]';
  await observe(nameField);
  await observe(submit+':disabled');
  const defaults = {};
  for (const label of ['样式名称','父样式','后续段落样式','创建后']) defaults[label] = await read(field(label),'value');
  assert.deepEqual(defaults,{'样式名称':'','父样式':'Normal','后续段落样式':'Normal','创建后':'apply'});
  const temporary = 'T101 本地样式取消';
  await type(nameField,temporary);
  await observe(submit+':enabled');
  assert.equal(await read(nameField,'value'),temporary);
  await capture('new-style',{defaults,temporary});
  await exit(form);
  await absent(gallery);
  await unchanged('Esc after entering a name');
  assert.ok(!(await word()).styleSheet.styles.some(s=>s.name===temporary));

  await click(ribbon+button('样式集')+':enabled');
  await observe(mine);
  assert.equal(await read(mine,'disabled'),originalSet===null);
  await exit(sets);
  await open();
  await click(save);
  await absent(gallery);
  await observe(field('样式集名称'));
  await type(field('样式集名称'),'T101 Local');
  await click(submit+':enabled');
  const stored = await until(()=>storedSet(),'local style set from the gallery footer');
  assert.deepEqual(stored,expectedSet);
  await unchanged('saving the workspace style set');
  await click(ribbon+button('样式集')+':enabled');
  await observe(mine+':enabled');
  await capture('my-style-set',{setIds,stored});
  await exit(sets);
  await unchanged('closing the local style set');
  assert.equal(statSync(copy).mtimeMs,dst.mtimeMs);

  const heading = gallery+' [data-word-paragraph-style="Heading2"]';
  await open();
  const originalPaint = await visibleRuns();
  await hover(heading);
  await observe(p+' '+preview);
  await unchanged('hover');
  await capture('hover');
  await hover(clear);
  await absent(preview);
  assert.deepEqual(await visibleRuns(),originalPaint);
  await unchanged('moving to clear formatting');
  await capture('leave');
  await exit(gallery);
  assert.equal(await evaluate('getSelection().toString()'),sample);
  await unchanged('cancel clear');
  await check('cancel',false);

  await open();
  await hover(heading);
  await observe(p+' '+preview);
  await hover(clear);
  await absent(preview);
  await click(clear);
  await absent(gallery);
  const verify = async (phase,cleared) => {
    await until(async()=>{
      const now = await status();
      return now.cursor===baseline.cursor+Number(cleared) && now.dirty===cleared;
    },phase+' one format command');
    await idle();
    await absent(preview);
    const now = await state();
    assert.equal(now.mtime,baseline.mtime);
    if (!cleared) assert.equal(now.ast,baseline.ast);
    await check(phase,cleared);
    return now;
  };
  const applied = await verify('clear',true);
  await history('撤销');
  await verify('undo',false);
  await history('重做');
  const redo = await verify('redo',true);
  assert.equal(redo.ast,applied.ast);
  await saveDocument();
  const saved = await state();
  assert.equal(saved.dirty,false);
  assert.equal(saved.ast,applied.ast);
  await reopenSavedOffice(name,p);
  await observe(p+' .word-run');
  assert.equal((await status()).dirty,false);
  await check('reopened',true);
  assert.deepEqual(await storedSet(),expectedSet);
  assert.equal(statSync(source).mtimeMs,src.mtimeMs);
  record('t101-actions-01',name,{paragraph:target.id,sample,baseline,saved,steps});
  passed('DOCX-T-101 Home gallery footer, create and cancel, save a local style set, clear direct formatting and reopen');
}
