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
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { localDocxDriver, localWordFixtures } from './check-docx-visual-desktop.mjs';
import { clickWordRibbon } from './docx-ribbon-controls.mjs';

export const handoverFixtures = [localWordFixtures[0]];
const digest = bytes => createHash('sha256').update(bytes).digest('hex');
const title = '设备交接';
const target = '接班后先核对站点';
const prefix = title + '  ' + target;
const startOffset = prefix.indexOf(target);
const endOffset = prefix.length;
const bold = paragraph => paragraph.runs.filter(r=>r.endOffset>startOffset && r.startOffset<endOffset)
  .map(r=>r.bold===true);

async function inspectS3Table(context, table) {
  const { evaluate, mouseClick, shot, ui, until } = context;
  const { observe, press, status } = localDocxDriver(context);
  const before = await status();
  const selector = '.document-body .office-page[data-document-page="3"] table[data-word-table]';
  await observe(selector);
  await evaluate(ui(selector)+'.scrollIntoView({block:"center"})');
  const state = root => evaluate(`(() => {
    const table = ${ui(root)};
    const cells = [...table.rows].flatMap(row=>[...row.cells]);
    const guide = cell => {
      const css = getComputedStyle(cell, '::after');
      return ['Top','Right','Bottom','Left'].filter(side=>
        css.content !== 'none' && css['border'+side+'Style']==='dashed' && parseFloat(css['border'+side+'Width'])>0);
    };
    return {
      size: [table.offsetWidth,table.offsetHeight],
      rows: table.rows.length,
      cells: cells.length,
      fills: [...new Set([table,...cells].map(cell=>getComputedStyle(cell).backgroundColor))],
      borders: [getComputedStyle(table).borderTopStyle,getComputedStyle(table).borderBottomStyle],
      guides: cells.map(guide),
      spans: cells.filter(cell=>cell.colSpan>1 || cell.rowSpan>1).map(cell=>[cell.colSpan,cell.rowSpan]),
      marked: cells.filter(cell=>cell.hasAttribute('data-word-grid-edges')).length,
    };
  })()`);
  await mouseClick('.document-ribbon:not([hidden]) [role=tab][aria-label="视图"]');
  await clickWordRibbon(context,'button[aria-label="表格网格线"][aria-pressed="true"]');
  const plain = await state(selector);
  assert.equal(plain.rows, 9);
  assert.equal(plain.cells, table.rows.flatMap(row=>row.cells).filter(cell=>cell.verticalMerge!=='continue').length);
  assert.ok(table.rows.every(row=>row.cells.every(cell=>!cell.shading?.fill)));
  assert.deepEqual(plain.fills, ['rgba(0, 0, 0, 0)']);
  assert.deepEqual(plain.borders, ['solid','solid']);
  assert.equal(plain.guides.flat().length, 0);
  assert.deepEqual(plain.spans, [[1,2],[2,1]]);
  await mouseClick('.document-ribbon:not([hidden]) [role=tab][aria-label="视图"]');
  const toggle = () => clickWordRibbon(context,'button[aria-label="表格网格线"]');
  await toggle();
  const guides = await until(async()=>{
    const current=await state(selector);
    return current.guides.flat().length && current;
  }, 'Dashed guides on unpainted table edges');
  assert.deepEqual(guides.size,plain.size);
  assert.deepEqual(guides.borders,plain.borders);
  assert.deepEqual(guides.fills,plain.fills);
  assert.deepEqual(guides.guides[0], ['Right','Bottom','Left']);
  assert.deepEqual(guides.guides.at(-1), ['Right']);
  await shot('docx-handover-S3-grid');
  await mouseClick('.office-file-menu');await observe('[role=menuitem][aria-label="打印预览"]');
  await mouseClick('[role=menuitem][aria-label="打印预览"]');
  const preview = 'dialog.word-print-preview[open] .word-print-sheets .word-print-paper[data-word-print-page="3"] table';
  await observe(preview);
  await evaluate(ui(preview)+'.scrollIntoView({block:"center"})');
  const print=await state(preview);
  assert.equal(print.marked,0);
  assert.equal(print.guides.flat().length,0);
  for(const key of ['rows','cells','fills','borders','spans']) assert.deepEqual(print[key],plain[key]);
  await shot('docx-handover-S3-grid-print');
  await press('Escape','Escape',27);
  await until(()=>evaluate('!document.querySelector("dialog.word-print-preview[open]")'),'Print preview closed');
  await toggle();
  await until(async()=>(await state(selector)).guides.flat().length===0,'Table guides removed');
  assert.deepEqual(await state(selector),plain);
  const after=await status();
  assert.deepEqual([after.revision,after.dirty,after.cursor],[before.revision,before.dirty,before.cursor]);
  return {plain,guides,print};
}

// The optional EXTERNAL A input is read once, into a fresh file-tree copy. Use
// separate runs for each caller. Neither the fixture nor A is ever a save target.
export async function checkDocxHandover(context) {
  const { activeDocument, host, workspace, project, resize, saveDocument, reopenSavedOffice, shot, passed, toggleMax, mouseClick } = context;
  const { scenario, select, roundtrip, record, observe, word } = localDocxDriver(context);
  const [name] = handoverFixtures;
  const path = join(project,name);
  const final = process.env.MOKREW_DOCX_HANDOVER_FINAL;
  const source = final || process.env.MOKREW_DOCX_HANDOVER_A;
  const caller = process.env.MOKREW_DOCX_HANDOVER_CALLER ?? 'editor';
  assert.ok(['agent','editor'].includes(caller));
  const initial = readFileSync(source || path);
  if (source) writeFileSync(path,initial);
  await resize(1720,1000);
  await scenario(name);
  let id = await activeDocument();
  const evidence = {caller, input:digest(initial), fromExternal:Boolean(source), stages:[]};
  async function invoke(name,params) {
    let result = await host.runtime.dispatch('tool.invoke',{workspace:workspace.id,name,input:{id,...params}});
    if (result.detailResource) result = JSON.parse(host.runtime.resources.bytes(result.detailResource).toString());
    assert.equal(result.ok,true);
    return JSON.parse(result.text);
  }
  async function read(word) {
    const reply = await invoke('document_read',{word});
    assert.deepEqual(reply.source,{kind:'session',id,revision:reply.document.revision});
    return {revision:reply.source.revision, block:reply.content.word};
  }
  async function inspect(stage, expected) {
    // Four paragraphs have the same prefix. Only the one immediately after
    // the standalone heading is in scope. Resolve IDs afresh after a reopen.
    const {block:body,revision} = await read({scope:'body',limit:100});
    const matches = body.items.filter(b=>b.preview?.startsWith(prefix));
    assert.equal(matches.length,4);
    const candidates = matches.filter(b=>body.items[body.items.indexOf(b)-1]?.preview===title);
    assert.equal(candidates.length,1);
    const paragraphId = candidates[0].id;
    for (const b of matches) {
      const {block:p,revision:seen} = await read({scope:'paragraph',id:b.id});
      assert.equal(seen,revision);
      assert.ok(p.text.startsWith(prefix));
      assert.ok(bold(p).length && bold(p).every(flag=>flag===(expected && b.id===paragraphId)), b.id);
      assert.ok(p.runs[0].bold);
      assert.ok(!p.runs.at(-1).bold);
    }
    const {block:table} = await read({scope:'table',id:body.items.find(b=>b.type==='table').id});
    const row = table.items.find(row=>row.cells[0]?.firstBlock?.preview==='NB-001');
    assert.ok(row);
    const cell = (await read({scope:'paragraph',id:row.cells[1].firstBlock.id})).block;
    assert.equal(cell.text,source?'北岸WM08A':'北岸');
    if (final) {
      assert.deepEqual(cell.runs.map(run=>[run.text,!!run.underline]),[['北岸',false],['WM08A',true]]);
      evidence.cell = cell.runs.map(run=>({text:run.text,underline:run.underlineStyle}));
    }
    evidence.stages.push({stage,revision,paragraphId,matchingIds:matches.map(b=>b.id),bold:expected});
    return {paragraphId,revision};
  }
  if (final) {
    await inspect('S3',true);
    const order = [];
    let offset = 0;
    do {
      const {block} = await read({scope:'readingOrder',offset,limit:100});
      order.push(...block.items);
      offset = block.nextOffset;
    } while (offset !== undefined);
    assert.ok(order.some(o=>o.role==='noteref' && o.noteId==='0'));
    assert.ok(order.some(o=>o.storyId==='word:story:footnote:0' && o.backlink));
    const w = await word();
    assert.equal(w.footnotes.length,1);
    assert.equal(w.footnotes[0].id,'0');
    assert.match(w.footnotes[0].text,/Fixture note 01 records the source calibration window/);
    assert.equal(w.blocks.find(b=>b.type==='table').rows.length,9);
    assert.equal(w.blocks.filter(b=>b.type==='image').length,1);
    assert.equal(w.blocks.filter(b=>b.runs?.some(r=>r.math||r.equation)).length,1);
    assert.deepEqual(w.fields.map(f=>[f.instruction,f.result]),[['SEQ Figure','1'],['PAGE','1']]);
    const {evaluate,ui,until} = context;
    const pages = await until(async()=>{
      const n = await evaluate("document.querySelectorAll('.document-body .office-page').length");
      return n>=6 && n;
    }, 'six pages separated by hard breaks');
    evidence.pages = [];
    for (let i=1; i<=pages; i++) {
      const page = '.document-body .office-page[data-document-page="'+i+'"]';
      await observe(page);
      await evaluate(ui(page)+'.scrollIntoView({block:"center"})');
      await observe(page+' p[data-paragraph]');
      await evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
      const note = await evaluate(ui(page)+'.querySelector(".word-page-notes")?.textContent||""');
      evidence.pages.push({page:i,note});
      await shot('docx-handover-S3-page-'+i);
      if (note.includes('source calibration window')) {
        const body = ui(page+' .word-page-notes');
        await evaluate(body+'.scrollIntoView({block:"center"})');
        await until(()=>evaluate(`(()=>{
          const box=${body}.getBoundingClientRect();
          return box.top>0 && box.bottom<innerHeight && box.height>0;
        })()`), 'footnote body in viewport');
        await shot('docx-handover-S3-footnote');
      }
    }
    assert.ok(evidence.pages.some(p=>p.note.includes('source calibration window')));
    evidence.table=await inspectS3Table(context,w.blocks.find(b=>b.type==='table'));
    assert.deepEqual(readFileSync(path),initial);
    assert.deepEqual(readFileSync(final),initial);
    record('docx-handover-S3',null,evidence);
    passed('DOCX-D008-final-anchored-bold-table-zero-footnote');
    await toggleMax(false);
    await resize(1280,900);
    return;
  }
  const {paragraphId,revision} = await inspect('opened',false);
  const selector = '.document-body p[data-paragraph='+JSON.stringify(paragraphId)+']';
  await observe(selector);
  await shot('docx-handover-open');
  if (caller==='agent') {
    await invoke('document_edit',{revision,command:{kind:'word.setRunFormat',paragraphId,startOffset,endOffset,format:{bold:true}}});
  } else {
    await mouseClick('.document-ribbon:not([hidden]) [data-office-tab="home"]');
    assert.equal(await select(selector,selector,startOffset,endOffset),target);
    await clickWordRibbon(context,'button[data-office-command-id="Bold"]');
  }
  const before = w=>w.blocks.find(b=>b.id===paragraphId)?.runs.some(r=>r.text.startsWith(target) && !r.bold);
  const after = w=>w.blocks.find(b=>b.id===paragraphId)?.runs.filter(r=>r.bold).map(r=>r.text).join('').startsWith(prefix);
  await context.until(async()=>after(await word()), 'bold anchored text');
  assert.equal((await inspect('unsaved',true)).revision,revision+1);
  assert.deepEqual(readFileSync(path),initial);
  await roundtrip(before,after);
  await inspect('redo',true);
  await saveDocument();
  const saved = readFileSync(path);
  const input = unzipSync(initial), output = unzipSync(saved);
  // Some writers emit empty directory entries. They are ZIP metadata, not OPC parts.
  const parts = pack => Object.keys(pack).filter(k=>!k.endsWith('/') || pack[k].length).sort();
  evidence.omittedDirectories = Object.keys(input).filter(k=>k.endsWith('/') && !output[k]);
  assert.deepEqual(parts(output),parts(input));
  evidence.changed = parts(output).filter(key=>!Buffer.from(output[key]).equals(input[key]));
  assert.deepEqual(evidence.changed,['word/document.xml']);
  evidence.output = digest(saved);
  if (source) assert.equal(digest(readFileSync(source)),evidence.input);
  const old = id;
  await reopenSavedOffice(name,selector);
  id = await activeDocument();
  assert.notEqual(old,id);
  await inspect('reopen',true);
  await shot('docx-handover-reopened');
  record('docx-handover',name,evidence);
  passed('DOCX-D008-anchored-bold-'+caller);
  await toggleMax(false);
  await resize(1280,900);
}
