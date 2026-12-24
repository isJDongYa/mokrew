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
// Candidate-only diagnostics. Keep observation and extra control changes out of
// the paired renderPrint timings. Chromium node identities live in the driver.
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { existsSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

export async function verifySlidePrintReuse(b) {
  assert.equal(process.env.MOKREW_UI_PROBE, 'after');
  assert.equal(b.key, 'P103');
  const { call, click, context: { valueOf, mousePoint }, evaluate, frames, run, shown, ui, until } = b;
  const modal = '.office-slide-print-preview[open]';
  const viewport = modal + ' .office-print-sheets';
  const papers = viewport + ' > .office-slide-print-paper';
  const control = label => modal + ' [aria-label="' + label + '"]';
  const set = (label, value) => valueOf(control(label), value);
  const change = layout => set('打印内容', layout);
  const range = value => set('选择要打印的幻灯片', value);
  const include = () => click(control('打印隐藏幻灯片'));
  const open = async () => {
    await click('.document-reading-controls button[aria-label="打印预览"]');
    await shown(control('打印内容'));
    await change('slides');
  };
  const close = async () => {
    await click(control('关闭'));
    await until(() => evaluate('!' + ui('.office-slide-print-preview')), 'preview removed');
  };
  const headings = ['Layout color mapping', 'Local placeholder position', 'Master strip hidden',
    'Sunset palette', 'Local background', 'Master paper fallback'];
  const visible = [1,2,3,5,6], all = [1,2,3,4,5,6];
  const evidence = run.printReuse = [];
  const sheets = async (label, expected, indexes = expected.map((_, i) => i+1)) => {
    await frames();
    const { root } = await call('DOM.getDocument', { depth: 0 });
    const { nodeIds } = await call('DOM.querySelectorAll', { nodeId: root.nodeId, selector: papers });
    const ids = await Promise.all(nodeIds.map(async nodeId => (await call('DOM.describeNode', { nodeId })).node.backendNodeId));
    const rows = await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(papers)}), node => ({
      index:Number(node.dataset.slidePrintPaper), source:Number(node.dataset.printSourceSlide),
      id:node.dataset.slideId, color:node.dataset.slidePrintColor, filter:getComputedStyle(node).filter,
      background:getComputedStyle(node).backgroundColor, hidden:node.hidden, text:node.textContent,
      position:node.getBoundingClientRect().top, bitmap:!!node.querySelector('img[data-slide-layout-hash]')
    }))`);
    assert.equal(ids.length, rows.length);
    assert.equal(new Set(ids).size, rows.length);
    rows.forEach((row,i) => { row.backend = ids[i] });
    evidence.push({ label, rows, top: await evaluate(ui(viewport)+'.scrollTop') });
    assert.deepEqual(rows.map(row => row.source), expected, label+' source order');
    assert.deepEqual(rows.map(row => row.index), indexes, label+' paper order');
    for (const row of rows) {
      assert.ok(row.backend > 0);
      assert.equal(row.id, b.initial.slides[row.source-1].id);
      assert.ok(row.text.includes(headings[row.source-1]),label+' source title '+row.source);
      assert.equal(row.bitmap, false);
    }
    return rows;
  };
  function identities(old, rows, retained) {
    const prior = new Map(old.map(row => [row.source, row.backend]));
    for (const row of rows) {
      if (retained.includes(row.source)) assert.equal(row.backend, prior.get(row.source),'preserved paper '+row.source);
      else assert.ok(!old.some(prev => prev.backend === row.backend),'fresh paper '+row.source);
    }
  }
  const layoutRows = () => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(papers)}), node => ({
    layout:node.dataset.slidePrintLayout, source:Number(node.dataset.printSourceSlide),
    slots:[...node.querySelectorAll('[data-print-source-slide]')].map(t=>Number(t.dataset.printSourceSlide)),
    fields:[...node.querySelectorAll(':scope > .slide-shape [data-slide-field="slidenum"]')].map(t=>t.textContent),
    text:node.textContent
  }))`);
  await open();
  const first = await sheets('initial',visible);
  const pointer = await mousePoint(viewport);
  await call('Input.dispatchMouseEvent',{type:'mouseWheel',...pointer,deltaX:0,deltaY:220});
  await until(() => evaluate(ui(viewport)+'.scrollTop>0'), 'preview scrolled');
  await frames();
  const top = await evaluate(ui(viewport)+'.scrollTop');
  await include();
  const full = await sheets('with hidden',all);
  identities(first,full,visible);
  assert.equal(await evaluate(ui(viewport)+'.scrollTop'),top,'unchanged visible scroll anchor');
  await include();
  const filtered = await sheets('without hidden',visible);
  identities(full,filtered,visible);
  await range('5,2,4–5');
  const selected = await sheets('range with repeated source', [2,5]);
  identities(filtered,selected,[2,5]);
  await include();
  const three = await sheets('hidden in range',[2,4,5]);
  identities(selected,three,[2,5]);
  assert.notEqual(three[1].backend,full[3].backend,'removed sheet was not retained');
  await set('纸面查看方式','single');
  await click(control('下一张纸'));
  const single = await sheets('second paper only',[2,4,5]);
  assert.deepEqual(single.map(row=>row.hidden),[true,false,true]);
  identities(three,single,[2,4,5]);
  // A single-view export must still contain every planned sheet in source
  // order. Verify its actual raster against the full six-page reference.
  const name = b.name.replace(/\.pptx$/u,'.pdf');
  const raster = (pdf,n) => b.sha(execFileSync('pdftoppm',['-f',String(n),'-l',String(n),'-singlefile','-r','24',pdf]));
  const reference = join(process.env.MOKREW_UI_OUTPUT,'slides-hidden',name);
  const pdfs=run.printReusePdfs=[];
  const exportRange = async (label, sources) => {
    const dir = join(process.env.MOKREW_UI_OUTPUT,label);
    const path = join(dir,name);
    mkdirSync(dir);
    await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:dir});
    try {
      await click(control('导出 PDF'));
      await until(()=>existsSync(path)&&readFileSync(path).subarray(-32).includes(Buffer.from('%%EOF')),label+' PDF');
    } finally { await call('Page.setDownloadBehavior',{behavior:'default'}) }
    const info=execFileSync('pdfinfo',[path],{encoding:'utf8'});
    assert.equal(Number(/^Pages:\s+(\d+)$/mu.exec(info)?.[1]),sources.length);
    const pixels = sources.map((_,i)=>raster(path,i+1));
    const expected = sources.map(n=>raster(reference,n));
    const record = {label,sources,sha256:b.sha(readFileSync(path)),pixels,expected};
    pdfs.push(record);
    return record;
  };
  run.filteredPdf = await exportRange('filtered-single',[2,4,5]);
  await range('2–6');
  const reset = await sheets('range resets single view',[2,3,4,5,6]);
  identities(single,reset,[2,4,5]);
  assert.deepEqual(reset.map(row=>row.hidden),[false,true,true,true,true]);
  await set('纸面查看方式','continuous');
  await range('');
  const continuous = await sheets('continuous',all);
  assert.ok(continuous.every(row=>!row.hidden));
  identities(reset,continuous,[2,3,4,5,6]);
  await exportRange('continuous-after-filter',all);
  let prior = continuous;
  for (const [token,filter] of [['gray','grayscale(1)'],['bw','grayscale(1) contrast(2)'],['clr','none']]) {
    await set('打印颜色',token);
    const rows = await sheets(token,all);
    identities(prior,rows,[]);
    assert.ok(rows.every(row=>row.color===token&&row.filter===filter));
    prior = rows;
  }
  await click(control('打印幻灯片背景'));
  const white = await sheets('white',all);
  identities(prior,white,[]);
  assert.ok(white.every(row=>row.background==='rgb(255, 255, 255)'));
  await click(control('打印幻灯片背景'));
  const restored = await sheets('restored backgrounds',all);
  identities(white,restored,[]);
  assert.deepEqual(restored.map(r=>r.background),full.map(r=>r.background));
  assert.ok(restored.some((r,i)=>r.background!==white[i].background));
  await set('手动双面打印','back');
  const backs = await sheets('backs in reverse order',[6,4,2],[6,4,2]);
  identities(restored,backs,[]);
  await set('手动双面打印','all');
  const both = await sheets('all sheets',all);
  identities(backs,both,[]);
  await range('6–2');
  assert.equal(await evaluate(ui(control('选择要打印的幻灯片'))+'.getAttribute("aria-invalid")'),'true');
  assert.equal(await evaluate(ui(control('导出 PDF'))+'.disabled'),true);
  await sheets('invalid range',[]);
  await range('');
  const valid = await sheets('after error',all);
  identities(both,valid,[]);
  await change('notes');
  const notes = await layoutRows();
  assert.deepEqual(notes.map(row=>row.source),all);
  assert.deepEqual(notes.map(row=>row.fields),all.map(n=>[String(n+6)]));
  assert.ok(notes.every(row=>row.layout==='notes'&&row.text.includes('Slide '+row.source+' briefing notes')));
  await change('handouts3');
  const handouts = await layoutRows();
  assert.deepEqual(handouts.map(row=>row.slots),[[1,2,3],[4,5,6]]);
  assert.deepEqual(handouts.map(row=>row.fields),[['1'],['2']]);
  run.printReuseFields = {notes,handouts};
  await change('slides');
  const back = await sheets('return to slides',all);
  identities(valid,back,[]);
  await click(control('打印批注'));
  const annotated = await sheets('comments enabled',all);
  identities(back,annotated,[]);
  await click(control('打印批注'));
  const clean = await sheets('comments disabled',all);
  identities(annotated,clean,[]);
  await click(control('使用引擎位图打印'));
  await click(control('使用引擎位图打印'));
  const vector = await sheets('cancel bitmap plan',all);
  identities(clean,vector,[]);
  await close();
  await open();
  const reopened = await sheets('new dialog',visible);
  identities(vector,reopened,[]);
  await close();
  await open();
  await include();
  await range('2,4,5');
  await change('notes');
  await change('slides');
  await frames();
  await exportRange('filtered-fresh',[2,4,5]);
  await set('纸面查看方式','single');
  await click(control('下一张纸'));
  await exportRange('filtered-fresh-single',[2,4,5]);
  await sheets('fresh inspected',[2,4,5]);
  await exportRange('filtered-fresh-inspected',[2,4,5]);
  await close();
  for(const {label,sources,pixels,expected} of pdfs) {
    for(const [i,n] of sources.entries()) assert.equal(pixels[i],expected[i],label+' paper source '+n);
  }
  run.checks.push('retained vector sheet identities, invalidation and cancellation, ordered single-view PDF pixels, notes and handout fields');
}
