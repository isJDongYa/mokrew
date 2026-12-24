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
import { copyFileSync, mkdirSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';

const name = 'pptx-42-notes-and-handout-masters.pptx';
export const pptxAuxiliaryMastersFixtures = [name];

export async function checkPptxAuxiliaryMastersDesktop(context) {
  const { openOffice, reopenSavedOffice, evaluate, until, hit, ui, valueOf, resize, shot,
    waitForForm, saveDocument, project, savedChecklistSamples, passed, call, mouseClick } = context;
  const g = pptxGuideDesktopDriver(context);
  const paper = kind => `.office-master-paper[data-master-canvas="${kind}"]`;
  const ph = (kind, role) => paper(kind) + ` .office-master-placeholder[data-placeholder-type="${role}"]`;
  const command = label => `button[aria-label="${label}"]:not(:disabled)`;
  const assertCanvas = async kind => {
    await until(() => evaluate(`(() => {
      const canvas = ${ui(paper(kind))};
      const size = canvas?.getBoundingClientRect();
      return size?.height > 20 && Math.abs(size.width / size.height - .75) < .015;
    })()`), kind + ' master opens an actual portrait canvas');
    for (const role of ['hdr', 'dt', 'ftr', 'sldNum']) {
      await until(() => evaluate(`Boolean(${ui(ph(kind, role))})`), kind + ' master ' + role + ' overlay');
    }
  };
  const assertText = (kind, contents) => until(() => evaluate(
    `Array.from(${ui(paper(kind))}?.querySelectorAll('.slide-shape') ?? []).some(shape =>
      shape.textContent.includes(${JSON.stringify(contents)}))`), 'rendered master text: ' + contents);
  const enter = async kind => {
    await hit('open master selection', '[role=tab][aria-label="视图"]');
    await hit('open ' + kind + ' editing view', command(kind === 'notes' ? '备注母版' : '讲义母版'));
    await assertCanvas(kind);
  };
  const close = () => hit('return to the slide from the master', command('关闭母版视图'));
  const assertLeft = x => until(() => evaluate(
    `Math.abs(parseFloat(${ui(ph('notes', 'hdr'))}?.style.left) - ${x / 6_858_000 * 100}) < .01`),
  'native notes header has the expected physical position');
  const counts = '.document-ribbon select[aria-label="每页幻灯片数"]';
  const assertHandout = count => until(() => evaluate(`(() => {
    const layout = ${ui(paper('handout') + ' .office-handout-master-layout')};
    return layout?.dataset.handoutCount === '${count}'
      && layout.querySelectorAll(':scope > .slide-surface').length === ${count}
      && layout.firstElementChild.textContent.includes('Layout color mapping');
  })()`), count + ' actual slide canvases in the handout');
  const edit = async () => {
    await hit('enter native presentation edit mode', 'button.document-mode[aria-label="编辑"]');
    await g.wait('button.document-mode[aria-label="只读"]:not([aria-busy])','paint the editable document and its navigation');
  };

  await resize(1536, 968);
  await openOffice(name, '.slide-surface[data-document-page="1"]');
  await edit();
  const model = await g.deck();
  const slide = model.slides[1];
  const drawing = slide.elements.find(item => item.type==='shape' && item.bounds?.width > 100000);
  assert.ok(drawing);
  const screen = '.document-body .slide-surface[data-document-page="2"]:not([hidden])';
  const selected = screen + ' [data-slide-shape=' + JSON.stringify(drawing.id) + ']';
  const goto = async () => {
    const row = '.office-nav button[data-slide-number="2"]';
    await g.wait(row,'show the second native thumbnail in the editor');
    await evaluate(ui(row) + '.scrollIntoView({block:"nearest"})');
    await g.nextFrame();
    await mouseClick(row);
  };
  await goto();
  await hit('select an actual drawing in the ordinary slide', selected);
  await evaluate(ui(selected) + '.focus({preventScroll:true})');
  await g.wait(selected+'.office-active-object','select the native drawing before switching master views');
  const viewport = () => evaluate(`(() => {
    const body = ${ui('.document-body')};
    const frame = body.getBoundingClientRect(), slide = ${ui(screen)}?.getBoundingClientRect();
    if (!slide) return;
    const x = frame.left+body.clientLeft+body.clientWidth/2;
    const y = frame.top+body.clientTop+body.clientHeight/2;
    return {x,y,left:(x-slide.left)/slide.width,top:(y-slide.top)/slide.height,width:slide.width,height:slide.height,
      scrollX:body.scrollLeft,scrollY:body.scrollTop};
  })()`);
  await valueOf('.slide-status-tools input[data-zoom]','180%');
  const enlarged = await until(async () => {
    const position = await viewport();
    return position?.width>1900 && position;
  },'zoom the ordinary slide before opening its masters');
  await call('Input.dispatchMouseEvent',{type:'mouseWheel',x:enlarged.x,y:enlarged.y,deltaX:122,deltaY:82});
  const start = await until(async () => {
    const current = await viewport();
    return Math.abs(current.scrollX-enlarged.scrollX)>20 && Math.abs(current.scrollY-enlarged.scrollY)>20 && current;
  },'pan the ordinary slide away from the initial point on both axes');
  const restored = {};
  async function assertNormalVision(kind) {
    await g.wait(selected+'.office-active-object','restore the ordinary slide selection after closing '+kind);
    await until(() => evaluate('document.activeElement === ' + ui(selected)), 'return keyboard focus to the ordinary drawing after closing '+kind);
    restored[kind] = await until(async () => {
      const now = await viewport();
      const dx = (now.left-start.left)*now.width, dy = (now.top-start.top)*now.height;
      return Math.abs(dx)<=2 && Math.abs(dy)<=2 && Math.abs(now.width-start.width)<=1 && {dx,dy};
    },'restore the zoom and both axes of the ordinary canvas after closing '+kind);
  }

  await enter('notes');
  await assertText('notes', 'Inspection reference');
  await assertText('notes', 'Field operations · Notes');
  await assertLeft(635_000);
  await hit('select the notes header placeholder', ph('notes', 'hdr'));
  await hit('edit native placeholder coordinates', command('移动占位符'));
  const coordinate = '.form-popover input[aria-label="左（pt）"]';
  await evaluate(`(() => {
    const number = ${ui(coordinate)}; number.value = '80'; number.form.requestSubmit();
  })()`);
  await waitForForm();
  await assertLeft(1_016_000);
  await g.history('撤销');
  await assertLeft(635_000);
  await g.history('重做');
  await assertLeft(1_016_000);
  await shot('checklist-pptx-42-notes-master-header-moved');
  await close();
  await assertNormalVision('notes');
  await shot('pptx-013-returned-view-after-notes-master');
  await enter('handout');
  await assertText('handout', 'Harbor inspection');
  await assertText('handout', 'Field operations · Handout');
  await assertHandout(3);
  await valueOf(counts, '4');
  await assertHandout(4);
  await g.history('撤销');
  await assertHandout(3);
  await g.history('重做');
  await assertHandout(4);
  await shot('checklist-pptx-42-handout-four-slides');
  await close();
  await assertNormalVision('handout');
  await g.tab('视图');
  await g.tool('幻灯片母版');
  const layout = '.office-master-nav [data-master-kind="layout"][data-master-part=' + JSON.stringify(slide.layout.partPath) + ']';
  await g.wait(layout,'locate the ordinary slide layout in the native master hierarchy');
  await mouseClick(layout);
  await g.wait('.office-master-paper[aria-label="版式画布"]','show the native layout behind the ordinary slide');
  await close();
  await assertNormalVision('layout');
  await saveDocument();
  const stored = unzipSync(readFileSync(join(project, name)));
  assert.match(Buffer.from(stored['ppt/notesMasters/notesMaster1.xml']).toString(), /<a:off x="1016000" y="405000"/u);
  assert.match(Buffer.from(stored['ppt/presProps.xml']).toString(), /<p:prnPr prnWhat="handouts4"/u);
  await reopenSavedOffice(name, '.slide-surface[data-document-page="1"]');
  await edit();
  await enter('notes');
  await assertLeft(1_016_000);
  await close();
  await enter('handout');
  await assertHandout(4);
  await close();
  await goto();
  await g.wait(screen,'restore the saved ordinary slide for playback');
  await g.present();
  const stage = '.office-slideshow[open] .office-slideshow-viewport .slide-surface[data-slide-id=' + JSON.stringify(slide.id) + ']';
  await g.wait(stage,'show the original slide after saving both auxiliary masters');
  await shot('pptx-013-ordinary-slide-after-master-edits');
  await g.cancel();
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, name), join(savedChecklistSamples, 'pptx-42-auxiliary-masters-desktop-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples,'pptx-013-master-viewport-proof.json'),JSON.stringify({slide:slide.id,drawing:drawing.id,start,restored},null,2)+'\n');
  }
  passed('PPTX-E075', 'PPTX-E076', 'PPTX-E346');
  passed('PPTX-013 notes and handout masters restore editor selection, focus and view after real writes');
}
export async function checkPptxMasterVisibilityDesktop(context) {
  const { activeDocument, host, hit, resize, until, ui, evaluate, passed, project, saveDocument, reopenSavedOffice, savedChecklistSamples } = context;
  const g = pptxGuideDesktopDriver(context);
  const roles = { hdr: '页眉', ftr: '页脚', dt: '日期', sldNum: '页码', sldImg: '幻灯片图像', body: '正文' };
  const collection = (deck, section) => deck[section + 'Masters'][0];
  const drawings = master => master.elements.filter(e => e.placeholder && roles[e.placeholder.type]);
  const state = master => Object.fromEntries(drawings(master).map(e =>
    [e.placeholder.type, !e.hidden && master.headerFooter[e.placeholder.type] !== false]));
  const snapshot = deck => ['handout','notes'].map(kind => {
    const master = collection(deck,kind);
    return [kind, state(master), drawings(master).map(e=>[e.id,e.text,e.bounds])];
  });
  const surface = '.document-body .slide-surface[data-document-page="1"]';
  const file = join(project,name);
  const original = unzipSync(readFileSync(file));
  await resize(1720,1024);
  await g.open(name);
  const normal = await g.deck();
  const log = [];
  const enter = async kind => {
    await g.tab('视图');
    await g.tool(kind === 'notes' ? '备注母版' : '讲义母版');
    await g.wait('.office-master-paper[data-master-canvas="'+kind+'"]','open ' + kind);
  };
  const leave = async () => {
    await g.tool('关闭母版视图');
    await g.wait(surface, 'return to the primary page');
    await g.nextFrame();
  };
  const check = async (kind, expected) => {
    await until(async () => JSON.stringify(snapshot(await g.deck())) === JSON.stringify(expected), 'master AST visible roles');
    const part = collection(await g.deck(), kind);
    const flags = state(part);
    await g.nextFrame();
    for (const item of drawings(part)) {
      const role = item.placeholder.type;
      const control = '.document-ribbon:not([hidden]) button[aria-label="' + roles[role] + '"]';
      const overlay = '.office-master-paper[data-master-canvas="'+kind+'"] [data-placeholder-type="'+role+'"]';
      await until(() => evaluate(ui(control)+'?.ariaPressed === "' + flags[role] + '" && Boolean(' + ui(overlay) + ')===' + flags[role]), kind + ' ' + role + ' checkbox and overlay');
      const read = await host.runtime.dispatch('document.preview', { id: await activeDocument(), view:'pptx-agent-ast',
        selector:{ scope:'auxiliary-master', masterPartPath:part.partPath, shapeId:item.id } });
      assert.equal(read.content.pptx.shape.visible, flags[role]);
    }
  };
  const change = async (kind, role, visible) => {
    const start = await g.status();
    const before = snapshot(await g.deck()), expected = structuredClone(before);
    const group = expected.find(row => row[0] === kind);
    assert.equal(group[1][role], !visible);
    group[1][role] = visible;
    await g.tool(roles[role]);
    await check(kind, expected);
    assert.equal((await g.status()).cursor, start.cursor + 1);
    await g.history('撤销');
    await check(kind,before);
    await g.history('重做');
    await check(kind,expected);
    log.push({ kind, role, visible, expected: expected.map(([name,values]) => [name,values]) });
  };
  const cold = async tag => {
    const edited = await g.deck();
    await leave();
    await saveDocument();
    const saved = unzipSync(readFileSync(file));
    const changed = Object.keys(original).filter(n=>!Buffer.from(original[n]).equals(Buffer.from(saved[n])));
    assert.ok(changed.every(n=>/ppt\/(notesMasters|handoutMasters)\//u.test(n)), JSON.stringify(changed));
    await reopenSavedOffice(name,surface);
    await g.edit();
    const deck = await g.deck();
    assert.deepEqual(snapshot(deck), snapshot(edited));
    assert.deepEqual(deck.slides.map(s=>[s.id,s.notes.text,s.elements.map(e=>e.text)]),
      normal.slides.map(s=>[s.id,s.notes.text,s.elements.map(e=>e.text)]));
    if (savedChecklistSamples) {
      copyFileSync(file, join(savedChecklistSamples,tag+'.pptx'));
      writeFileSync(join(savedChecklistSamples,'master-switches.json'),JSON.stringify(log));
    }
  };
  const all = ['hdr','ftr','dt','sldNum'];
  for (const [kind,fields] of [['handout',all],['notes',[...all,'sldImg','body']]]) {
    await enter(kind);
    for (const field of fields) await change(kind,field,false);
    await cold('hidden-'+kind);
    await enter(kind);
    await check(kind,snapshot(await g.deck()));
    for (const field of [...fields].reverse()) await change(kind,field,true);
    await cold('shown-'+kind);
    assert.deepEqual(snapshot(await g.deck()),snapshot(normal));
  }
  passed('U-K24 U-K25 U-K26 U-K27 U-K29 U-K30');
}
export async function checkPptxMasterPaperDesktop(context) {
  const { hit, evaluate, resize, ui, until, valueOf, saveDocument, reopenSavedOffice, passed, project, savedChecklistSamples } = context;
  const g = pptxGuideDesktopDriver(context);
  const slide = '.document-body .slide-surface[data-document-page="1"]';
  const field = label => '.document-ribbon:not([hidden]) select[aria-label="' + label + '"]';
  const paper = kind => '.office-master-paper[data-master-canvas="' + kind + '"]';
  const preview = '.office-slide-print-preview[open]';
  const sample = join(project, name);
  await resize(1710, 990);
  await g.open(name);
  const source = await g.deck();
  const log = [];
  const summary = d => [d.notesSize, d.slideSize, d.printProperties.printWhat,
    d.slides.map(s => [s.id,s.master.partPath,s.layout.partPath,s.elements.map(e => e.id)]),
    d.notesMasters[0].elements.map(e=>[e.id,e.bounds]),d.handoutMasters[0].elements.map(e=>[e.id,e.bounds]),
    d.handoutMasters[0].printLayout.order ?? 'row'];
  const enter = async kind => {
    await g.tab('视图');
    await g.tool(kind === 'notes' ? '备注母版' : '讲义母版');
    await g.wait(paper(kind), kind + ' editing canvas');
  };
  const leave = async () => {
    await g.tool('关闭母版视图');
    await g.wait(slide, 'ordinary page');
    await g.nextFrame();
  };
  const change = async (label, act, check) => {
    const before = summary(await g.deck()), start = await g.status();
    await act();
    await until(async () => (await g.status()).cursor === start.cursor + 1, label + ' changes once');
    await g.nextFrame();
    const d = await g.deck(), adjusted = summary(d);
    await check(d);
    assert.deepEqual(adjusted[3], summary(source)[3]);
    for (const [action,expected] of [['撤销',before],['重做',adjusted]]) {
      await g.history(action);
      await until(async () => JSON.stringify(summary(await g.deck()))===JSON.stringify(expected), label + ' ' + action);
      await g.nextFrame();
    }
    log.push([label,adjusted.slice(0,3)]);
  };
  const save = async tag => {
    const current = summary(await g.deck());
    await leave();
    await saveDocument();
    await reopenSavedOffice(name,slide);
    assert.deepEqual(summary(await g.deck()),current);
    if (savedChecklistSamples) {
      copyFileSync(sample,join(savedChecklistSamples,tag+'.pptx'));
      writeFileSync(join(savedChecklistSamples,'master-paper.json'),JSON.stringify(log));
    }
  };
  const thumb = paper('handout') + ' .office-handout-master-layout';
  await enter('handout');
  for (const count of [1,2,3,4,6,9]) {
    await change('handouts'+count, () => valueOf(field('每页幻灯片数'), String(count)), async d => {
      assert.equal(d.printProperties.printWhat,'handouts'+count);
      assert.equal(d.handoutMasters[0].printLayout.count, count);
      assert.deepEqual(d.slides,source.slides);
      const slots = await evaluate(`[...${ui(thumb)}.querySelectorAll(':scope > .slide-surface')].map(s=>{
        const b=s.getBoundingClientRect(), frame=s.parentElement.getBoundingClientRect();
        return [s.textContent,b.width,b.height,b.left>=frame.left-1&&b.right<=frame.right+1&&b.top>=frame.top-1&&b.bottom<=frame.bottom+1];
      })`);
      assert.equal(slots.length, Math.min(count,d.slides.filter(s=>!s.hidden).length));
      assert.ok(slots.every(s=>s[1]>5 && s[2]>5 && s[3]), JSON.stringify(slots).slice(0,300));
      assert.ok(slots[0][0].includes('Layout color mapping'));
    });
    await save('master-layout-'+count);
    await g.edit();
    await enter('handout');
  }
  const orderLabel = '讲义排列顺序';
  const checkOrder = async (grid,order) => {
    const positions = await evaluate(`[...${ui(grid)}.querySelectorAll(':scope > .slide-surface')].map(s=>{
      const {left,top}=s.getBoundingClientRect();
      return {left,top};
    })`);
    assert.ok(positions.length >= 2);
    const [a,b] = positions;
    if (order === 'row') assert.ok(b.left > a.left && Math.abs(b.top-a.top)<1,JSON.stringify(positions));
    else assert.ok(b.top > a.top && Math.abs(b.left-a.left)<1,JSON.stringify(positions));
    return positions;
  };
  for (const order of ['column','row','column']) {
    await change('order-'+order, () => valueOf(field(orderLabel),order),async d => {
      assert.equal(d.printProperties.handoutOrder,order);
      assert.equal(d.handoutMasters[0].printLayout.order,order);
      assert.deepEqual(d.slides,source.slides);
      await checkOrder(thumb,order);
    });
    await save('master-order-'+order);
    await g.edit();
    await enter('handout');
    assert.equal(await evaluate(ui(field(orderLabel))+'.value'),order);
    log.push(['placements-'+order,await checkOrder(thumb,order)]);
  }
  const size = async (kind, landscape) => {
    const prior = await g.deck();
    const width = prior.notesSize.height, height = prior.notesSize.width;
    await change(kind+'-paper', () => valueOf(field('纸面方向'),landscape?'landscape':'portrait'), async d => {
      assert.deepEqual(d.notesSize,{ width,height });
      assert.deepEqual(d.slideSize,prior.slideSize);
      const canvas = await g.box(paper(kind));
      assert.ok(Math.abs(canvas.width / canvas.height - width / height)<.015);
    });
    const option = label => '.menu [role=menuitem][aria-label="'+label+'"]';
    const old = (await g.status()).revision;
    await g.tool('幻灯片大小');
    await hit('custom slide size', option('自定义幻灯片大小'));
    await g.wait('.form-popover input[aria-label="宽（厘米）"]','open custom size');
    await g.cancel();
    assert.equal((await g.status()).revision, old);
    for (const [label,x] of [['标准 4:3',9144000],['宽屏 16:9',12192000]]) {
      if ((await g.deck()).slideSize.width === x) continue;
      await change(kind+label, async () => {
        await g.tool('幻灯片大小');
        await hit('change slide size',option(label));
      },d=>{
        assert.deepEqual(d.notesSize,{width,height});
        assert.equal(d.slideSize.width,x);
        assert.equal(d.slideSize.height,6858000);
      });
    }
    await save('master-'+kind);
    await hit('printed paper', '.document-reading-controls button[aria-label="打印预览"]');
    await g.wait(preview,'preview reopened paper');
    const select = preview + ' select[aria-label="打印内容"]';
    await valueOf(select,kind==='notes'?'notes':'handouts9');
    await valueOf(preview+' input[aria-label="选择要打印的幻灯片"]','1–2');
    const sheets = preview + ' .office-slide-print-paper';
    const expected = kind==='notes' ? 2 : 1;
    await until(()=>evaluate('document.querySelectorAll('+JSON.stringify(sheets)+').length==='+expected),'limited print range');
    if (kind==='handout') {
      const grid=preview+' .office-handout-master-layout';
      const orderSelect=preview+' select[aria-label="'+orderLabel+'"]';
      assert.equal(await evaluate(ui(orderSelect)+'.value'),'column');
      log.push(['print-column',await checkOrder(grid,'column')]);
      await valueOf(orderSelect,'row');
      log.push(['print-row',await checkOrder(grid,'row')]);
      assert.equal((await g.deck()).printProperties.handoutOrder,'column');
    }
    const box = await g.box(sheets);
    assert.ok(Math.abs(box.width/box.height-width/height)<.015,JSON.stringify(box));
    await hit('exit print',preview+' button[aria-label="关闭"]');
    await g.edit();
  };
  await size('handout',true);
  await enter('notes');
  await size('notes',false);
  passed('U-K16 U-K18–23 U-K28 PC-040 PC-041');
}
export async function checkPptxMasterThemesDesktop(context) {
  const { hit, evaluate, resize, ui, until, saveDocument, reopenSavedOffice, passed, project, savedChecklistSamples, call } = context;
  const g = pptxGuideDesktopDriver(context);
  const slide = '.document-body .slide-surface[data-document-page="1"]';
  const master = kind => '.office-master-paper[data-master-canvas="' + kind + '"]';
  const all = d => [d.handoutMasters[0],d.notesMasters[0],...d.masters];
  const snapshot = d => all(d).map(m => {
    const t = m.theme;
    return [m.partPath,t.partPath,t.colorSchemeName,t.colors.accent1,t.fontSchemeName,t.fonts.majorLatin,t.formatSchemeName];
  });
  const sample = join(project,name);
  const original = unzipSync(readFileSync(sample));
  const log = [];
  await resize(1770,1000);
  await g.open(name);
  const source = await g.deck();
  const base = snapshot(source);
  assert.equal(base[0][1],base[1][1]);
  const refs = d=>d.slides.map(s=>[s.id,s.master.partPath,s.layout.partPath,s.elements.map(e=>[e.id,e.text])]);
  const selectors = [['颜色','colors',2],['字体','fonts',4],['效果','effects',6]];
  for (const [i,kind,label] of [[0,'handout','讲义母版'],[1,'notes','备注母版'],[2,'slide','幻灯片母版']]) {
    await g.tab('视图');
    await g.tool(label);
    await g.wait(master(kind),'open '+kind);
    const donor = base[i===2?3:2];
    for (const [action,type,field] of (i===2 ? [['主题','theme',1]] : selectors)) {
      const before = snapshot(await g.deck()), start = await g.status();
      const menu = '.office-master-schemes[data-scheme="'+type+'"]';
      const radio = menu+' [aria-checked=false]';
      const target = type==='theme'?menu+' [data-theme-part="'+donor[1]+'"]':radio;
      await g.tool(action);
      await g.wait(target,action+' alternative');
      assert.equal(await evaluate('document.querySelectorAll('+JSON.stringify(menu+' [aria-checked=true]')+').length'),1);
      const rect = await g.box(target);
      await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:rect.x+12,y:rect.y+14});
      await g.wait(master(kind)+' .office-master-preview','temporary scheme swatch');
      await g.wait(master(kind)+' .office-slide-theme-preview','render master from an unpublished design');
      await g.cancel();
      await until(()=>evaluate('!'+ui(menu)+' && !'+ui('.office-master-preview, .office-slide-theme-preview')),'discard preview');
      assert.equal((await g.status()).revision,start.revision);
      assert.deepEqual(snapshot(await g.deck()),before);
      await g.tool(action);
      await hit('switch '+action,target);
      await until(async () => (await g.status()).cursor===start.cursor+1, 'apply '+kind+' '+type);
      const after = snapshot(await g.deck());
      assert.deepEqual(after.filter((_,n)=>n!==i),before.filter((_,n)=>n!==i));
      assert.equal(after[i][field],donor[field],JSON.stringify(after[i]));
      if (i===0) assert.notEqual(after[0][1],after[1][1]);
      if (type!=='theme') for (const index of [2,4,6]) if(index!==field) assert.equal(after[i][index],before[i][index]);
      for (const [history,expected] of [['撤销',before],['重做',after]]) {
        await g.history(history);
        await until(async () => JSON.stringify(snapshot(await g.deck()))===JSON.stringify(expected), history+' '+type);
        await g.nextFrame();
      }
      log.push({kind,type,before,after});
    }
    await g.tool('关闭母版视图');
    await g.wait(slide,'restore selected slide');
    const expected = snapshot(await g.deck());
    assert.deepEqual(refs(await g.deck()),refs(source));
    await saveDocument();
    await reopenSavedOffice(name,slide);
    assert.deepEqual(snapshot(await g.deck()),expected);
    const entries = unzipSync(readFileSync(sample));
    const changed = Object.keys(original).filter(part => !entries[part] || !Buffer.from(original[part]).equals(entries[part]));
    assert.ok(!changed.some(part => /^ppt\/(?:slides|notesSlides|slideLayouts)\//u.test(part)),JSON.stringify(changed));
    if (i===0) assert.ok(!changed.some(part=>part===base[1][1] || part.startsWith('ppt/notesMasters/')),JSON.stringify(changed));
    if (savedChecklistSamples) {
      copyFileSync(sample,join(savedChecklistSamples,'theme-'+kind+'.pptx'));
      writeFileSync(join(savedChecklistSamples,'master-themes.json'),JSON.stringify({base,log,changed}));
    }
    await g.edit();
  }
  passed('U-K17 U-K31 U-K06 master scheme scopes, preview cancellation and isolation');
}
export async function checkPptxMasterBackgroundDesktop(context) {
  const { hit, evaluate, ui, until, resize, call, valueOf, passed, saveDocument, reopenSavedOffice, project, savedChecklistSamples } = context;
  const { loadImage, createCanvas } = await import('@napi-rs/canvas');
  const g = pptxGuideDesktopDriver(context);
  await resize(1790,1010);
  await g.open(name);
  const initial = await g.deck();
  const file = join(project,name);
  const original = unzipSync(readFileSync(file));
  const output = savedChecklistSamples ?? project;
  const design = '.office-master-nav [data-master-part=';
  const row = path => design+JSON.stringify(path)+']';
  const menu = label => '.menu [role^=menuitem][aria-label="'+label+'"]';
  const select = async path => {
    const selector = row(path);
    await evaluate(ui(selector)+'.scrollIntoView({block:"nearest"})');
    await g.nextFrame();
    const box = await g.box(selector);
    for (const type of ['mousePressed','mouseReleased']) {
      await call('Input.dispatchMouseEvent',{type,button:'right',buttons:type==='mousePressed'?2:0,
        x:box.x+10,y:box.y+box.height/2,clickCount:1});
    }
    await g.wait(menu('设置背景格式'),'open master context menu');
    await g.wait(selector+'[aria-current=page]','context targets correct master or layout');
  };
  const enabled = async (label,expected) => assert.equal(await evaluate('!'+ui(menu(label))+'.disabled'),expected,label);
  const state = d => d.slides.map(s=>[s.id,s.master.partPath,s.layout.partPath,s.backgroundOrigin,s.background?.fill?.color]);
  const unchanged = state(initial);
  const master = initial.slides[0].master.partPath;
  const layout = initial.slides[0].layout.partPath;
  const unused = initial.layouts.find(l=>l.master.partPath===master && !initial.slides.some(s=>s.layout.partPath===l.partPath));
  const log = [];
  await g.tab('视图');
  await g.tool('幻灯片母版');
  await g.wait(row(master),'master row');
  await select(master);
  await enabled('保留母版',true);
  await enabled('删除母版',false);
  await enabled('插入占位符',false);
  await g.cancel();
  await select(unused.partPath);
  await enabled('删除版式',true);
  await enabled('插入占位符',true);
  await enabled('保留母版',false);
  await hit('rename an unused layout',menu('重命名'));
  await g.wait('.form-popover input[aria-label="版式名称"]','rename via context menu');
  await g.cancel();
  const apply = async (path,color) => {
    await select(path);
    await enabled(path===master?'删除母版':'删除版式',false);
    const before = state(await g.deck());
    const start = await g.status();
    const form = '.form-popover[aria-label="设置背景格式"]';
    await hit('format the selected layer',menu('设置背景格式'));
    await g.wait(form,'background format form');
    await valueOf(form+' input[aria-label="背景颜色"]',color);
    await g.cancel();
    assert.equal((await g.status()).revision,start.revision);
    await g.tool('设置背景格式');
    await g.wait(form,'open from master ribbon');
    await valueOf(form+' input[aria-label="背景颜色"]',color);
    await hit('set background', form+' button[type=submit]');
    await until(async ()=>(await g.status()).cursor===start.cursor+1,'background AST history');
    const after = state(await g.deck());
    const changed = after.filter((s,i)=>s[4]!==before[i][4]);
    assert.ok(changed.length);
    assert.ok(changed.every(s=>s[4]===color.toUpperCase() && s[3]===(path===master?'master':'layout')));
    assert.deepEqual(after[4],unchanged[4]);
    for (const [action,expected] of [['撤销',before],['重做',after]]) {
      await g.history(action);
      await until(async()=>JSON.stringify(state(await g.deck()))===JSON.stringify(expected),action+path);
      await g.nextFrame();
    }
    log.push({path,before,after});
  };
  await apply(master,'#e4ecff');
  await apply(layout,'#b0dce8');
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:output});
  try {
    await g.tool('背景另存为图片');
    const png = await until(()=>readdirSync(output).find(s=>s.endsWith('-background.png')),'export isolated background');
    const img = await loadImage(readFileSync(join(output,png)));
    const canvas = createCanvas(img.width,img.height);
    const ctx = canvas.getContext('2d');
    ctx.drawImage(img,0,0);
    for (const n of [.1,.5,.9]) assert.deepEqual([...ctx.getImageData(img.width*n,img.height*n,1,1).data],[176,220,232,255]);
    log.push({png,width:img.width,height:img.height});
  } finally { await call('Page.setDownloadBehavior',{behavior:'default'}) }
  await g.tool('恢复继承背景');
  await until(async()=>state(await g.deck())[0][3]==='master','restore inherited master background');
  await g.history('撤销');
  await until(async()=>state(await g.deck())[0][4]==='#B0DCE8','restore previous layout color');
  await g.tool('关闭母版视图');
  await g.wait('.document-body .slide-surface[data-document-page="1"]','ordinary editing');
  const expected = state(await g.deck());
  await saveDocument();
  await reopenSavedOffice(name,'.document-body .slide-surface[data-document-page="1"]');
  assert.deepEqual(state(await g.deck()),expected);
  const result = unzipSync(readFileSync(file));
  const changed = Object.keys(result).filter(p=>!original[p]||!Buffer.from(original[p]).equals(result[p]));
  assert.deepEqual(changed.sort(),[master,layout].sort());
  if (savedChecklistSamples) {
    writeFileSync(join(output,'master-background.json'),JSON.stringify({log,changed}));
    copyFileSync(file,join(output,'master-background.pptx'));
  }
  passed('U-K05 U-K06 native master menu, inherited layout, PNG and direct overrides');
}
export async function checkPptxViewReturnDesktop(context) {
  const { hit, evaluate, ui, until, resize, passed, savedChecklistSamples } = context;
  const g = pptxGuideDesktopDriver(context);
  await resize(1770,1020);
  await g.open(name);
  const original = await g.status();
  const bytes = readFileSync(join(context.project,name));
  const originalDeck = await g.deck();
  const source = originalDeck.slides[1];
  const surface = n => '.office-center .document-body .slide-surface[data-document-page="'+n+'"]:not([hidden])';
  const thumb = n => '.office-nav [data-slide-number="'+n+'"]';
  const tool = name => '.document-ribbon:not([hidden]) button[aria-label="'+name+'"]';
  const notes = '.office-slide-notes-page[open]';
  const paper = notes+' [data-slide-print-layout=notes]';
  const inspector = '.office-properties:not([hidden])';
  const list = inspector+' .office-slide-selection-list';
  const reader = '.document-reading-controls:not([hidden])';
  const bar = '.slide-status-tools:not([hidden])';
  await hit('select the second slide',thumb(2));
  await g.wait(surface(2),'ordinary second page');
  await g.tab('视图');
  await g.tool('备注页');
  await g.wait(paper+' textarea','native notes body');
  const proof = await evaluate(`(() => {
    const paper = ${ui(paper)};
    const rect = e=>e.getBoundingClientRect().toJSON();
    return {size:rect(paper), fields:Array.from(paper.querySelectorAll(':scope > .slide-shape'),
      node => [node.dataset.slideShape,node.innerText.trim(),rect(node)]),
      note:paper.querySelector('textarea').value, body:rect(paper.querySelector('textarea')),
      thumbnail:rect(paper.querySelector('.slide-surface'))};
  })()`);
  assert.equal(proof.note,source.notes.text);
  assert.ok(proof.fields.some(f=>f[1].includes('Inspection reference')),JSON.stringify(proof));
  assert.ok(proof.fields.some(f=>f[1].includes('Field operations')));
  assert.ok(proof.fields.some(f=>f[1]==='2'),JSON.stringify(proof.fields));
  assert.ok(Math.abs(proof.size.width/proof.size.height-.75)<.01 && proof.thumbnail.top<proof.body.top);
  for (const box of [proof.body,proof.thumbnail]) assert.ok(box.left>=proof.size.left-1 && box.top>=proof.size.top-1
    && box.right<=proof.size.right+1 && box.bottom<=proof.size.bottom+1);
  await hit('leave notes page',notes+' button[aria-label="关闭"]');
  await g.wait(thumb(2)+'[aria-current=page]','restore ordinary page 2');
  const shape = source.elements.find(e=>e.type==='shape'&&e.bounds?.width>100000);
  const drawing = surface(2)+' [data-slide-shape="'+shape.id+'"]';
  await hit('select native drawing for pane toggles',drawing);
  await g.wait(drawing+'.office-active-object','selected shape before fit');
  await g.tab('视图');
  await g.tool('适应窗口');
  const fit = async label => {
    await g.nextFrame();
    const geometry = await until(()=>evaluate(`(() => {
      const paper = ${ui(surface(2))}, node = ${ui(drawing+'.office-active-object')};
      if (!paper || !node) return;
      const body = paper.closest('.document-body'), slide = paper.getBoundingClientRect(), r = node.getBoundingClientRect();
      const available = body.getBoundingClientRect();
      if (slide.left<available.left-1 || slide.right>available.right+1 ||
          slide.top<available.top-1 || slide.bottom>available.bottom+1) return;
      return {width:slide.width,height:slide.height,viewport:available.toJSON(),
        normalized:[(r.left-slide.left)/slide.width,(r.top-slide.top)/slide.height,r.width/slide.width,r.height/slide.height]};
    })()`), label+' fit in editor viewport');
    return {label,...geometry};
  };
  const measures = [await fit('ordinary')];
  await g.tool('选择窗格');
  await g.wait(list,'selection pane');
  measures.push(await fit('selection'));
  await g.tool('任务窗格');
  await until(()=>evaluate('!'+ui(inspector)),'dismiss active task pane');
  measures.push(await fit('closed'));
  await g.tool('任务窗格');
  await g.wait(list,'restore last active pane');
  await g.tool('属性窗格');
  await g.wait(inspector+'[data-slide-format-pane]','open format pane');
  assert.ok(await evaluate('!'+ui(list)));
  await g.tool('导航窗格');
  await hit('toggle speaker notes',bar+' button[aria-label="显示讲者备注"]');
  await resize(1520,930);
  measures.push(await fit('properties, no navigation and notes toggled'));
  for (const item of measures) assert.ok(item.normalized.every((v,i)=>Math.abs(v-measures[0].normalized[i])<.002),JSON.stringify(measures));
  assert.ok(measures[2].viewport.width>measures[1].viewport.width);
  await g.tool('导航窗格');
  await g.tool('任务窗格');
  await g.tool('阅读视图');
  const at = (scope,n) => until(()=>evaluate(ui(scope+' input[aria-label="页码"]')+'?.value==="'+n+'"'),'active page '+n);
  await at(reader,2);
  await hit('reader next page',reader+' button[aria-label="下一页"]');
  await at(reader,3);
  await g.cancel();
  await at(bar,3);
  await g.wait(thumb(3)+'[aria-current=page]','return from reading to the active page');
  await g.tab('放映');
  await g.tool('从当前页放映');
  const stage = '.office-slideshow[open] .office-slideshow-viewport .slide-surface[data-slide-id="'+(await g.deck()).slides[2].id+'"]';
  await g.wait(stage,'present selected slide');
  await g.cancel();
  await until(()=>evaluate('!'+ui(stage)),'leave show');
  await at(bar,3);
  const end = await g.status();
  assert.equal(end.cursor,original.cursor);
  assert.equal(end.dirty,original.dirty);
  assert.deepEqual(readFileSync(join(context.project,name)),bytes);
  const content = d=>d.slides.map(s=>[s.id,s.notes.text,s.elements.map(e=>[e.id,e.text,e.bounds])]);
  assert.deepEqual(content(await g.deck()),content(originalDeck));
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples,'view-return.json'),JSON.stringify({proof,measures,
    before:[original.revision,original.cursor,original.dirty],after:[end.revision,end.cursor,end.dirty]}));
  passed('U-J01 U-J03 U-J04 U-J09 U-J11 notes paper, view switching, remembered pane, fit and selection');
}
const templateFile = 'comparison-38-identity.potx';
export const pptxDesignTemplatesFixtures = [name,templateFile];

export async function checkPptxDesignTemplatesDesktop(context) {
  const { hit, evaluate, ui, until, resize, passed, savedChecklistSamples, project, pickerRow, pickerButton,
    waitForFolder, saveDocument, reopenSavedOffice, valueOf } = context;
  const g = pptxGuideDesktopDriver(context);
  const templatePath = join(project,templateFile);
  const file = join(project,name);
  const orig = unzipSync(readFileSync(file));
  const donor = readFileSync(templatePath);
  await resize(1800,1040);
  await g.open(name);
  const initial = await g.deck();
  const proof = [];
  const content = d=>d.slides.map(s=>[s.id,s.notes?.text,s.elements.map(e=>[e.id,e.text])]);
  const summary = d=>({
    slides:d.slides.map(s=>[s.id,s.master.partPath,s.layout.partPath,s.backgroundOrigin,s.showMasterShapes!==false]),
    masters:d.masters.map(m=>[m.partPath,m.name,m.layoutPartPaths,m.theme?.fontSchemeName,m.theme?.fonts.majorEastAsian]),
  });
  const option = label=>'.menu button[role^=menuitem][aria-label="'+label+'"]';
  const form = '.form-popover';
  const field = label=>form+' [aria-label="'+label+'"]';
  const page = n=>'.office-center .slide-surface[data-document-page="'+n+'"]:not([hidden])';
  const open = async label => {
    await g.tab('设计');
    await g.tool('母版');
    await hit(label,option(label));
  };
  const confirm = () => hit('apply design scope', form+' button[type=submit]');
  const change = async (label,apply) => {
    const before = summary(await g.deck());
    const previous = await g.status();
    await apply();
    await until(async ()=>(await g.status()).cursor===previous.cursor+1,label+' creates one transaction');
    await g.nextFrame();
    const after = summary(await g.deck());
    assert.notDeepEqual(after,before);
    for (const [action,state] of [['撤销',before],['重做',after]]) {
      await g.history(action);
      await until(async()=>JSON.stringify(summary(await g.deck()))===JSON.stringify(state),label+' '+action);
      await g.nextFrame();
    }
    proof.push({label,before,after});
  };
  const save = async tag => {
    const expected = summary(await g.deck());
    await saveDocument();
    await reopenSavedOffice(name,page(1));
    assert.deepEqual(summary(await g.deck()),expected);
    assert.deepEqual(readFileSync(templatePath),donor);
    if (savedChecklistSamples) {
      copyFileSync(file,join(savedChecklistSamples,tag+'.pptx'));
      writeFileSync(join(savedChecklistSamples,'design-templates.json'),JSON.stringify(proof));
    }
    await g.edit();
  };
  const start = await g.status();
  await open('导入模板');
  await waitForFolder(project);
  await g.cancel();
  assert.equal((await g.status()).revision,start.revision);
  await change('U-E09',async()=>{
    await open('导入模板');
    await waitForFolder(project);
    const input = pickerRow(templatePath);
    await until(()=>evaluate('Boolean('+input+')'),'select native POTX');
    await evaluate(input+'.click();'+pickerButton('确认')+'.click()');
  });
  const imported = await g.deck();
  assert.deepEqual(content(imported),content(initial));
  assert.deepEqual(summary(imported).slides,summary(initial).slides);
  assert.equal(imported.masters.length,initial.masters.length+1);
  const template = imported.masters.at(-1);
  assert.ok(template.layoutPartPaths.length && template.theme.partPath);
  await save('masters-only');
  const result = unzipSync(readFileSync(file));
  for (const path of Object.keys(orig)) {
    if (!['[Content_Types].xml','ppt/presentation.xml','ppt/_rels/presentation.xml.rels'].includes(path))
      assert.deepEqual(Buffer.from(result[path]),Buffer.from(orig[path]),path);
  }
  assert.ok(!Object.keys(result).some(n=>n.startsWith('ppt/slides/')&&!orig[n]));
  await hit('select page with authored fill','.office-nav [data-slide-number="5"]');
  await g.wait(page(5),'slide with direct overrides');
  await change('U-E11',async()=>{
    await open('重置');
    assert.equal(await evaluate(ui(field('应用范围'))+'.value'),'page');
    await confirm();
  });
  const reset = await g.deck();
  assert.equal(reset.slides[4].backgroundOrigin,'layout');
  assert.deepEqual(content(reset),content(initial));
  await save('reset');
  await change('U-E10',async()=>{
    await open('本文模板');
    assert.equal(await evaluate(ui(option(initial.masters[0].name))+'.getAttribute("aria-checked")'),'true');
    await hit('apply imported master',option(template.name));
    await g.wait(field('应用范围'),'choose application range');
    assert.equal(await evaluate(ui(field('应用范围'))+'.options.length'),3);
    await confirm();
  });
  const applied = await g.deck();
  assert.equal(applied.slides[0].master.partPath,template.partPath);
  assert.deepEqual(summary(applied).slides.slice(1),summary(reset).slides.slice(1));
  assert.equal(applied.slides[0].elements[0].text,initial.slides[0].elements[0].text);
  await change('U-E12',async()=>{
    await open('自定义母版字体');
    for (const [caption,text] of [['方案名称','Quay East'],['标题西文字体','Georgia'],['正文西文字体','Arial'],
      ['标题东亚文字体','PingFang SC'],['正文东亚文字体','Songti SC']]) await valueOf(field(caption),text);
    await confirm();
  });
  await save('template-typefaces');
  await open('自定义母版字体');
  for (const [caption,text] of [['方案名称','Quay East'],['标题西文字体','Georgia'],['正文西文字体','Arial'],
    ['标题东亚文字体','PingFang SC'],['正文东亚文字体','Songti SC']]) assert.equal(await evaluate(ui(field(caption))+'.value'),text);
  await g.cancel();
  passed('U-E05 U-E09 U-E10 U-E11 U-E12 local master import and application, scoped reset, font scheme');
}
export async function checkPptxDesignPreviewDesktop(context) {
  const { hit, evaluate, ui, until, resize, passed, savedChecklistSamples, host, activeDocument, call } = context;
  const g = pptxGuideDesktopDriver(context);
  await resize(1830,1020);
  await g.open(name);
  const source = await g.deck();
  const original = await g.status();
  const toolbar = '.document-ribbon:not([hidden]) .office-slide-themes';
  const sample = '.office-center .office-slide-theme-preview';
  const current = source.masters[0].theme.partPath;
  const others = source.themes.map(t=>t.partPath).filter(p=>p!==current);
  assert.equal(others.length,2);
  const read = async ()=>(await host.runtime.dispatch('document.preview',
    { id:await activeDocument(), view:'pptx-agent-ast', selector:{scope:'slide',page:1} })).content.pptx.slide.theme.partPath;
  const item = path=>toolbar+' [data-theme-part="'+path+'"]';
  await g.tab('设计');
  await g.wait(item(current),'active native theme');
  const tiles = await evaluate('Array.from('+ui(toolbar)+'.querySelectorAll(".office-slide-theme"),node=>[node.title,node.ariaPressed,node.querySelectorAll("i").length])');
  assert.equal(tiles.length,3);
  assert.equal(tiles.filter(t=>t[1]==='true').length,1);
  assert.ok(tiles.every(t=>t[0].length && t[2]===6));
  for (const path of others) {
    const box = await g.box(item(path));
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:box.left+8,y:box.top+6});
  }
  await g.wait(sample+'[data-theme-sample="'+others[1]+'"] .slide-shape','hover final theme');
  assert.equal(await evaluate('document.querySelectorAll('+JSON.stringify(sample)+').length'),1);
  assert.equal(await read(),current);
  assert.equal((await g.status()).revision,original.revision);
  await g.cancel();
  await until(()=>evaluate('!'+ui(sample)),'restore previous color scheme');
  const box = await g.box(item(others[0]));
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:box.left+8,y:box.top+6});
  await g.wait(sample,'preview before commit');
  await hit('commit the preview',item(others[0]));
  await until(async()=>await read()===others[0],'Agent reads applied theme');
  assert.ok((await g.deck()).masters.every(m=>m.theme.partPath===others[0]));
  assert.ok(await evaluate('!'+ui(sample)));
  await g.history('撤销');
  await until(async()=>await read()===current,'undo presentation theme');
  await g.history('重做');
  await until(async()=>await read()===others[0],'redo presentation theme');
  await context.saveDocument();
  await context.reopenSavedOffice(name,'.document-body .slide-surface[data-document-page="1"]');
  assert.ok((await g.deck()).masters.every(m=>m.theme.partPath===others[0]));
  if(savedChecklistSamples) {
    copyFileSync(join(context.project,name),join(savedChecklistSamples,'themed.pptx'));
    writeFileSync(join(savedChecklistSamples,'design-preview.json'),JSON.stringify({tiles,original:current,preview:others[1],committed:others[0]}));
  }
  passed('U-E01 U-K06 live AST theme preview, Agent isolation and scope');
}
export async function checkDesignFromFileDesktop(context) {
  const {hit,evaluate,ui,until,resize,passed,savedChecklistSamples,project,pickerRow,pickerButton,
    waitForFolder,saveDocument,reopenSavedOffice,valueOf,shot,host,activeDocument}=context;
  const g=pptxGuideDesktopDriver(context);
  const templatePath=join(project,templateFile);
  const file=join(project,name);
  const original=readFileSync(file),donor=readFileSync(templatePath);
  const dialog='.pptx-theme-source[open]';
  const control=label=>dialog+' [aria-label='+JSON.stringify(label)+']';
  const apply=control('应用主题');
  const feedback=()=>evaluate(ui(dialog+' output')+'?.textContent');
  const report=async()=>{
    const d=await g.deck();
    return {
      slides:d.slides.map(s=>({id:s.id,body:s.elements.map(e=>e.text).filter(Boolean),notes:s.notes?.text,
        layout:s.layout.partPath,master:s.master.partPath,colors:s.theme.colors,fonts:s.theme.fonts,background:s.backgroundOrigin})),
      masters:d.masters.map(m=>[m.partPath,m.name,m.theme?.partPath]),
    };
  };
  const read=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'pptx-agent-ast',
    selector:{scope:'slide',page:1}})).content.pptx.slide.theme.partPath;
  await resize(1820,1020);
  await g.open(name);
  const before=await report(),first=await read(),start=await g.status();
  const ready=async()=>{
    const result=await until(async()=>{
      const msg=await feedback();
      return msg&&!msg.includes('正在预览')&&msg;
    },'native template preview');
    assert.match(result,/^[1-9]\d* 页$/u);
    assert.ok(await evaluate('Boolean('+ui(apply+':enabled')+')'));
    assert.equal(await evaluate('document.querySelectorAll(".pptx-theme-source-preview .slide-surface").length'),2);
    assert.equal((await g.status()).revision,start.revision);
    assert.equal(await read(),first);
    assert.deepEqual(await report(),before);
    return result;
  };
  const open=async()=>{
    await g.tab('设计');
    await g.tool('从文件套用主题');
    await waitForFolder(project);
    const row=pickerRow(templatePath);
    await until(()=>evaluate('Boolean('+row+')'),'POTX visible');
    await evaluate(row+'.click();'+pickerButton('确认')+'.click()');
    assert.equal(await ready(),'1 页');
  };
  await open();
  await valueOf(control('应用范围'),'all');
  assert.equal(await ready(),before.slides.length+' 页');
  await valueOf(control('应用范围'),'master');
  assert.equal(await ready(),before.slides.filter(s=>s.master===before.slides[0].master).length+' 页');
  await hit('cancel unpublished design',control('取消'));
  assert.deepEqual(readFileSync(file),original);
  assert.deepEqual(await report(),before);
  await open();
  await shot('local-template-before-after');
  await hit('apply source master and layout to the first slide only',apply);
  await until(async()=>(await g.status()).revision>start.revision,'commit the local design');
  await g.painted();
  const after=await report();
  assert.deepEqual(after.slides.slice(1),before.slides.slice(1));
  assert.deepEqual(after.slides[0].body,before.slides[0].body);
  assert.equal(after.slides[0].notes,before.slides[0].notes);
  assert.equal(after.masters.length,before.masters.length+1);
  assert.equal(after.slides[0].master,after.masters.at(-1)[0]);
  assert.notEqual(await read(),first);
  assert.notDeepEqual(after.slides[0].colors,before.slides[0].colors);
  for(const [command,expected] of [['撤销',before],['重做',after]]){
    await g.history(command);
    await until(async()=>(await report()).masters.length===expected.masters.length,command+' imported design');
    await g.painted();
    assert.deepEqual(await report(),expected);
  }
  await saveDocument();
  await reopenSavedOffice(name,'.slide-surface[data-document-page="1"]');
  assert.deepEqual(await report(),after);
  assert.deepEqual(readFileSync(templatePath),donor);
  if(savedChecklistSamples){
    copyFileSync(file,join(savedChecklistSamples,'theme-from-local-file.pptx'));
    writeFileSync(join(savedChecklistSamples,'design-file.json'),JSON.stringify({before,after},null,2)+'\n');
  }
  passed('U-E02 apply local design, transactional preview and cancel, explicit range, history and persisted native theme');
}
