import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';
import { selectSlideText, slideTextEditor } from './check-pptx-text-input.mjs';

const name = 'pptx-17-master-layout-design.pptx';
export const pptxMasterDesignFixtures = [name];
export const pptxLayoutReferenceFixtures = [name];

export async function checkPptxLayoutReferencesDesktop(context) {
  const { call, evaluate, hit, mouseClick, passed, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples,
    shot, ui, until, valueOf } = context;
  const g = pptxGuideDesktopDriver(context);
  const file = join(project,name);
  const bytes = unzipSync(readFileSync(file));
  const normal = number => '.document-body .slide-surface[data-document-page="' + number + '"]:not([hidden])';
  const ribbon = '.document-ribbon:not([hidden]) ';
  const command = name => 'button[aria-label=' + JSON.stringify(name) + ']';
  const row = number => '.office-nav [data-slide-number="' + number + '"]';
  const choose = async number => {
    await mouseClick(row(number));
    await g.wait(normal(number),'show the selected native slide ' + number);
  };
  const key = async (name,code) => {
    for (const type of ['rawKeyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:name,code:name,windowsVirtualKeyCode:code});
  };
  const references = [1,2,3,4,5,6];
  const visibleReferences = '#overlays [role=menuitem][aria-label^="第 "]';
  const referenceButton = '引用此版式的幻灯片';

  await resize(1650,980);
  await g.open(name);
  const original = await g.deck();
  const native = original.slides[0];
  const current = async () => (await g.deck()).slides[0];
  const title = slide => slide.elements.find(shape=>shape.id==='2');
  const authoredTitle = title(native);
  assert.match(authoredTitle.text,/Arrival checks/u);
  const layout = native.layout.partPath;
  assert.deepEqual(original.slides.flatMap(({layout:part},index)=>part.partPath===layout?[index+1]:[]),references);
  const targetLayout = original.layouts.find(item=>item.name==='Title and Content' && item.master.partPath===native.master.partPath);
  assert.ok(targetLayout && targetLayout.partPath!==layout);
  const rootOrder = slide => slide.elements.filter(shape=>shape.id!=='2' && !shape.placeholder)
    .map(({id,bounds,text})=>({id,bounds,text}));
  const designRow = '.office-master-nav [data-master-part=' + JSON.stringify(layout) + ']';
  async function openReferences(expected) {
    await g.tab('视图');
    await g.tool('幻灯片母版');
    await g.wait(designRow,'show the layout under its design master');
    await g.nextFrame();
    await mouseClick(designRow);
    const remove = ribbon+command('删除版式')+':disabled';
    await g.wait(remove,'prevent deletion of a referenced layout');
    assert.equal(await evaluate(ui(remove) + '.getAttribute("aria-description")'),'有 '+expected.length+' 页使用此版式');
    await g.nextFrame();
    await hit('review the pages using the selected layout',ribbon+command(referenceButton)+':not(:disabled)');
    await g.wait(visibleReferences,'provide a destination for each layout reference');
    const entries=await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(visibleReferences)}),item=>
      Number(item.getAttribute('aria-label').match(/第 (\\d+) 页/)[1]))`);
    assert.deepEqual(entries,expected);
  }
  await openReferences(references);
  await shot('pptx-110-referenced-layout-guidance');
  await mouseClick('#overlays [role=menuitem][aria-label^="第 6 页 · "]');
  await g.wait(normal(6),'follow the actual reference back to the sixth ordinary slide');
  assert.equal((await g.deck()).slides[5].layout.partPath,layout);
  assert.equal(await evaluate('Boolean(' + ui('.office-master-paper') + ')'),false);

  await choose(1);
  await g.painted();
  await g.tab('开始');
  const node = normal(1)+' [data-slide-shape="2"]';
  await hit('select the first slide title for native direct formatting',node);
  await evaluate(ui(node)+'.focus({preventScroll:true})');
  await key('F2',113);
  const editor = node + ' > ' + slideTextEditor;
  await g.wait(editor,'edit part of the original native title');
  await g.nextFrame();
  await evaluate(selectSlideText(ui(editor),0,7));
  await until(() => evaluate('window.getSelection().toString() === "Arrival"'), 'select only the first word');
  await mouseClick(ribbon+command('斜体')+':not(:disabled)');
  await g.nextFrame();
  await choose(1);
  const direct = await until(async () => {
    const shape=title(await current());
    return shape.textBody.paragraphs[0].runs.some(run=>run.text==='Arrival' && run.italic===true) && shape;
  },'commit the explicit italic range before applying another layout');
  await g.painted();
  const savedRuns = direct.textBody.paragraphs;
  await g.history('撤销');
  await until(async () => !title(await current()).textBody.paragraphs[0].runs.some(run=>run.italic===true),'undo the authored italic range');
  await g.painted();
  await g.history('重做');
  await until(async () => title(await current()).textBody.paragraphs[0].runs.some(run=>run.text==='Arrival' && run.italic===true),
    'redo the native direct formatting');
  await g.painted();

  await g.tool('版式');
  const option = '.office-slide-layout-picker [data-layout-part=' + JSON.stringify(targetLayout.partPath) + ']';
  await g.wait(option,'show the chosen layout and its actual placeholders');
  await g.nextFrame();
  await mouseClick(option);
  const applied = await until(async () => {
    const slide=await current();
    return slide.layout.partPath===targetLayout.partPath && slide.elements.some(shape=>shape.placeholder?.type==='obj') && slide;
  },'apply the new layout and create a native content placeholder');
  await g.painted();
  assert.deepEqual(title(applied).textBody.paragraphs,savedRuns);
  assert.deepEqual(rootOrder(applied),rootOrder(native));
  await g.history('撤销');
  await until(async () => (await current()).layout.partPath===layout,'undo the layout change');
  await g.painted();
  await g.history('重做');
  await until(async () => (await current()).layout.partPath===targetLayout.partPath,'redo the layout change');
  await g.painted();

  await g.tab('视图');
  await g.tool('属性窗格');
  await hit('select the title in the new layout',node);
  const x = '.office-properties:not([hidden]) input[aria-label="左（pt）"]:not(:disabled)';
  await g.wait(x,'expose the direct title position for editing');
  const directX = Math.round(title(await current()).bounds.x/12700)+75;
  await valueOf(x,String(directX));
  await until(async () => title(await current()).bounds.x===directX*12700,'give the title an explicit native position to reset');
  await g.painted();
  await g.tab('开始');
  await g.tool('重置占位符位置');
  const reset = await until(async () => {
    const page=await current();
    const direct=page.directElements.find(shape=>shape.id===authoredTitle.id);
    return direct.transformExplicit===false && title(page).bounds.x!==directX*12700 && page;
  },'reset placeholder position through the newly applied layout');
  await g.painted();
  assert.deepEqual(title(reset).textBody.paragraphs,savedRuns);
  assert.deepEqual(rootOrder(reset),rootOrder(native));
  const inheritedX = title(reset).bounds.x;
  await g.history('撤销');
  await until(async () => title(await current()).bounds.x===directX*12700,'undo the placeholder reset');
  await g.painted();
  await g.history('重做');
  await until(async () => title(await current()).bounds.x===inheritedX,'redo the placeholder reset');
  await g.painted();
  await shot('pptx-110-applied-layout-with-direct-title-style');
  await openReferences(references.slice(1));
  await g.cancel();
  await g.tool('关闭母版视图');

  await saveDocument();
  const saved = unzipSync(readFileSync(file));
  const changed = Object.keys(bytes).filter(part=>!saved[part] || !Buffer.from(bytes[part]).equals(saved[part]));
  assert.deepEqual(changed.sort(),['ppt/slides/_rels/slide1.xml.rels','ppt/slides/slide1.xml']);
  if (savedChecklistSamples) copyFileSync(file,join(savedChecklistSamples,'pptx-110-layout-application-reopened.pptx'));
  await reopenSavedOffice(name,normal(1));
  await g.edit();
  const reopened = await current();
  assert.equal(reopened.layout.partPath,targetLayout.partPath);
  assert.deepEqual(title(reopened).textBody.paragraphs,savedRuns);
  assert.deepEqual(rootOrder(reopened),rootOrder(native));
  for (const other of (await g.deck()).slides.slice(1)) assert.equal(other.layout.partPath,layout);
  await g.present();
  const stage = '.office-slideshow[open] .office-slideshow-viewport [data-presentation-shape="2"]';
  await until(() => evaluate(`Array.from(${ui(stage)}?.querySelectorAll('.slide-text-box span')??[]).some(node=>
    node.textContent==='Arrival' && getComputedStyle(node).fontStyle==='italic')`),'play the saved title with its direct italic range on the new layout');
  await shot('pptx-110-native-formatted-title-in-show');
  await g.cancel();
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples,'pptx-110-layout-references-proof.json'),JSON.stringify({
    references,remaining:references.slice(1),layout,changedTo:targetLayout.partPath,inheritedX,directX,runs:savedRuns,changed,
  },null,2)+'\n');
  passed('PPTX-110 reference guidance, new layout and reset preserve native direct formatting, other slides and playback');
}
const page = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
const masterCanvas = '.office-master-paper[aria-label="母版画布"]';
const layoutCanvas = '.office-master-paper[aria-label="版式画布"]';
const control = label => `button[aria-label="${label}"]:not(:disabled)`;
const designated = part => `.office-master-nav [data-master-part=${JSON.stringify(part)}]`;
const placeholder = (id, type) => `${layoutCanvas} [data-placeholder-id="${id}"][data-placeholder-type="${type}"]`;

export async function checkPptxMasterDesignDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, hit, ui, valueOf, resize, shot,
    waitForForm, project, savedChecklistSamples, passed, activeDocument, host, call, mouseClick } = context;
  const path = join(project, name);
  const read = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'workbench' })).content.presentation;
  const agent = async selector => (await host.runtime.dispatch('document.preview', { id: await activeDocument(),
    view: 'pptx-agent-ast', selector: { scope: 'master', ...selector },
  })).content.pptx;
  const popup = '.form-popover form';
  const visible = (selector, proof) => until(() => evaluate(`Boolean(${ui(selector)})`), proof);
  const tab = caption => hit(caption, `[role=tab][aria-label="${caption}"]`);
  const edit = () => hit('enter native presentation editing', 'button.document-mode[aria-label="编辑"]');
  const enter = async () => {
    await tab('视图');
    await hit('open native slide masters', control('幻灯片母版'));
    await visible(masterCanvas, 'the selected native master has an actual canvas');
  };
  const choose = async (part, canvas = masterCanvas) => {
    const row = designated(part);
    await hit('select native design part ' + part, row);
    await visible(row + '[aria-current="page"]', 'selected native design part ' + part);
    await visible(canvas, 'the selected design part has a visible canvas');
  };
  const form = async (label, fields) => {
    await hit(label, control(label));
    for (const [caption, value] of Object.entries(fields)) {
      const selector = `${popup} [aria-label="${caption}"]`;
      const input = () => evaluate(`${ui(selector)}?.tagName`);
      if (await until(input, caption + ' is available') === 'SELECT') await valueOf(selector, value);
      else {
        await evaluate(`${ui(selector)}.focus(); ${ui(selector)}.select()`);
        await call('Input.insertText', { text: value });
      }
    }
    await evaluate(`${ui(popup)}.requestSubmit()`);
    await waitForForm();
  };
  const stored = () => unzipSync(readFileSync(path));
  const assertAbsent = (parts, member) => assert.ok(!Object.hasOwn(parts, member), member);
  const preserve = item => {
    if (!savedChecklistSamples) return;
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(path, join(savedChecklistSamples, `pptx-17-${item}-desktop-reopened.pptx`));
  };
  const verify = async (item, check, options = {}) => {
    await until(async () => check(await read()), item + ' visibly applies to the current AST');
    await shot(`checklist-pptx-17-${item}-live`);
    if (options.save !== false) await saveDocument();
    const archive = stored();
    await reopenSavedOffice(name, page);
    await edit();
    if (options.master !== false) await enter();
    if (options.part) await choose(options.part, options.layout ? layoutCanvas : masterCanvas);
    await until(async () => check(await read()), item + ' reopens from the saved native package');
    if (options.package) options.package(archive);
    await shot(`checklist-pptx-17-${item}-reopened`);
    preserve(item);
    passed('PPTX-' + item.toUpperCase());
  };
  const masters = (deck, part) => deck.masters.find(master => master.partPath === part);
  const layouts = (deck, part) => deck.layouts.find(layout => layout.partPath === part);
  const fieldValues = ([x, y, width, height]) => ({ '左（pt）': x, '上（pt）': y, '宽（pt）': width, '高（pt）': height });
  const headlineFamily = () => evaluate(`Array.from(${ui(page)}?.querySelectorAll('.slide-shape span') ?? [])
    .find(node => node.textContent === 'Arrival checks') ? getComputedStyle(Array.from(${ui(page)}.querySelectorAll('.slide-shape span'))
    .find(node => node.textContent === 'Arrival checks')).fontFamily : ''`);

  await resize(1590, 980);
  await openOffice(name, page);
  await edit();
  await enter();
  const source = await read();
  const dispatch = source.masters.find(master => master.name === 'Dispatch master');
  const calibration = source.masters.find(master => master.name === 'Calibration master');
  const worksheet = source.layouts.find(layout => layout.name === 'Calibration worksheet');
  assert.equal(await evaluate(ui('button[aria-label="删除母版"]') + '.disabled'), true);
  await verify('e059', async deck => deck.slides[0].master.partPath === dispatch.partPath
    && await evaluate(`Boolean(${ui(designated(dispatch.partPath) + '[aria-current="page"]')} && ${ui(masterCanvas + ' .slide-shape')})`),
  { save: false });

  await form('新增母版', { '母版名称': 'Night shift master' });
  const created = await until(async () => (await read()).masters.find(master => master.name === 'Night shift master'), 'the new master is live');
  assert.notEqual(created.theme.partPath, dispatch.theme.partPath);
  await choose(created.partPath);
  await verify('e060', async deck => masters(deck, created.partPath)?.name === created.name
    && layouts(deck, created.layoutPartPaths[0])?.type === 'blank' && await evaluate(`Boolean(${ui(masterCanvas)})`), { part: created.partPath });

  await choose(dispatch.partPath);
  await form('复制母版', { '母版名称': 'Shift backup' });
  const carried = await until(async () => (await read()).masters.find(master => master.name === 'Shift backup'), 'the copied master is live');
  await choose(carried.partPath);
  await verify('e061', async deck => masters(deck, carried.partPath)?.layoutPartPaths.length === dispatch.layoutPartPaths.length
    && masters(deck, carried.partPath)?.theme.partPath !== dispatch.theme.partPath
    && await evaluate(`Boolean(${ui(masterCanvas + ' .slide-shape')})`), { part: carried.partPath });

  await choose(created.partPath);
  await form('重命名母版', { '母版名称': 'Night shift design' });
  await verify('e062', async deck => masters(deck, created.partPath)?.name === 'Night shift design'
    && await evaluate(`${ui(designated(created.partPath) + '[aria-current="page"]')}?.getAttribute('aria-label') === 'Night shift design'`),
  { part: created.partPath });

  await choose(carried.partPath);
  await hit('delete only the unused copied master', control('删除母版'));
  await verify('e063', async deck => !masters(deck, carried.partPath) && masters(deck, dispatch.partPath)
    && await evaluate(`!${ui(designated(carried.partPath))}`), { package: parts => {
    for (const part of [carried.partPath, carried.theme.partPath, ...carried.layoutPartPaths]) assertAbsent(parts, part);
  } });

  await choose(created.partPath);
  await hit('preserve the unused master', control('保留母版'));
  await verify('e064', async deck => masters(deck, created.partPath)?.preserve === true
    && deck.slides.every(slide => slide.master.partPath !== created.partPath)
    && await evaluate(`Boolean(${ui(control('保留母版') + '[aria-pressed="true"]')})`), { part: created.partPath });

  await choose(calibration.partPath);
  await form('新增版式', { '版式名称': 'Calibration chart' });
  const inserted = await until(async () => (await read()).layouts.find(layout => layout.name === 'Calibration chart'), 'new layout is live');
  await choose(inserted.partPath, layoutCanvas);
  await verify('e065', async deck => masters(deck, calibration.partPath)?.layoutPartPaths.at(-1) === inserted.partPath
    && await evaluate(`Boolean(${ui(layoutCanvas)})`), { part: inserted.partPath, layout: true });

  await hit('move the selected layout one position earlier', control('版式上移'));
  await verify('e066', async deck => masters(deck, calibration.partPath)?.layoutPartPaths.indexOf(inserted.partPath) === 1
    && await evaluate(`${ui(designated(inserted.partPath))}?.nextElementSibling?.dataset.masterPart === ${JSON.stringify(worksheet.partPath)}`),
  { part: inserted.partPath, layout: true });

  await choose(worksheet.partPath, layoutCanvas);
  await form('重命名版式', { '版式名称': 'Calibration reference' });
  await verify('e067', async deck => layouts(deck, worksheet.partPath)?.name === 'Calibration reference'
    && await evaluate(`${ui(designated(worksheet.partPath) + '[aria-current="page"]')}?.getAttribute('aria-label') === 'Calibration reference'`),
  { part: worksheet.partPath, layout: true });

  await hit('delete the unused reference layout', control('删除版式'));
  await verify('e068', async deck => !layouts(deck, worksheet.partPath) && await evaluate(`!${ui(designated(worksheet.partPath))}`),
  { package: parts => assertAbsent(parts, worksheet.partPath) });

  await choose(inserted.partPath, layoutCanvas);
  await form('添加占位符', { '占位符类型': 'body', ...fieldValues(['32', '56', '270', '175']) });
  const shape = await until(async () => layouts(await read(), inserted.partPath)?.elements[0], 'the layout placeholder is live');
  await verify('e069', async deck => layouts(deck, inserted.partPath)?.elements[0]?.id === shape.id
    && await evaluate(`Boolean(${ui(placeholder(shape.id, 'body'))})`), { part: inserted.partPath, layout: true });

  await mouseClick(placeholder(shape.id, 'body'));
  await form('调整占位符', { '占位符类型': 'chart' });
  const nativeShape = async () => (await agent({ masterPartPath: calibration.partPath, layoutPartPath: inserted.partPath, shapeId: shape.id })).shape;
  await verify('e070', async deck => layouts(deck, inserted.partPath)?.elements[0]?.placeholder.type === 'chart'
    && (await nativeShape()).shapeId === shape.id && (await nativeShape()).bounds.x === shape.bounds.x
    && await evaluate(`Boolean(${ui(placeholder(shape.id, 'chart'))})`), { part: inserted.partPath, layout: true });

  await mouseClick(placeholder(shape.id, 'chart'));
  await form('调整占位符', fieldValues(['130', '170', '370', '150']));
  await verify('e071', async deck => {
    const authored = layouts(deck, inserted.partPath)?.elements[0];
    const geometry = 1651000 / deck.slideSize.width * 100;
    return authored?.id === shape.id && authored.bounds.x === 1651000 && (await nativeShape()).bounds.height === 1905000
      && await evaluate(`Math.abs(parseFloat(${ui(placeholder(shape.id, 'chart'))}?.style.left) - ${geometry}) < .01`);
  }, { part: inserted.partPath, layout: true });

  await choose(dispatch.partPath);
  await form('母版字体方案', { '字体方案名称': 'Shift typography', '标题西文字体': 'Georgia', '正文西文字体': 'Arial' });
  const themed = await agent({ masterPartPath: dispatch.partPath });
  assert.equal(themed.master.theme.fontSchemeName, 'Shift typography');
  assert.equal(themed.master.theme.fonts.majorLatin, 'Georgia');
  await hit('return to the native slide canvas', control('关闭母版视图'));
  await verify('e072', async deck => masters(deck, dispatch.partPath)?.theme.fontSchemeName === 'Shift typography'
    && (await headlineFamily()).includes('Georgia'), { master: false });

  await tab('开始');
  assert.equal((await read()).slides[0].directElements[0].transformExplicit, true);
  await hit('restore the layout placeholder position', control('重置占位符位置'));
  await verify('e074', async deck => {
    const slide = deck.slides[0];
    const title = slide.elements[0];
    const rendered = page + ` [data-slide-shape="${title.id}"]`;
    const left = title.bounds.x / deck.slideSize.width * 100;
    return slide.directElements[0].transformExplicit === false && title.text === 'Arrival checks' && title.placeholderSources.layout.partPath === source.slides[0].layout.partPath && title.placeholderSources.transform === 'master'
      && (await headlineFamily()).includes('Georgia') && await evaluate(`Math.abs(parseFloat(${ui(rendered)}?.style.left) - ${left}) < .01`);
  }, { master: false });
}
