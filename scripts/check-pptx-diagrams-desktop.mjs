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
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { createCanvas, loadImage } from '@napi-rs/canvas';

const name = 'pptx-60-smartart-process-and-hierarchy.pptx';
export const pptxDiagramFixtures = [name];

export async function checkPptxDiagramsDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, hit, mouseClick, ui, resize, shot,
    waitForForm, project, savedChecklistSamples, passed, activeDocument, host, call } = context;
  const paper = page => '.document-body .slide-surface[data-document-page="' + page + '"]:not([hidden])';
  const diagram = page => paper(page) + ' [data-slide-diagram="31"]';
  const button = caption => '.document-ribbon:not([hidden]) button[aria-label=' + JSON.stringify(caption) + ']:not(:disabled)';
  const active = () => hit('enter native diagram editing', 'button.document-mode[aria-label="编辑"]');
  const deck = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const readDiagram = async nodeId => {
    const response = await host.runtime.dispatch('document.preview',{ id:await activeDocument(),view:'pptx-agent-ast',
      selector:{scope:'diagram',page:1,shapeId:'31',nodeId,limit:1,detail:true} });
    assert.equal(response.content.revision,response.document.astRevision);
    return response.content.pptx;
  };
  const visibleText = (page, value) => until(() => evaluate(`${ui(diagram(page))}?.textContent.includes(${JSON.stringify(value)})`),
    'the authored SmartArt drawing displays ' + value);

  await resize(1720, 990);
  await openOffice(name, paper(1));
  await hit('single complete slide', '.document-reading-controls button[aria-label="单页查看"]');
  await hit('fit the complete slide', '.document-reading-controls button[aria-label="适应整页"]');
  const checkSemantic = async (nodeId, value) => {
    await visibleText(1, value);
    assert.equal(await evaluate(`${ui(diagram(1))}.textContent.includes("Prior review")`), false);
    assert.equal((await readDiagram(nodeId)).nodes.items[0].text, value);
  };
  await visibleText(1, 'Gate review');
  await visibleText(1, 'Intake check');
  const cached = (await deck()).slides[0].elements.find(item => item.id === '31').diagram;
  const selected = cached.nodes.find(node => node.text === 'Gate review');
  await checkSemantic(selected.id, 'Gate review');
  assert.equal(cached.textConflicts[0].cachedText, 'Prior review');
  const paints = await evaluate(`(() => {
    const colors = [];
    const walker = document.createTreeWalker(${ui(diagram(1))}, NodeFilter.SHOW_TEXT);
    while (walker.nextNode()) {
      const text = walker.currentNode;
      if (text.nodeValue.trim() && text.parentElement.closest('.slide-text-box')) {
        colors.push(getComputedStyle(text.parentElement).color);
      }
    }
    return colors;
  })()`);
  assert.ok(paints.length >= 3 && paints.every(color => color === 'rgb(255, 255, 255)'), JSON.stringify(paints));
  assert.ok(cached.connections.length);
  assert.match(cached.layout.id, /process/iu);
  const cards = await until(() => evaluate(`(() => {
    const nodes = Array.from(${ui(diagram(1))}.querySelectorAll('[data-shape-preset="roundRect"]'));
    return nodes.length === 3 ? nodes.map(node => node.getBoundingClientRect().toJSON()) : false;
  })()`), 'real right-facing process diagram has three measurable cards');
  assert.ok(cards[0].right < cards[1].left && cards[1].right < cards[2].left);
  assert.ok(Math.abs(cards[0].y - cards[1].y) < 1 && cards[0].height > 90);
  const screenshot = await call('Page.captureScreenshot', { format: 'png' });
  const raster = await loadImage(Buffer.from(screenshot.data, 'base64'));
  const canvas = createCanvas(raster.width, raster.height);
  const pixels = canvas.getContext('2d');
  pixels.drawImage(raster, 0, 0);
  for (const card of cards) {
    const center = pixels.getImageData(Math.floor(card.x + card.width * .24), Math.floor(card.y + card.height * .24), 1, 1).data;
    assert.deepEqual([...center], [178, 62, 53, 255], 'process card pixels use the actual native scheme fill');
  }
  await shot('checklist-pptx-60-smartart-native-process');

  await active();
  const marker = paper(1) + ' button[data-slide-diagram-node=' + JSON.stringify(selected.id) + ']';
  await until(() => evaluate(`Boolean(${ui(marker)})`), 'render the interactive SmartArt nodes');
  await mouseClick(marker);
  await until(() => evaluate(`${ui(marker)}?.getAttribute("aria-pressed") === "true"`), 'select the middle semantic node');
  await checkSemantic(selected.id, 'Gate review');
  await hit('contextual SmartArt ribbon', '[role=tab][aria-label="图示设计"]');
  await hit('edit semantic diagram label', button('编辑图示文字'));
  assert.equal((await readDiagram(selected.id)).nodes.items[0].text,'Gate review');
  const edit = 'Gate handover & review';
  await evaluate(`(() => {
    const form = document.querySelector('.form-popover form');
    form.querySelector('[aria-label="节点"]').value = ${JSON.stringify(selected.id)};
    form.querySelector('[aria-label="文字"]').value = ${JSON.stringify(edit)};
    form.requestSubmit();
  })()`);
  await waitForForm();
  await checkSemantic(selected.id, edit);
  await shot('checklist-pptx-60-current-smartart-node-edit');
  await hit('undo the semantic SmartArt edit', '.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
  await checkSemantic(selected.id, 'Gate review');
  await shot('checklist-pptx-60-current-smartart-node-undo');
  await hit('redo the semantic SmartArt edit', '.office-quick-actions button[aria-label="重做"]:not(:disabled)');
  await checkSemantic(selected.id, edit);
  await evaluate(`navigator.clipboard.writeText = async value => { window.testDiagramClipboard = value };`);
  await hit('extract text from selected SmartArt', button('提取图示文字'));
  await until(() => evaluate(`window.testDiagramClipboard === ${JSON.stringify('Intake check\n' + edit + '\nDispatch')}`),
    'text panel copies the semantic nodes in native sequence');
  await saveDocument();

  const file = join(project, name);
  const zip = unzipSync(readFileSync(file));
  for (const part of ['data1', 'drawing1']) assert.match(Buffer.from(zip['ppt/diagrams/' + part + '.xml']).toString(), /Gate handover &amp; review/u);
  await reopenSavedOffice(name, paper(1));
  await checkSemantic(selected.id, edit);
  await shot('checklist-pptx-60-smartart-node-edit-cold');
  await active();
  await hit('select the hierarchy slide', '.office-nav [data-slide-number="2"]');
  await visibleText(2, 'Gauge audit');
  const hierarchy = (await deck()).slides[1].elements.find(item => item.id === '31').diagram;
  assert.ok(hierarchy.drawing.length > 10);
  const locations = await evaluate(`Array.from(${ui(diagram(2))}.querySelectorAll('.slide-text-box'))
    .filter(node => node.textContent.trim()).map(node => node.getBoundingClientRect().top)`);
  assert.ok(new Set(locations.map(Math.round)).size >= 3, 'hierarchy resolves native cards to multiple levels');
  await shot('checklist-pptx-60-smartart-native-hierarchy');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(file, join(savedChecklistSamples, 'pptx-60-smartart-desktop-reopened.pptx'));
  }
  passed('PPTX-P189', 'PPTX-P190', 'PPTX-P191', 'PPTX-R045', 'PPTX-E213', 'PPTX-E222');
}

export async function checkPptxDiagramDirectionDesktop(context) {
  const { call, activeDocument, evaluate, host, mouseClick, passed, project, reopenSavedOffice, resize, saveDocument,
    savedChecklistSamples, shot, ui, until } = context;
  const { open, drawing, history, tab, tool, wait, painted, nextFrame } = pptxGuideDesktopDriver(context);
  const paper = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const frame = paper + ' [data-slide-diagram="31"]';
  const pane = '.office-properties:not([hidden]) .office-slide-diagram-pane';
  const marker = id => paper + ' button[data-slide-diagram-node=' + JSON.stringify(id) + ']';
  const field = pane + ' input[aria-label="节点文字"]';
  const button = label => pane + ' button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const view = async () => (await drawing('31')).diagram;
  const agent = async () => (await host.runtime.dispatch('document.preview', { id:await activeDocument(), view:'pptx-agent-ast',
    selector:{ scope:'diagram', page:1, shapeId:'31', detail:true, limit:12 } })).content.pptx;
  const checkpoints = [];
  const order = async (stage, direction, texts) => {
    const changed = await until(async () => {
      const data = await agent();
      return data.appearance.direction === direction && data.nodes.items.length === texts.length &&
        data.nodes.items.every((node, i) => node.text === texts[i]) && data;
    }, stage + ' updates the semantic node sequence');
    await nextFrame();
    const rtl = direction === 'rtl';
    const expected = rtl ? 'leftArrow' : 'rightArrow';
    await wait(frame + ' [data-shape-preset="' + expected + '"]', stage + ' paints the arrow');
    const cards = (await view()).drawing.filter(node => node.geometry?.preset === 'roundRect').sort((a,b) => a.bounds.x - b.bounds.x);
    assert.deepEqual(cards.map(node => node.text), rtl ? [...texts].reverse() : texts);
    const x = await evaluate(`Array.from(${ui(frame)}.querySelectorAll('[data-shape-preset="roundRect"]'), node => node.getBoundingClientRect().left)`);
    assert.equal(x.length, texts.length);
    assert.ok(x.slice(1).every((value,i) => rtl ? value < x[i] : value > x[i]));
    checkpoints.push({ stage, logical: [...texts], visual: cards.map(node => node.text), x, arrow: expected });
    return changed.nodes.items;
  };

  await resize(1800, 1080);
  await open(name);
  const labels = ['Intake check', 'Gate review', 'Dispatch'];
  const initial = await order('initial', 'ltr', labels);
  const gate = initial[1].id;
  await mouseClick(marker(gate));
  await tab('图示设计');
  await tool('图示文本窗格');
  await wait(field, 'show the selected semantic node');
  await tool('从右向左');
  await order('reverse', 'rtl', labels);
  await shot('pptx-ui60-process-right-to-left');
  await history('撤销');
  await order('undo reverse', 'ltr', labels);
  await history('重做');
  await order('redo reverse', 'rtl', labels);
  await mouseClick(marker(gate));
  await mouseClick(button('在后面添加项目'));
  const four = [...labels.slice(0,2), '', labels[2]];
  const nodes = await order('insert blank after gate', 'rtl', four);
  const added = nodes[2].id;
  await until(() => evaluate(`document.activeElement === ${ui(field)} && ${ui(field)}.value === ''
    && ${ui(marker(added))}?.getAttribute('aria-pressed') === 'true'`), 'focus the added empty semantic node');
  await shot('pptx-ui60-reverse-new-node-focus');
  await history('撤销');
  await order('undo blank', 'rtl', labels);
  await history('重做');
  await order('redo blank', 'rtl', four);
  await mouseClick(marker(added));
  await mouseClick(field);
  await call('Input.insertText', { text:'Review data' });
  await mouseClick(button('应用节点文字'));
  four[2] = 'Review data';
  await order('rename new node', 'rtl', four);
  await mouseClick(marker(added));
  const alignment = async (anchor, caption) => {
    if (caption) await mouseClick(button(caption));
    await until(async () => (await agent()).nodes.items[2].anchor === anchor, 'align the new node ' + anchor);
    await painted();
    const box = await evaluate(`(() => {
      const target = ${ui(marker(added))}.getBoundingClientRect();
      const items = [];
      const walk = document.createTreeWalker(${ui(frame)}, NodeFilter.SHOW_TEXT);
      while (walk.nextNode()) {
        if (!walk.currentNode.nodeValue.trim() || !walk.currentNode.parentElement.closest('.slide-text-box')) continue;
        const range = document.createRange();
        range.selectNodeContents(walk.currentNode);
        for (const box of range.getClientRects()) {
          if (box.left > target.left - 1 && box.right < target.right + 1) items.push(box);
        }
      }
      return { lines: new Set(items.map(item => Math.round(item.top))).size,
        y: Math.min(...items.map(item => item.top)) - target.top, height: target.height };
    })()`);
    assert.ok(box.lines >= 2, JSON.stringify(box));
    checkpoints.push({ stage: 'anchor', anchor, ...box });
    return box.y;
  };
  const top = await alignment('top','顶端对齐');
  const middle = await alignment('middle','垂直居中');
  const bottom = await alignment('bottom','底端对齐');
  assert.ok(top < middle && middle < bottom, JSON.stringify(checkpoints));
  await history('撤销');
  assert.ok(Math.abs((await alignment('middle')) - middle) < 1);
  await history('重做');
  assert.ok(Math.abs((await alignment('bottom')) - bottom) < 1);
  await shot('pptx-ui60-reverse-bottom-alignment');
  await saveDocument();
  const file = join(project, name);
  const zip = unzipSync(readFileSync(file));
  for (const part of ['data1','drawing1']) {
    const xml = Buffer.from(zip['ppt/diagrams/' + part + '.xml']).toString();
    assert.match(xml, /Review data/u);
    assert.match(xml, /anchor="b"/u);
    assert.match(xml, part === 'data1' ? /<dgm:dir val="rev"/u : /prst="leftArrow"/u);
  }
  await reopenSavedOffice(name, paper);
  const cold = await order('cold', 'rtl', four);
  assert.equal(cold[2].anchor,'bottom');
  assert.ok(cold.filter(item => item.id !== added).every(item => item.anchor === 'middle'));
  await shot('pptx-ui60-reverse-cold');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(file, join(savedChecklistSamples, 'pptx-60-smartart-reverse-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'smartart-direction.json'), JSON.stringify(checkpoints,null,2));
  }
  passed('U-Q04', 'U-Q05', 'U-Q17');
}

export async function checkPptxDiagramBranchesDesktop(context) {
  const { evaluate, mouseClick, passed, project, reopenSavedOffice, resize, saveDocument,
    savedChecklistSamples, shot, ui, until, valueOf, waitForForm } = context;
  const { open, deck, history, tab, tool, wait, edit, nextFrame } = pptxGuideDesktopDriver(context);
  const paper = page => '.document-body .slide-surface[data-document-page="' + page + '"]:not([hidden])';
  const pane = '.office-properties:not([hidden]) .office-slide-diagram-pane';
  const marker = id => paper(2) + ' button[data-slide-diagram-node=' + JSON.stringify(id) + ']';
  const label = name => pane + ' button[aria-label=' + JSON.stringify(name) + ']';
  const button = name => label(name) + ':not(:disabled)';
  const model = async () => (await deck()).slides[1].elements.find(item => item.id === '31').diagram;
  const row = async caption => (await model()).hierarchy.find(item => item.title === caption);
  const node = async caption => marker((await row(caption)).id);
  const select = async caption => {
    const selector = await node(caption);
    await wait(selector,'present ' + caption + ' in hierarchy');
    await mouseClick(selector);
    await until(() => evaluate(`${ui(selector)}?.getAttribute('aria-pressed') === 'true'`), 'select ' + caption);
  };
  const navigate = async () => {
    await mouseClick('.office-nav [data-slide-number="2"]');
    await wait(paper(2), 'view the organization chart');
  };
  const styles = { hang:'两者', l:'左悬挂', r:'右悬挂', std:'标准' };
  const checks = [];
  const measure = async (style, action) => {
    if (action === 'switch') await mouseClick(button(styles[style]));
    else if (action === 'undo') await history('撤销');
    else if (action === 'redo') await history('重做');
    await until(async () => (await row('Intake')).branchLayout === style, 'apply the selected branch layout ' + style);
    await nextFrame();
    const { hierarchy, drawing } = await model();
    const withParent = hierarchy.filter(item => item.branchLayout !== undefined);
    assert.ok(withParent.filter(item => item.title !== 'Intake').every(item => item.branchLayout === 'std'));
    assert.ok(hierarchy.some(item => !item.title), 'the original empty node is retained');
    const parent = hierarchy.find(item => item.title === 'Intake');
    const children = hierarchy.filter(item => item.parentId === parent.id);
    assert.deepEqual(children.map(item => item.title),['Flow check','Gauge log','Third child']);
    assert.equal(drawing.length, hierarchy.length * 3 - 1, 'card layers and connectors remain intact');
    const boxes = [];
    for (const {id} of [parent,...children]) boxes.push(await evaluate(`${ui(marker(id))}.getBoundingClientRect().toJSON()`));
    const [p,a,b,c] = boxes;
    assert.ok(a.top > p.bottom);
    if (style === 'hang') assert.ok(a.x < p.x && b.x > p.x && a.x === c.x && a.y === b.y && c.y > b.bottom);
    if (style === 'std') assert.ok(a.x < b.x && b.x < c.x && a.y === b.y && b.y === c.y);
    if (style === 'l' || style === 'r') {
      assert.ok(style === 'l' ? a.x < p.x : a.x > p.x);
      assert.ok(a.x === b.x && b.x === c.x && b.y > a.bottom && c.y > b.bottom);
    }
    checks.push({ style, action, boxes:boxes.map(({x,y,width,height})=>({x,y,width,height})) });
  };

  await resize(1800,1080);
  await open(name);
  await navigate();
  await select('Intake');
  await tab('图示设计');
  await tool('图示文本窗格');
  await wait(button('两者'), 'enable branch layout for a parent');
  await select('Flow check');
  for (const text of Object.values(styles)) assert.equal(await evaluate(`${ui(label(text))}.disabled`), true);
  await select('Intake');
  await mouseClick(button('插入节点'));
  const form = '.form-popover[role="dialog"] form';
  await wait(form, 'open the subordinate insertion form');
  await valueOf(form + ' select[aria-label="位置"]', 'child');
  await valueOf(form + ' input[aria-label="节点文字"]','Third child');
  await mouseClick(form + ' button[type=submit]');
  await waitForForm();
  await until(() => row('Third child'), 'insert an odd subordinate');
  await select('Intake');
  let previous = 'std';
  for (const [key, caption] of Object.entries(styles)) {
    await measure(key,'switch');
    await measure(previous,'undo');
    await measure(key,'redo');
    await shot('pptx-ui60-branch-' + key);
    await saveDocument();
    const file = join(project, name);
    const zip = unzipSync(readFileSync(file));
    assert.ok(Buffer.from(zip['ppt/diagrams/data2.xml']).toString().includes('<dgm:hierBranch val="' + key + '"'));
    await reopenSavedOffice(name, paper(1));
    await edit();
    await navigate();
    await select('Intake');
    await tab('图示设计');
    if (!await evaluate(`Boolean(${ui(pane)})`)) await tool('图示文本窗格');
    await wait(button(caption),'restore the active branch layout');
    await measure(key, 'cold');
    if (savedChecklistSamples) copyFileSync(file,join(savedChecklistSamples, 'pptx-60-smartart-branch-' + key + '.pptx'));
    previous = key;
  }
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples,'smartart-branches.json'),JSON.stringify(checks,null,2));
  passed('U-Q11', 'U-Q12', 'U-Q13', 'U-Q14');
}

export async function checkPptxDiagramConvertDesktop(context) {
  const { evaluate, host, activeDocument, mouseClick, passed, project, reopenSavedOffice, resize, saveDocument,
    savedChecklistSamples, shot, ui, until, waitForForm } = context;
  const { open, deck, history, tab, tool, wait, edit, nextFrame } = pptxGuideDesktopDriver(context);
  const paper = page => '.document-body .slide-surface[data-document-page="' + page + '"]:not([hidden])';
  const frame = page => paper(page) + ' [data-slide-shape="31"]';
  const item = async page => (await deck()).slides[page-1].elements.find(node => node.id === '31');
  const type = (page, value) => until(async () => {
    const shape = await item(page);
    return shape?.type === value && shape;
  }, 'convert slide ' + page + ' to ' + value);
  const select = async (page,label) => {
    const id = (await item(page)).diagram.nodes.find(row => row.text === label).id;
    const marker = paper(page) + ' button[data-slide-diagram-node=' + JSON.stringify(id) + ']';
    await wait(marker,'paint the diagram node ' + label);
    await mouseClick(marker);
    await tab('图示设计');
  };
  const second = async () => {
    await mouseClick('.office-nav [data-slide-number="2"]');
    await wait(frame(2),'open the organization chart');
  };
  const snapshot = {};
  await resize(1760,1090);
  await open(name);
  await select(1,'Gate review');
  await tool('图示文本窗格');
  const add = '.office-properties:not([hidden]) .office-slide-diagram-pane button[aria-label="在后面添加项目"]';
  await wait(add,'enable a fourth process item');
  await mouseClick(add);
  await until(async () => (await item(1)).diagram.semanticOrder.length === 4,'add the fourth item');
  await until(() => evaluate(`${ui(frame(1))}.querySelectorAll('[data-slide-diagram-node]').length === 4`),
    'show all four interactive nodes before converting');
  await nextFrame();
  await select(1,'Gate review');
  await tool('拆为可编辑形状');
  const process = await type(1,'group');
  const inspect = group => {
    assert.equal(group.children.filter(shape => shape.geometry.preset === 'roundRect').length,4);
    assert.deepEqual(group.children.filter(shape => shape.text).map(shape => shape.text),['Intake check','Gate review','Dispatch']);
    assert.ok(group.children.some(shape => shape.geometry.preset === 'rightArrow'));
  };
  inspect(process);
  await history('撤销');
  assert.equal((await type(1,'diagram')).diagram.semanticOrder.length,4);
  await history('重做');
  inspect(await type(1,'group'));
  await tab('对象格式');
  await tool('旋转');
  const form = '.form-popover form';
  await wait(form + ' input[aria-label="角度"]','enter a rotation for the converted group');
  await evaluate(ui(form + ' input[aria-label="角度"]') + '.value = "12"; ' + ui(form) + '.requestSubmit()');
  await waitForForm();
  await until(async () => (await item(1)).rotation === 12,'rotate the converted group');
  await history('撤销');
  await until(async () => (await item(1)).rotation === 0,'undo rotation');
  await history('重做');
  await until(async () => (await item(1)).rotation === 12,'redo rotation');
  await shot('pptx-ui60-process-four-rotated');
  snapshot.process = { rotation:12, ids:process.children.map(node=>node.id) };
  await second();
  await select(2,'Intake');
  const original = (await item(2)).diagram;
  const expected = original.hierarchy.map(node=>[node.title,node.depth-1]);
  assert.equal(expected.length,8);
  assert.deepEqual(expected.at(-1),['',3]);
  await tool('拆为可编辑形状');
  const hierarchy = await type(2,'group');
  const connectors = hierarchy.children.filter(child=>child.geometry?.kind==='custom');
  assert.equal(connectors.length,7);
  assert.ok(connectors.every(shape=>shape.geometry.paths.length));
  snapshot.connectors = connectors.map(node=>node.id);
  await shot('pptx-ui60-hierarchy-shapes');
  await history('撤销');
  const restored = await type(2,'diagram');
  assert.deepEqual(restored.diagram.connections,original.connections);
  await history('重做');
  assert.equal((await type(2,'group')).children.length,hierarchy.children.length);
  await history('撤销');
  await type(2,'diagram');
  await select(2,'Intake');
  await tool('转换为文本');
  const outline = async () => {
    const converted = await type(2,'shape');
    assert.equal(converted.textBox,true);
    const paragraphs = converted.textBody.paragraphs.map(row => [row.text,row.level]);
    assert.deepEqual(paragraphs,expected);
    const data = (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'pptx-agent-ast',
      selector:{scope:'shape',page:2,shapeId:'31'}})).content.pptx;
    assert.equal(data.shape.text,expected.map(([text])=>text).join('\n'));
    await nextFrame();
    assert.equal(await evaluate(`Boolean(${ui(frame(2) + ' [data-slide-diagram]')})`),false);
    return paragraphs;
  };
  await outline();
  await history('撤销');
  assert.deepEqual((await type(2,'diagram')).diagram.connections,original.connections);
  await history('重做');
  snapshot.paragraphs = await outline();
  await shot('pptx-ui60-converted-text');
  await saveDocument();
  const file = join(project,name);
  const zip = unzipSync(readFileSync(file));
  assert.match(Buffer.from(zip['ppt/slides/slide1.xml']).toString(),/rot="720000"/u);
  assert.doesNotMatch(Buffer.from(zip['ppt/slides/slide2.xml']).toString(),/<dgm:relIds/u);
  await reopenSavedOffice(name,paper(1));
  inspect(await type(1,'group'));
  assert.equal((await item(1)).rotation,12);
  await edit();
  await second();
  await outline();
  await shot('pptx-ui60-converted-text-cold');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(file,join(savedChecklistSamples,'pptx-60-smartart-convert.pptx'));
    writeFileSync(join(savedChecklistSamples,'smartart-convert.json'),JSON.stringify(snapshot,null,2));
  }
  passed('U-Q09','U-Q10');
}

export async function checkPptxDiagramInsertDesktop(context) {
  const { evaluate, mouseClick, passed, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, ui, until } = context;
  const { open, deck, history, tab, tool, wait, edit, nextFrame } = pptxGuideDesktopDriver(context);
  const pane = '.office-properties:not([hidden]) .office-slide-diagram-pane';
  const paper = page => '.document-body .slide-surface[data-document-page="' + page + '"]:not([hidden])';
  const marker = (page,id) => paper(page) + ' button[data-slide-diagram-node=' + JSON.stringify(id) + ']';
  const button = label => pane + ' button[aria-label=' + JSON.stringify(label) + ']';
  const model = async page => (await deck()).slides[page-1].elements.find(node => node.id === '31').diagram;
  const select = async (page,title) => {
    const selector = marker(page,(await model(page)).nodes.find(item => item.editable && item.text === title).id);
    await wait(selector,'show ' + title);
    await mouseClick(selector);
    await until(() => evaluate(`${ui(selector)}.getAttribute('aria-pressed')==='true'`),'select ' + title);
  };
  const choices = ['在前面添加项目','在后面添加项目','在上方添加项目','在下方添加项目','添加助理'];
  const results = [];
  async function verify(title,enabled) {
    await wait(button(choices[0]), 'display native insertion buttons');
    const states = [];
    for (const caption of choices) states.push(await evaluate(`!${ui(button(caption))}.disabled`));
    assert.deepEqual(states,enabled);
    results.push({title,enabled:choices.filter((_,index)=>states[index])});
  }
  await resize(1800,1080);
  await open(name);
  await select(1,'Gate review');
  await tab('图示设计');
  await tool('图示文本窗格');
  await verify('Gate review',[true,true,false,false,false]);
  await shot('pptx-ui60-insert-process-options');
  await mouseClick('.office-nav [data-slide-number="2"]');
  await select(2,'Canal dispatch');
  await verify('Canal dispatch',[true,true,false,true,false]);
  await shot('pptx-ui60-insert-root-options');
  const root = (await model(2)).hierarchy[0].id;
  const last = (await model(2)).hierarchy.find(item=>item.title === 'Flow check').id;
  const box = id => evaluate(`${ui(marker(2,id))}.getBoundingClientRect().toJSON()`);
  const expect = async (id,count) => {
    await until(async () => (await model(2)).hierarchy?.length === count, 'insert or restore ' + count + ' semantic nodes');
    await nextFrame();
    if (id) await wait(marker(2,id),'show the inserted node');
  };
  const add = async (caption, target, count) => {
    const prior = (await model(2)).hierarchy;
    await mouseClick(button(caption));
    await expect(null,count+1);
    const entry = (await model(2)).hierarchy.find(item=>!prior.some(old=>old.id===item.id));
    assert.equal(entry.title,'');
    await wait(marker(2,entry.id),'show a new blank node');
    const old = await box(target), fresh = await box(entry.id);
    if (caption === choices[0]) assert.ok(fresh.right < old.left && Math.abs(fresh.y-old.y)<1);
    if (caption === choices[1]) assert.ok(old.right < fresh.left && Math.abs(fresh.y-old.y)<1);
    if (caption === choices[2]) assert.ok(fresh.bottom < old.top);
    if (caption === choices[3]) assert.ok(fresh.top > old.bottom);
    results.push({caption,target,depth:entry.depth,parent:entry.parentId,x:fresh.x,y:fresh.y});
    await history('撤销');
    await expect(null,count);
    assert.deepEqual((await model(2)).hierarchy,prior);
    await history('重做');
    await expect(entry.id,count+1);
    return entry;
  };
  const rootSibling = await add(choices[0],root,8);
  assert.equal(rootSibling.depth,1);
  await shot('pptx-ui60-insert-root-sibling');
  await select(2,'Flow check');
  await verify('Flow check',[true,true,true,true,false]);
  const parent = await add(choices[2],last,9);
  assert.equal((await model(2)).hierarchy.find(node=>node.id===last).parentId,parent.id);
  await select(2,'Flow check');
  const child = await add(choices[3],last,10);
  assert.equal(child.parentId,last);
  await select(2,'Flow check');
  const sibling = await add(choices[1],last,11);
  assert.equal(sibling.parentId,parent.id);
  const before = (await model(2)).hierarchy;
  await shot('pptx-ui60-insert-parent-and-child');
  await saveDocument();
  await reopenSavedOffice(name,paper(1));
  await edit();
  await mouseClick('.office-nav [data-slide-number="2"]');
  await expect(sibling.id,12);
  assert.deepEqual((await model(2)).hierarchy,before);
  await shot('pptx-ui60-insert-hierarchy-cold');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(join(project,name),join(savedChecklistSamples,'pptx-60-insert-hierarchy.pptx'));
    writeFileSync(join(savedChecklistSamples,'smartart-insert.json'),JSON.stringify(results,null,2));
  }
  passed('U-Q03');
}

export async function checkPptxDiagramFormatDesktop(context) {
  const { evaluate, mouseClick, passed, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, ui, until, waitForForm } = context;
  const { open, deck, history, tab, tool, wait, painted, nextFrame } = pptxGuideDesktopDriver(context);
  const slide = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const marker = id => slide + ' button[data-slide-diagram-node=' + JSON.stringify(id) + ']';
  const ribbon = '.document-ribbon:not([hidden]) ';
  const control = caption => ribbon + '[aria-label=' + JSON.stringify(caption) + ']:not(:disabled)';
  const source = async () => (await deck()).slides[0].elements.find(item => item.id === '31').diagram;
  const cards = async () => (await source()).drawing.filter(shape => shape.text);
  const middle = async () => (await cards())[1];
  const paragraph = async () => (await middle()).textBody.paragraphs[0];
  const run = async () => (await paragraph()).runs[0];
  const snapshots = [];
  const set = async (selector,value) => {
    await until(() => evaluate('Boolean(' + ui(selector) + ')'), 'make the control available ' + selector);
    await evaluate(`${ui(selector)}.value=${JSON.stringify(value)};${ui(selector)}.dispatchEvent(new Event('change',{bubbles:true}))`);
  };
  const read = async label => {
    const items = await cards();
    const sample = items.map(item => ({ text:item.text,fill:item.fill.color,outline:item.line.color,
      alignment:item.textBody.paragraphs[0].alignment,bold:!!item.textBody.paragraphs[0].runs[0].bold }));
    snapshots.push({label,cards:sample});
    return sample;
  };
  await resize(1820,1090);
  await open(name);
  const before = await read('initial');
  const gate = (await source()).semanticOrder[1];
  await mouseClick(marker(gate));
  await wait(control('图示格式'),'expose the selected node format tab');
  await tab('图示设计');
  await wait(control('从右向左'),'show process direction');
  await wait(control('提升图示节点').replace(':not(:disabled)',''),'show SmartArt level controls');
  await tab('图示格式');
  await shot('pptx-ui60-diagram-format');
  await tool('节点字体');
  const form = '.form-popover form';
  await wait(form + ' input[aria-label="字号"]','open the selected node font form');
  await evaluate(`(() => {
    const form = ${ui(form)};
    form.querySelector('[aria-label="字体"]').value = 'Verdana';
    form.querySelector('[aria-label="字号"]').value = '16';
    form.requestSubmit();
  })()`);
  await waitForForm();
  await until(async () => (await run()).fontSize === 16,'edit just the selected font');
  await painted();
  assert.equal((await run()).fontFamily,'Verdana');
  await tool('节点加粗');
  await until(async () => (await run()).bold,'set node bold');
  await painted();
  await tool('节点左对齐');
  await until(async () => (await paragraph()).alignment === 'left','set node paragraph alignment');
  await painted();
  await set(control('对齐文本'),'bottom');
  await until(async () => (await middle()).textBody.properties.anchor === 'bottom','align within the selected node');
  await painted();
  await set(control('节点填充'),'#235478');
  await until(async () => (await middle()).fill.color === '#235478','set a direct node fill');
  await painted();
  await tool('强调色 1节点样式');
  await until(async () => (await middle()).fill.scheme === 'accent1','apply a scheme-linked style');
  await painted();
  await set(control('节点轮廓'),'#3498ff');
  await until(async () => (await middle()).line.color === '#3498FF','apply direct outline');
  await painted();
  await history('撤销');
  await until(async () => (await middle()).line.color === '#FFFFFF','undo selected outline');
  await painted();
  await history('重做');
  await until(async () => (await middle()).line.color === '#3498FF','redo selected outline');
  await painted();
  const styled = await read('styled');
  assert.deepEqual([styled[0],styled[2]],[before[0],before[2]]);
  await shot('pptx-ui60-direct-node-paint');
  await tab('图示设计');
  await set(control('图示配色'),'accent3');
  await until(async () => (await source()).appearance.palette === 'accent3','switch palette after direct formatting');
  await painted();
  const palette = await read('diagram palette');
  assert.deepEqual(palette.map(item=>item.fill),['#9BBB59','#B23E35','#9BBB59']);
  await tab('设计');
  await tool('更换母版配色');
  await wait(form + ' input[aria-label="强调色 2"]','select the mapped theme slot for accent1');
  await evaluate(`${ui(form + ' input[aria-label="强调色 2"]')}.value = '#285ba9';${ui(form)}.requestSubmit()`);
  await waitForForm();
  await until(async () => (await middle()).fill.color === '#285BA9','map direct scheme color via master accent2');
  await painted();
  const remapped = await read('master palette');
  assert.deepEqual(remapped.map(item=>item.fill),['#9BBB59','#285BA9','#9BBB59']);
  assert.equal(remapped[1].outline,'#3498FF');
  await painted();
  await shot('pptx-ui60-remapped-direct-node');
  await saveDocument();
  const file = join(project,name);
  await reopenSavedOffice(name,slide);
  await nextFrame();
  assert.deepEqual(await read('cold'),remapped);
  assert.equal((await run()).fontFamily,'Verdana');
  assert.equal((await run()).fontSize,16);
  assert.equal((await middle()).textBody.properties.anchor,'bottom');
  await shot('pptx-ui60-node-format-cold');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(file,join(savedChecklistSamples,'pptx-60-node-format.pptx'));
    writeFileSync(join(savedChecklistSamples,'smartart-format.json'),JSON.stringify(snapshots,null,2));
  }
  passed('U-Q01','U-Q08');
}

const tone = 'pptx-53-harbor-cue.wav';
export const pptxDiagramMenuFixtures = [name,tone];

export async function checkPptxDiagramMenuDesktop(context) {
  const { evaluate, mouseClick, mousePoint, hit, call, passed, project, reopenSavedOffice, resize, saveDocument,
    savedChecklistSamples, shot, ui, until } = context;
  const { open, deck, history, tab, tool, wait, painted, nextFrame } = pptxGuideDesktopDriver(context);
  const paper = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const marker = id => paper + ' [data-slide-shape="31"] button[data-slide-diagram-node=' + JSON.stringify(id) + ']';
  const pane = '.office-properties:not([hidden]) .office-slide-diagram-pane';
  const field = pane + ' input[aria-label="节点文字"]';
  const read = async () => (await deck()).slides[0].elements;
  const source = async () => (await read()).find(item=>item.id==='31').diagram;
  const item = caption => '[role="menuitem"][aria-label=' + JSON.stringify(caption) + ']';
  const right = async selector => {
    const point = await mousePoint(selector);
    for (const type of ['mousePressed','mouseReleased']) await call('Input.dispatchMouseEvent',{
      type,button:'right',buttons:type==='mousePressed'?2:0,x:point.x,y:point.y,clickCount:1,
    });
  };
  const result = {};
  await resize(1810,1090);
  await open(name);
  const gate = (await source()).semanticOrder[1];
  await right(marker(gate));
  await wait(item('编辑文字'),'right-click a graphical node');
  await shot('pptx-ui60-node-menu');
  await mouseClick(item('编辑文字'));
  await wait(field,'show the selected node editor');
  await mouseClick(field);
  assert.equal(await evaluate(`${ui(field)}.value`),'Gate review');
  await evaluate(`${ui(field)}.setSelectionRange(5,11)`);
  await call('Input.insertText',{text:'inspection'});
  assert.equal(await evaluate(`${ui(field)}.value`),'Gate inspection');
  assert.equal((await source()).labels[1],'Gate review');
  await right(field);
  const captions = ['升级','降级','前移','后移','字体','段落','退出文本编辑','设置对象格式'];
  for (const caption of captions) await wait(item(caption),'offer '+caption+' in the text context menu');
  await shot('pptx-ui60-node-text-menu');
  result.captions = captions;
  await mouseClick(item('前移'));
  await until(async ()=>(await source()).semanticOrder[0]===gate, 'move the same node and commit its draft');
  await painted();
  assert.deepEqual((await source()).labels,['Gate inspection','Intake check','Dispatch']);
  await history('撤销');
  await until(async ()=>(await source()).labels[1]==='Gate review','restore previous semantic text and position');
  await painted();
  await history('重做');
  await until(async ()=>(await source()).labels[0]==='Gate inspection','restore edited text and new position');
  await painted();
  await right(marker(gate));
  await wait(item('后移'),'offer moving a process item later');
  await mouseClick(item('后移'));
  await until(async ()=>(await source()).labels[1]==='Gate inspection','move one position later');
  await painted();
  result.order = (await source()).labels;
  assert.equal((await source()).semanticOrder[1],gate);
  await tab('插入');
  await tool('音频');
  const picker = '.path-picker[open]';
  await hit('select the local audio file', picker + ' .path-picker-row[data-path=' + JSON.stringify(join(project,tone)) + ']');
  await hit('confirm the selected audio file', picker + ' .path-picker-accept:not(:disabled)');
  const audio = await until(async ()=>(await read()).find(item=>item.type==='audio'),'insert a second native object');
  await painted();
  const selectMenu = async () => {
    await mouseClick(marker((await source()).semanticOrder[2]));
    await nextFrame();
    await tab('图示设计');
    await tool('选择');
    await wait(item('全选'),'present the diagram selection menu');
  };
  const selected = () => evaluate(`Array.from(${ui(paper)}.querySelectorAll('.office-active-object[data-slide-shape]'),node => node.dataset.slideShape).sort()`);
  await selectMenu();
  await shot('pptx-ui60-diagram-select-menu');
  await mouseClick(item('全选'));
  await nextFrame();
  result.all = await selected();
  assert.deepEqual(result.all,['31',audio.id].sort());
  await selectMenu();
  await mouseClick(item('选择音频'));
  await nextFrame();
  result.audio = await selected();
  assert.deepEqual(result.audio,[audio.id]);
  await selectMenu();
  await mouseClick(item('选择窗格'));
  await wait('.office-properties:not([hidden]) .office-slide-selection-list','open the slide selection pane');
  await selectMenu();
  await mouseClick(item('鼠标选择模式'));
  await nextFrame();
  assert.deepEqual(await selected(),['31']);
  assert.equal(await evaluate(`${ui(paper)}.querySelectorAll('[data-slide-diagram-node][aria-pressed="true"]').length`),0);
  await saveDocument();
  const file = join(project,name);
  await reopenSavedOffice(name,paper);
  assert.deepEqual((await source()).labels,result.order);
  assert.equal((await source()).semanticOrder[1],gate);
  assert.ok((await read()).some(item => item.type === 'audio' && item.id === audio.id));
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(file,join(savedChecklistSamples,'pptx-60-node-menu.pptx'));
    writeFileSync(join(savedChecklistSamples,'smartart-menu.json'),JSON.stringify(result,null,2));
  }
  passed('U-Q02','U-Q16');
}

export async function checkPptxDiagramGalleryDesktop(context) {
  const { evaluate, mouseClick, passed, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, ui, until } = context;
  const { open, deck, status, cancel, history, tab, tool, wait, painted, nextFrame } = pptxGuideDesktopDriver(context);
  const paper = page => '.document-body .slide-surface[data-document-page="' + page + '"]:not([hidden])';
  const marker = (page,id) => paper(page) + ' button[data-slide-diagram-node=' + JSON.stringify(id) + ']';
  const source = async (page=1) => (await deck()).slides[page-1].elements.find(item=>item.id==='31').diagram;
  const cards = async () => (await source()).drawing.filter(item=>item.text);
  const panel = '[role=dialog][data-diagram-gallery]';
  const tile = value => panel+' [data-diagram-option='+JSON.stringify(value)+']';
  const gallery = async (name, count) => {
    await tool(name);
    await wait(panel,'open '+name);
    await evaluate(`Promise.all(${ui(panel)}.getAnimations().map(key=>key.finished)).then(()=>true)`);
    assert.equal(await evaluate(`${ui(panel)}.querySelectorAll('[data-diagram-option]').length`),count);
    assert.equal(await evaluate(`${ui(panel)}.querySelectorAll('[aria-pressed="true"]').length`),1);
  };
  const result = {};
  const pick = async (value,check) => {
    await mouseClick(tile(value));
    await until(check,'apply '+value);
    await painted();
  };
  const palette = async () => (await source()).appearance.palette;
  const style = async () => (await source()).appearance.quickStyle;
  const arrow = async preset => (await source()).drawing.some(shape=>shape.geometry?.preset===preset);
  const measure = async () => ({
    colors:(await cards()).map(item=>item.fill.color),
    schemes:(await cards()).map(item=>item.fill.scheme),
    shadows:(await cards()).map(item=>item.effects.filter(effect=>effect.type==='outerShdw')),
    labels:(await source()).labels,
  });
  await resize(1880,1130);
  await open(name);
  const before = await source();
  await mouseClick(marker(1,before.semanticOrder[1]));
  await nextFrame();
  await tab('图示设计');
  result.initialRevision = (await status()).revision;
  for (const [name,count] of [['布局库',4],['更改颜色',24],['图示样式',3]]) {
    await gallery(name,count);
    await shot('pptx-ui60-gallery-'+count);
    await cancel();
    await until(()=>evaluate('!'+ui(panel)),'dismiss '+name);
    assert.equal((await status()).revision,result.initialRevision);
    assert.deepEqual((await source()).appearance,before.appearance);
  }
  result.cancelledRevision=(await status()).revision;
  await gallery('更改颜色',24);
  await pick('cycle135',async ()=>await palette()==='cycle135');
  result.colors=await measure();
  assert.deepEqual(result.colors.schemes,['accent1','accent3','accent5']);
  assert.deepEqual(result.colors.colors,['#B23E35','#9BBB59','#4BACC6']);
  await history('撤销');
  await until(async ()=>await palette()==='accent1','undo cycle colors');
  await painted();
  await history('重做');
  await until(async ()=>await palette()==='cycle135','redo cycle colors');
  await painted();
  await gallery('图示样式',3);
  await pick('raised',async ()=>await style()==='raised');
  result.raised=await measure();
  assert.ok(result.raised.shadows.every(group=>group.length===1));
  await history('撤销');
  await until(async ()=>await style()==='flat','undo shadow appearance');
  await painted();
  await history('重做');
  await until(async ()=>await style()==='raised','redo shadow appearance');
  await painted();
  await gallery('布局库',4);
  await pick('vertical-rtl',()=>arrow('upArrow'));
  assert.deepEqual(await measure(),result.raised);
  const positions = await Promise.all(before.semanticOrder.map(id=>evaluate(`${ui(marker(1,id))}.getBoundingClientRect().y`)));
  assert.ok(positions[0]>positions[1] && positions[1]>positions[2]);
  result.reversedVertical=positions;
  await shot('pptx-ui60-gallery-up');
  await history('撤销');
  await until(()=>arrow('rightArrow'),'restore horizontal layout and direction together');
  await painted();
  await history('重做');
  await until(()=>arrow('upArrow'),'redo vertical reversed layout');
  await painted();
  assert.deepEqual(await measure(),result.raised);
  await mouseClick('.office-nav [data-slide-number="2"]');
  await wait(paper(2),'show the organization chart');
  const entry = async title => (await source(2)).hierarchy.find(row=>row.title===title);
  await mouseClick(marker(2,(await entry('Intake')).id));
  await nextFrame();
  await tab('图示设计');
  await gallery('布局库',4);
  await shot('pptx-ui60-gallery-branches');
  await mouseClick(tile('r'));
  await until(async ()=>(await entry('Intake')).branchLayout==='r','switch one organization branch');
  await nextFrame();
  result.branches=(await source(2)).hierarchy.filter(item=>item.branchLayout).map(item=>[item.title,item.branchLayout]);
  assert.ok(result.branches.every(([name,mode])=>mode===(name==='Intake'?'r':'std')));
  await history('撤销');
  await until(async ()=>(await entry('Intake')).branchLayout==='std','undo branch layout');
  await nextFrame();
  await history('重做');
  await until(async ()=>(await entry('Intake')).branchLayout==='r','redo branch layout');
  await nextFrame();
  await saveDocument();
  const file=join(project,name);
  const parts=unzipSync(readFileSync(file));
  const xml=key=>Buffer.from(parts['ppt/diagrams/'+key+'1.xml']).toString();
  assert.match(xml('colors'),/palette\/cycle135/u);
  assert.match(xml('quickStyle'),/quickstyle\/raised/u);
  assert.match(xml('drawing'),/prst="upArrow"/u);
  await reopenSavedOffice(name,paper(1));
  assert.ok(await arrow('upArrow'));
  assert.deepEqual(await measure(),result.raised);
  assert.equal((await entry('Intake')).branchLayout,'r');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(file,join(savedChecklistSamples,'pptx-60-galleries.pptx'));
    writeFileSync(join(savedChecklistSamples,'smartart-galleries.json'),JSON.stringify(result,null,2));
  }
  passed('U-Q06','U-Q07');
}
