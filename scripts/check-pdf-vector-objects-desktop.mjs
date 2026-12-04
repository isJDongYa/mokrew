import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { height, originalProbes, vectorAppearanceFixture, vectorAppearanceProbes, vectorAppearanceSpecs,
  vectorFixture, width } from './pdf-vector-objects-fixture.mjs';
import { formFixture, formProbes, repeated, reusable } from './pdf-form-objects-fixture.mjs';

export const pdfVectorFixtures = [vectorFixture];
export const pdfVectorAppearanceFixtures = [vectorAppearanceFixture];
export const pdfFormObjectFixtures = [formFixture];

const stage = '.pdf-stage[data-page="1"]:not([hidden])';
const canvas = stage + ' canvas.pdf-page';
const field = (label, type = 'input') => '.form-popover ' + type + '[aria-label="' + label + '"]';
function vectorTools({ call, evaluate, hit, ui, until, waitForForm }) {
  async function checkPixels(probes) {
    const pixel = ([x, y]) => `[...context.getImageData(Math.floor(paper.width*${x/width}),Math.floor(paper.height*${1-y/height}),1,1).data]`;
    let actual;
    try {
      await until(async () => {
        actual = await evaluate(`(() => {
          const paper=${ui(canvas)};
          if(!paper?.width || !paper.height) return;
          const context=paper.getContext('2d');
          return [${probes.map(pixel)}];
        })()`);
        return actual && probes.every(([, , color], index) => {
          const sample = actual[index];
          const alpha = sample[3] / 255;
          return color.every((component, channel) => Math.abs(sample[channel] * alpha + 255 * (1 - alpha) - component) < 9);
        });
      }, 'paint correct colors in the visible PDF');
    } catch (error) { throw new Error(`${error.message}: ${JSON.stringify({ probes, actual })}`, { cause:error }); }
  }

  async function point(x, y) {
    return until(() => evaluate(`(() => {
      const paper=${ui(canvas)};
      if(!paper) return;
      const rect=paper.getBoundingClientRect();
      const x=rect.left+rect.width*${x/width},y=rect.top+rect.height*${1-y/height};
      return document.elementFromPoint(x,y)?.closest(${JSON.stringify(stage)}) ? {x,y} : undefined;
    })()`), 'expose a point in the visible page');
  }

  async function enterEditor() {
    await hit('fit the page for shape editing', 'button[aria-label="适应整页"]');
    await hit('enter the PDF editor', 'button.document-mode[aria-label="编辑"]');
    await hit('open the native edit ribbon', '[role=tab][aria-label="编辑"]');
  }

  async function choose(x, y, selector, caption = '自由路径') {
    const target = await point(x, y);
    await call('Input.dispatchMouseEvent', { type:'mousePressed', button:'left', buttons:1, clickCount:1, ...target });
    await call('Input.dispatchMouseEvent', { type:'mouseReleased', button:'left', clickCount:1, ...target });
    await until(() => evaluate(`${ui('.pdf-selection-status')}?.textContent === ${JSON.stringify(caption)} && Boolean(${ui(selector)})`),
      'select the object and await its editing ribbon');
  }

  async function submit() {
    await evaluate(ui('.form-popover form') + '.requestSubmit()');
    await waitForForm();
  }
  return { checkPixels, choose, enterEditor, point, submit };
}

export async function checkPdfVectorDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, openOffice, passed, project, reopenSavedOffice, resize,
    saveDocument, savedChecklistSamples, shot, ui, until, valueOf } = context;
  const { checkPixels, choose, enterEditor, point, submit } = vectorTools(context);
  const source = join(project, vectorFixture);
  const original = readFileSync(source);
  const added = [[157, 199, [255, 0, 0]], [112, 199, [0, 0, 255]], [104, 199, [255, 255, 255]]];
  await resize(1440, 1000);
  await openOffice(vectorFixture, canvas);
  await checkPixels(originalProbes);
  await enterEditor();
  const bottomLeft = await point(112, 163);
  const topRight = await point(213, 235);
  await call('Input.dispatchMouseEvent', { type:'mousePressed', button:'left', buttons:1, clickCount:1, ...bottomLeft });
  await call('Input.dispatchMouseEvent', { type:'mouseMoved', buttons:1, ...topRight });
  await call('Input.dispatchMouseEvent', { type:'mouseReleased', button:'left', clickCount:1, ...topRight });
  await until(() => evaluate(`Boolean(${ui(stage+' .pdf-area-selection')})`), 'drag the target region');
  await until(() => evaluate(`${ui('.pdf-selection-status')}?.textContent === '区域'`), 'load selection-specific ribbon controls');
  await hit('insert native vector shape', 'button[aria-label="插入矢量形状"]:not(:disabled)');
  const region = await evaluate(`[${['左侧 X（pt）','底部 Y（pt）','宽度（pt）','高度（pt）'].map(label => `Number(${ui(field(label))}?.value)`)}]`);
  assert.ok([112, 163, 101, 72].every((value, index) => Math.abs(region[index] - value) < 1), JSON.stringify(region));
  await valueOf(field('填充色'), '#ff0000');
  await valueOf(field('边框色'), '#0000ff');
  await valueOf(field('边框宽度（pt）'), '6');
  await submit();
  await checkPixels(added);
  await shot('checklist-pdf-80-native-vector-insert');
  await saveDocument();
  const saved = readFileSync(source);
  assert.ok(saved.length > original.length);
  assert.deepEqual(saved.subarray(0, original.length), original);
  assert.match(saved.subarray(original.length).toString('latin1'), /\/EchoInkVectorShape \/rectangle/);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive:true });
    writeFileSync(join(savedChecklistSamples, 'pdf-80-native-vector-desktop-saved-reopened.pdf'), saved);
  }
  await reopenSavedOffice(vectorFixture, canvas);
  await checkPixels([...originalProbes.slice(0, 2), ...added]);
  await enterEditor();
  await choose(157, 199, '.pdf-selection-status');
  const snap = (await host.runtime.dispatch('document.preview', { id:await activeDocument(), page:1, textHitGeometry:true })).content;
  assert.equal(snap.pages[0].pathHits.length, 1);
  await shot('checklist-pdf-80-native-vector-reopened');
  passed('PDF-E092');
}

export async function checkPdfVectorAppearanceDesktop(context) {
  const { activeDocument, hit, host, openOffice, passed, project, reopenSavedOffice, resize,
    saveDocument, savedChecklistSamples, shot, valueOf } = context;
  const { checkPixels, choose, enterEditor, submit } = vectorTools(context);
  const source = join(project, vectorAppearanceFixture);
  const original = readFileSync(source);
  const probes = vectorAppearanceProbes;
  const outline = 'button[aria-label="设置对象边框"]:not(:disabled)';
  const stacking = 'button[aria-label="对象层次"]:not(:disabled)';
  const persist = async phase => {
    await saveDocument();
    const bytes = readFileSync(source);
    assert.ok(bytes.length > original.length);
    assert.deepEqual(bytes.subarray(0, original.length), original);
    if (savedChecklistSamples) {
      mkdirSync(savedChecklistSamples, { recursive:true });
      writeFileSync(join(savedChecklistSamples, `pdf-83-native-vector-${phase}.pdf`), bytes);
    }
    return bytes;
  };
  const place = async (spec, color) => {
    await hit('show vector placement form', 'button[aria-label="插入矢量形状"]:not(:disabled)');
    await valueOf(field('形状', 'select'), spec.shape);
    await valueOf(field('绘制方式', 'select'), 'fill');
    await valueOf(field('填充色'), color);
    for (const [key, label] of [['x','左侧 X（pt）'],['y','底部 Y（pt）'],['width','宽度（pt）'],['height','高度（pt）']]) {
      await valueOf(field(label), String(spec[key]));
    }
    await submit();
  };
  const order = async label => {
    await choose(148, 123, stacking);
    await hit('open selected object stacking', stacking);
    await hit('choose object stacking action', '[role=menuitem][aria-label="' + label + '"]');
  };
  await resize(1440, 1000);
  await openOffice(vectorAppearanceFixture, canvas);
  await checkPixels(probes.original);
  await enterEditor();
  await choose(40, 89, outline);
  await hit('apply outline to the selected original path', outline);
  await valueOf(field('边框色'), '#ff00ff');
  await valueOf(field('边框宽度（pt）'), '6');
  await submit();
  await checkPixels(probes.outline);
  await shot('checklist-pdf-83-outline-preserves-hole');
  await place(vectorAppearanceSpecs[0], '#ff0000');
  await place(vectorAppearanceSpecs[1], '#0000ff');
  await checkPixels(probes.inserted);
  await order('置于底层');
  await checkPixels(probes.behind);
  const behind = await persist('behind-reopened');
  assert.match(behind.subarray(original.length).toString('latin1'), /\bB\*/u);
  await reopenSavedOffice(vectorAppearanceFixture, canvas);
  await checkPixels([...probes.outline, ...probes.behind]);
  await shot('checklist-pdf-83-vector-sent-behind-reopened');
  await enterEditor();
  await order('置于顶层');
  await checkPixels(probes.front);
  await persist('front-reopened');
  await reopenSavedOffice(vectorAppearanceFixture, canvas);
  await checkPixels([...probes.outline, ...probes.front]);
  await enterEditor();
  await choose(148, 123, stacking);
  const snapshot = (await host.runtime.dispatch('document.preview', { id:await activeDocument(), page:1, textHitGeometry:true })).content;
  assert.equal(snapshot.pages[0].pathHits.filter(item => item.source.vectorLayer).length, 2);
  await shot('checklist-pdf-83-vector-brought-front-reopened');
  passed('PDF-E090', 'PDF-E091');
}

export async function checkPdfFormObjectsDesktop(context) {
  const { activeDocument, evaluate, hit, host, openOffice, passed, project, reopenSavedOffice, resize,
    saveDocument, savedChecklistSamples, shot, ui, until, valueOf } = context;
  const { checkPixels, choose, enterEditor, submit } = vectorTools(context);
  const source = join(project, formFixture);
  const original = readFileSync(source);
  const button = label => 'button[aria-label="' + label + '"]:not(:disabled)';
  const detach = button('复制独立资源');
  const fill = button('修改独立图形填充');
  const place = button('再次放置所选图形');
  const remove = button('删除选中图形');
  const putShape = async (caption, spec, color) => {
    await hit(caption, button(caption));
    await valueOf(field('形状', 'select'), spec.shape);
    await valueOf(field('绘制方式', 'select'), 'fill');
    await valueOf(field('填充色'), color);
    for (const [key, label] of [['x','左侧 X（pt）'],['y','底部 Y（pt）'],['width','宽度（pt）'],['height','高度（pt）']]) {
      await valueOf(field(label), String(spec[key]));
    }
    await submit();
  };
  const current = async () => (await host.runtime.dispatch('document.preview', {
    id:await activeDocument(), page:1, textHitGeometry:true,
  })).content.pages[0].formHits.map(item => item.source);
  await resize(1440, 1000);
  await openOffice(formFixture, canvas);
  await checkPixels(formProbes.source);
  await enterEditor();
  assert.deepEqual((await current()).map(item=>[item.streamObjectNumber, item.streamIndex, item.formObjectNumber]), [[4,0,6], [4,2,6]]);
  await choose(64, 198, detach, '复用图形');
  await evaluate(`${ui(canvas)}.dataset.beforeDetach='true'`);
  await hit('copy only the selected visible Form occurrence', detach);
  await until(async () => (await current())[0]?.privateResources, 'commit the copied Form resource graph');
  await until(() => evaluate(`Boolean(${ui(canvas)}) && ${ui(canvas)}.dataset.beforeDetach !== 'true'`),
    'redraw the PDF paper with detached instance provenance');
  await choose(64, 198, fill, '复用图形');
  await hit('edit fill on the independent Form', fill);
  await valueOf(field('填充色'), '#009940');
  await submit();
  await checkPixels(formProbes.private);
  await shot('checklist-pdf-84-one-instance-changed');

  await putShape('插入可复用图形', reusable, '#991acc');
  await checkPixels([formProbes.authored[0]]);
  await choose(75, 58, place, '复用图形');
  await hit('reuse native Form XObject in another place', place);
  await valueOf(field('左侧 X（pt）'), String(repeated.x));
  await valueOf(field('底部 Y（pt）'), String(repeated.y));
  await submit();
  await checkPixels([...formProbes.private, ...formProbes.authored]);
  await saveDocument();
  const saved = readFileSync(source);
  assert.ok(saved.length > original.length);
  assert.deepEqual(saved.subarray(0, original.length), original);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive:true });
    writeFileSync(join(savedChecklistSamples, 'pdf-84-shared-form-desktop-reopened.pdf'), saved);
  }
  await reopenSavedOffice(formFixture, canvas);
  await checkPixels([...formProbes.private, ...formProbes.authored]);
  await enterEditor();
  const [first, sibling, created, repeatedPlacement] = await current();
  assert.equal(sibling.formObjectNumber, 6);
  assert.notEqual(first.formObjectNumber, sibling.formObjectNumber);
  assert.equal(first.privateResources, true);
  assert.equal(created.formObjectNumber, repeatedPlacement.formObjectNumber);
  assert.equal(created.reusableShape, 'triangle');
  await choose(195, 58, place, '复用图形');
  await shot('checklist-pdf-84-shared-form-reopened');
  passed('PDF-E093', 'PDF-E094', 'PDF-V135');

  await choose(195, 58, remove, '复用图形');
  await hit('delete only the selected repeated instance', remove);
  await checkPixels([...formProbes.private, formProbes.authored[0], [195,58,[255,255,255]]]);
  const extra = {shape:'rectangle', x:316, y:48, width:78, height:46};
  await putShape('插入矢量形状', extra, '#e58b20');
  await checkPixels([[351,70,[229,139,32]]]);
  await choose(351, 70, remove);
  await hit('delete the selected vector path', remove);
  await checkPixels([[351,70,[255,255,255]]]);
  await saveDocument();
  const deleted = readFileSync(source);
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'pdf-84-selected-objects-deleted-reopened.pdf'), deleted);
  await reopenSavedOffice(formFixture, canvas);
  await checkPixels([...formProbes.private, formProbes.authored[0], [195,58,[255,255,255]], [351,70,[255,255,255]]]);
  await shot('checklist-pdf-84-deletions-reopened');
  passed('PDF-E096');
}
