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
import { copyFileSync, readFileSync, renameSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';

const layers = 'pptx-02-shapes-groups-and-layering.pptx';
const text = 'pptx-03-text-anchors-and-scripts.pptx';
const pictures = 'pptx-69-image-only-shoreline-report.pptx';
const missing = 'pptx-render-missing-picture-69.pptx';
export const pptxAstRenderFixtures = [layers, text, pictures, missing];

const surface = '.office-center .document-body .slide-surface';
const page = number => surface + '[data-document-page="' + number + '"]:not([hidden])';
const shape = (number, id) => page(number) + ' [data-slide-text-object="slide:' + id + '"]';
const mini = number => '[data-slide-number="' + number + '"] .slide-surface';
const reading = '.document-reading-controls:not([hidden])';
const addReference = '[role="menuitem"][aria-label="添加到会话"]';
const edit = 'button.document-mode[aria-label="编辑"]';
const singleView = reading + ' button[aria-label="单页查看"]';

export async function checkPptxAstRenderDesktop({
  openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, hit, resize, shot,
  valueOf, ui, call, host, project, tree, referenceDraft, savedChecklistSamples, passed, toggleMax,
}) {
  const dispatch = (action, args) => host.runtime.dispatch(action, args);
  const get = async () => dispatch('document.preview', { id: await activeDocument() });
  const status = async () => dispatch('document.status', { id: await activeDocument() });
  const shown = (selector, label) => until(() => evaluate('Boolean(' + ui(selector) + ')'), label);
  const version = selector => evaluate(ui(selector) + '?.dataset.documentRevision');
  const loaded = (selector, revision) => until(async () => await version(selector) === String(revision),
    'fully paint revision ' + revision + ' at ' + selector);
  const picture = selector => until(() => evaluate(`Boolean(${ui(selector)}?.naturalWidth > 1)`), 'decode actual slide image');
  const module = path => import(pathToFileURL(join(tree, 'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime', path)).href);
  const [{ createPptxDocumentSession }, { projectPptxPresentationAst }] = await Promise.all([
    module('session.js'), module('render/presentationProjection.js'),
  ]);
  const { readOfficeSelection } = await import(pathToFileURL(
    join(tree, 'node_modules/@mokrew/growth.documents/dist/reference-selection.js')).href);
  const excerpt = reference => readOfficeSelection(async fields =>
    (await dispatch('document.preview', { ...fields, id: reference.documentId })).content, reference.anchor, true);
  const command = async command => dispatch('document.command', {
    id: await activeDocument(), revision: (await status()).revision, command,
  });
  const saveWitness = (file, name = file) => {
    if (savedChecklistSamples) copyFileSync(join(project, file), join(savedChecklistSamples, name));
  };
  const writeProof = (file, details) => {
    if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, file), JSON.stringify(details, null, 2) + '\n');
  };
  async function enterEdit() {
    if ((await status()).mode !== 'edit') await hit('open the presentation editor', edit);
    await until(async () => (await status()).mode === 'edit', 'enter native edit mode');
    await loaded(page(1), (await status()).revision);
  }
  async function jump(number, target) {
    if (await evaluate('Boolean(' + ui(reading) + ')')) {
      await valueOf(reading + ' input[aria-label="页码"]', String(number));
    } else {
      await hit('go to native slide ' + number, '[data-slide-number="' + number + '"]');
    }
    await shown(target ?? page(number), 'paint the requested slide ' + number);
    await loaded(page(number), (await status()).revision);
  }
  async function openFirst(file) {
    await openOffice(file, surface + '[data-document-page]');
    await jump(1);
  }
  async function contextReference(selector, documentId, slideId, shapeId) {
    await evaluate(`(() => {
      const target = ${ui(selector)};
      const area = target.getBoundingClientRect();
      target.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true, button: 2,
        clientX: area.left + 5, clientY: area.top + 5 }));
    })()`);
    await hit('capture the rendered native PPTX selection', addReference);
    return until(async () => (await referenceDraft()).find(ref =>
      ref.documentId === documentId && ref.anchor?.slideId === slideId && ref.anchor?.shapes?.includes(shapeId)),
    'reference resolves to AST shape ' + shapeId).catch(async cause => {
      const notice = await evaluate(`${ui('#notice')}?.innerText`);
      const drafts = (await dispatch('workbench.list')).filter(item => item.kind === 'composer').map(item => ({
        workspaceId: item.workspaceId, session: Boolean(item.sessionId),
        targets: (item.value.references ?? []).filter(ref => ref.documentId === documentId).map(ref => ref.anchor),
      }));
      throw new Error(`Could not capture selection ${slideId}/${shapeId}: ${JSON.stringify({ notice, drafts })}`, { cause });
    });
  }
  async function geometry(selector) {
    return evaluate(`(() => {
      const node = ${ui(selector)}, surface = node.closest('.slide-surface');
      const bounds = node.getBoundingClientRect(), paper = surface.getBoundingClientRect();
      return { fraction: (bounds.left - paper.left)/paper.width, width: bounds.width/paper.width };
    })()`);
  }

  async function checkSnapshots() {
    const path = join(project, layers);
    const disk = readFileSync(path);
    const native = createPptxDocumentSession(path, disk);
    const root = native.ast();
    const beforePure = JSON.stringify(root);
    const { presentation: projected } = projectPptxPresentationAst({ ast: root, filePath: layers });
    assert.deepEqual(projected.slides.map(slide => slide.id), root.presentation.slides.map(slide => slide.id));
    assert.deepEqual(projected.layouts.map(layout => layout.partPath), root.presentation.layouts.map(layout => layout.partPath));
    assert.ok(root.presentation.layouts.some(layout => Object.hasOwn(layout, 'themeSource')));
    assert.ok(projected.layouts.every(layout => !Object.hasOwn(layout, 'themeSource')));
    assert.equal(JSON.stringify(root), beforePure);
    native.close();

    await openFirst(layers);
    const before = await get();
    await loaded(page(1), before.document.revision);
    const deck = before.content.presentation;
    assert.equal(deck.slides[0].id, await evaluate(ui(page(1)) + '?.dataset.slideId'));
    const shapeOrder = await evaluate(`Array.from(${ui(page(1))}.querySelectorAll(':scope > [data-slide-text-object]'),
      node => node.dataset.slideTextObject.slice(6))`);
    assert.deepEqual(shapeOrder, deck.slides[0].elements.map(element => element.id));
    const overlap = await evaluate(`(() => {
      const a = ${ui(shape(1, '5'))}.getBoundingClientRect(), b = ${ui(shape(1, '6'))}.getBoundingClientRect();
      const left = Math.max(a.left,b.left), right = Math.min(a.right,b.right);
      const top = Math.max(a.top,b.top), bottom = Math.min(a.bottom,b.bottom);
      if (right <= left || bottom <= top) return [];
      return [...new Set(document.elementsFromPoint((left + right)/2,(top + bottom)/2)
        .map(node=>node.closest('[data-slide-text-object]')?.dataset.slideTextObject).filter(Boolean))];
    })()`);
    assert.ok(overlap.includes('slide:5') && overlap.includes('slide:6'));
    assert.ok(overlap.indexOf('slide:6') < overlap.indexOf('slide:5'));

    await enterEdit();
    const editing = await get();
    assert.deepEqual(editing.content.presentation.slides[0].elements, deck.slides[0].elements);
    await loaded(mini(1), editing.document.revision);
    const start = await geometry(shape(1, '6'));
    const upper = deck.slides[0].elements.find(item => item.id === '6');
    const delta = 380_000;
    const result = await command({ kind: 'presentation.setShapeTransform', slideId: deck.slides[0].id,
      shapeId: upper.id, bounds: { ...upper.bounds, x: upper.bounds.x + delta } });
    await loaded(page(1), result.revision);
    await loaded(mini(1), result.revision);
    const painted = await geometry(shape(1, '6'));
    assert.ok(Math.abs(painted.fraction - start.fraction - delta / deck.slideSize.width) < .004, JSON.stringify({ start, painted }));
    assert.ok(Math.abs(painted.width - start.width) < .004);
    const viewed = await get();
    const edited = viewed.content.presentation.slides[0].elements.find(item => item.id === upper.id);
    assert.equal(edited.bounds.x, upper.bounds.x + delta);
    assert.equal(viewed.document.revision, result.revision);
    assert.deepEqual(readFileSync(path), disk);
    const thumbnailOrder = await evaluate(`Array.from(${ui(mini(1))}.querySelectorAll(':scope > .slide-shape'),
      node => node.querySelector(':scope > .slide-text-box')?.textContent.trim() ?? '')`);
    const currentOrder = await evaluate(`Array.from(${ui(page(1))}.querySelectorAll(':scope > .slide-shape'),
      node => node.querySelector(':scope > .slide-text-box')?.textContent.trim() ?? '')`);
    assert.deepEqual(thumbnailOrder, currentOrder);
    await shot('pptx-02-current-ast-and-thumbnail');

    await saveDocument();
    await reopenSavedOffice(layers, page(1));
    const saved = createPptxDocumentSession(path, readFileSync(path));
    const renamed = saved.ast().presentation.slides[0].elements.find(item => item.id === upper.id);
    assert.equal(renamed.bounds.x, edited.bounds.x);
    assert.ok(Math.abs((await geometry(shape(1, '6'))).fraction - painted.fraction) < .004);
    saved.close();
    await shot('pptx-02-layout-ast-reopened');
    saveWitness(layers);
    writeProof('pptx-02-snapshot-render.json', { before: before.document.revision, editing: editing.document.revision,
      after: viewed.document.revision, order: shapeOrder, overlap, start, painted, bounds: renamed.bounds, thumbnailOrder });
    passed('PPTX-R401', 'PPTX-R402', 'PPTX-R403', 'PPTX-R406', 'PPTX-R408', 'PPTX-R411', 'PPTX-R413', 'PPTX-E028');
  }

  async function checkGroupSelection() {
    await openFirst(layers);
    await enterEdit();
    await jump(3, shape(3, '5'));
    const grouped = await get();
    const target = shape(3, '8') + '.office-slide-group > [data-slide-shape="5"]';
    const point = await evaluate(`(() => {
      const node = ${ui(target)}, box = node.getBoundingClientRect();
      return {x:box.x + box.width/2,y:box.y + box.height/2};
    })()`);
    assert.equal(await evaluate(`document.elementFromPoint(${point.x},${point.y})?.closest('[data-slide-shape]')?.dataset.slideShape`), '5');
    await call('Input.dispatchMouseEvent', { type:'mousePressed', ...point, button:'left', buttons:1, modifiers:1, clickCount:1 });
    await call('Input.dispatchMouseEvent', { type:'mouseReleased', ...point, button:'left', modifiers:1, clickCount:1 });
    await shown(target + '.office-active-object', 'select the visible child inside the transformed group');
    const hitSelection = await contextReference(target, grouped.document.id, grouped.content.presentation.slides[2].id, '5');
    assert.deepEqual(hitSelection.anchor.shapes, ['5']);
    assert.equal(hitSelection.revision, grouped.document.revision);
    assert.equal(await excerpt(hitSelection), 'Channel A');
    await shot('pptx-02-transformed-child-selection');
    writeProof('pptx-02-group-hit.json', { hitSelection, point });
    passed('PPTX-R404', 'PPTX-R412');
  }

  async function checkTextSelection() {
    await openFirst(text);
    await enterEdit();
    await jump(2, shape(2, '6'));
    const editing = await get();
    const spans = shape(2, '6') + ' .slide-text-paragraph [data-slide-text-offset]';
    const selection = await evaluate(`(() => {
      const [start, end] = document.querySelectorAll(${JSON.stringify(spans)});
      const caret = (node, offset) => {
        const range = document.createRange();
        range.setStart(node.firstChild, offset);
        range.collapse(true);
        const box = range.getBoundingClientRect();
        return { x:box.x + .1, y:box.y + box.height/2 };
      };
      return { from:caret(start,2), to:caret(end,4), expected:start.textContent.slice(2) + end.textContent.slice(0,4),
        start:2, end:Number(end.dataset.slideTextOffset) + 4 };
    })()`);
    await call('Input.dispatchMouseEvent', { type:'mousePressed', ...selection.from, button:'left', buttons:1, modifiers:1, clickCount:1 });
    await call('Input.dispatchMouseEvent', { type:'mouseMoved', ...selection.to, button:'left', buttons:1, modifiers:1 });
    await call('Input.dispatchMouseEvent', { type:'mouseReleased', ...selection.to, button:'left', modifiers:1, clickCount:1 });
    await until(() => evaluate('window.getSelection()?.toString() === '+JSON.stringify(selection.expected)),
      'the physical drag selects characters across two source runs');
    const captured = await contextReference(shape(2, '6') + ' .slide-text-box', editing.document.id,
      editing.content.presentation.slides[1].id, '6');
    assert.deepEqual(captured.anchor.range, { shapeId:'6', start:selection.start, end:selection.end });
    assert.equal(await excerpt(captured), selection.expected);
    await shot('pptx-03-canvas-range-across-runs');
    writeProof('pptx-03-canvas-text-range.json', { selection, captured });
    passed('PPTX-R405', 'PPTX-R416');
  }

  async function checkResources() {
    const path = join(project, missing);
    await openFirst(missing);
    await picture(page(1) + ' img');
    await jump(2, shape(2, '5') + '[data-slide-resource-state="missing"]');
    assert.equal(await evaluate(ui(shape(2, '5') + ' [role="img"]') + '?.textContent.trim()'), '图片资源不可用');
    await jump(1);
    await enterEdit();
    const before = await get();
    const result = await command({ kind:'presentation.setSlideBackground', slideId:before.content.presentation.slides[1].id,
      background:{ kind:'solid', color:'#F2EBE5' } });
    await jump(2, shape(2, '5') + '[data-slide-resource-state="missing"]');
    await loaded(page(2), result.revision);
    await saveDocument();
    await reopenSavedOffice(missing, page(1));
    await jump(2, shape(2, '5') + '[data-slide-resource-state="missing"]');
    assert.equal(await evaluate('getComputedStyle(' + ui(page(2)) + ').backgroundColor'),'rgb(242, 235, 229)');
    assert.equal(await evaluate(ui(shape(2, '5')) + '?.querySelector("img[src]") ?? null'),null);
    await shot('pptx-69-missing-picture-resource-reopened');
    saveWitness(missing);
    passed('PPTX-R410');

    const reopened = await activeDocument();
    const native = createPptxDocumentSession(path, readFileSync(path));
    // Give the detached tree an image absent from the on-disk document and
    // the reader cache. Rendering must resolve its live handle through Editor.
    // Exact bytes already in the package intentionally reuse their part. Draw
    // distinct pixels so this check also exercises a genuinely new handle.
    const dataBase64 = await evaluate(`(() => {
      const canvas = document.createElement('canvas');
      canvas.width = 19;
      canvas.height = 13;
      const brush = canvas.getContext('2d');
      brush.fillStyle = '#8751bb';
      brush.fillRect(0, 0, 19, 13);
      brush.fillStyle = '#fff';
      brush.fillRect(3, 4, 5, 8);
      return canvas.toDataURL('image/png').split(',')[1];
    })()`);
    const receipt = native.apply({ kind:'presentation.addImage', slideId:native.ast().presentation.slides[0].id,
      name:'Detached image', bounds:{ x:200000, y:200000, width:1200000, height:900000 },
      mimeType:'image/png', dataBase64 });
    const ast = native.ast();
    const inserted = ast.presentation.slides[0].elements.find(item => item.name === 'Detached image');
    assert.deepEqual(receipt.resourceChanges.added, [inserted.resourceId]);
    assert.equal(native.readPreviewResource(inserted.resourceId).bytes.toString('base64'), dataBase64);
    const usable = new Map(ast.resourcePaths.map(id => {
      const resource = native.readPreviewResource(id);
      return [id, { mime:resource.mimeType, base64:resource.bytes.toString('base64') }];
    }));
    native.close();
    const oldPath = path + '.render-ast-fixture';
    // Desktop HTTP actions resolve the Documents service directly. Intercept
    // the same boundary for the canvas and the resource loader.
    const service = host.runtime.tree.startById('mokrew.documents');
    const originalPreview = service.preview;
    const originalResource = service.previewResource;
    const requests = { projections:0, resources:[] };
    let removed = false;
    service.preview = async function(id, args, ...rest) {
      if (id !== reopened || (args.view && args.view !== 'workbench')) {
        return originalPreview.call(this, id, args, ...rest);
      }
      const document = await dispatch('document.status', {id:reopened});
      if (!removed) { renameSync(path, oldPath); removed = true }
      requests.projections++;
      return { document, content:projectPptxPresentationAst({ ast, filePath:missing, revision:document.astRevision,
        resourceUrlBuilder: (_file, part) => 'echo-resource:' + part }) };
    };
    service.previewResource = async function(id, resource, revision) {
      if (id !== reopened) return originalResource.call(this, id, resource, revision);
      assert.ok(usable.has(resource), 'resource handle belongs to the supplied AST');
      const document = await dispatch('document.status', { id:reopened });
      assert.equal(revision, document.revision);
      requests.resources.push(resource);
      return usable.get(resource);
    };
    try {
      await hit('request the detached presentation in the editor', edit);
      await until(async () => (await status()).mode === 'edit', 'enter the editor for the detached AST');
      const changed = await status();
      await until(() => requests.projections, 'new render is served by the detached AST');
      await until(() => evaluate('!(' + ui(reading) + ') && Boolean(' + ui(mini(1)) + ')'),
        'the editor has replaced the reader navigation');
      await jump(1);
      await loaded(page(1), changed.revision);
      await picture(page(1) + ' img');
      await until(() => requests.resources.includes(inserted.resourceId), 'a new image handle was read from the detached AST');
      await picture(shape(1, inserted.id) + ' img');
      await shot('pptx-69-detached-ast-and-resource-handles');
    } finally {
      service.previewResource = originalResource;
      service.preview = originalPreview;
      if (removed) renameSync(oldPath, path);
    }
    writeProof('pptx-69-source-free-render.json', { resourcePaths: ast.resourcePaths, ...requests, sourceUnavailableDuringRender: removed });
    passed('PPTX-R409');
  }

  async function checkLateRender() {
    await openFirst(pictures);
    if ((await status()).mode === 'edit') await hit('enter the reader before the resource race',
      'button.document-mode[aria-label="只读"]');
    await shown(reading, 'prepare the native reader controls');
    if (await evaluate(ui(singleView) + '?.getAttribute("aria-pressed")') !== 'true') {
      await hit('use only the currently requested slide', singleView);
    }
    await picture(page(1) + ' img');
    const sourceId = await activeDocument();
    const released = await evaluate(`(() => {
      const native = window.fetch;
      const suffix = ':document-slide:' + ${JSON.stringify(sourceId)};
      const key = Object.keys(localStorage).find(key => key.endsWith(suffix));
      if (!key) throw new Error('Source reader has no saved slide state');
      const treeKey = key.slice(0, -suffix.length);
      const marker = window.pptxRenderFixture = { opened:false, pending:false, aborted:false, revisions:[], restore(){window.fetch=native} };
      window.fetch = async (url,init) => {
        const payload = url === '/api/action' && typeof init?.body === 'string' && JSON.parse(init.body);
        if (payload?.action === 'document.open' && payload.args.path?.endsWith('/' + ${JSON.stringify(pictures)})) {
          const response = await native(url,init);
          const id = (await response.clone().json()).result?.id;
          if (id) localStorage.setItem(treeKey + ':document-slide:' + id + ':mode', 'single');
          return response;
        }
        if (payload?.action !== 'document.resource' || payload.args.resource !== 'ppt/media/image2.png'
            || !Number.isInteger(payload.args.revision)) return native(url,init);
        marker.revisions.push(payload.args.revision);
        if (marker.readingRevision === undefined || payload.args.revision <= marker.readingRevision || marker.pending) return native(url,init);
        marker.pending = true;
        init.signal?.addEventListener('abort',()=>{marker.aborted=true},{once:true});
        const result = await native(url,init);
        marker.opened = true;
        return new Promise(resolve=>{marker.release=()=>resolve(result)});
      };
      return true;
    })()`);
    assert.equal(released, true);
    try {
      await reopenSavedOffice(pictures, page(1));
      await picture(page(1) + ' img');
      assert.equal(await evaluate('Boolean(' + ui(page(2)) + ')'), false);
      await evaluate('window.pptxRenderFixture.readingRevision=' + (await status()).revision);
      await enterEdit();
      const before = await get();
      await hit('request slide two at the older native revision', '.office-nav [data-slide-number="2"]');
      await until(() => evaluate('window.pptxRenderFixture.opened'), 'retain an actual old native resource response');
      const originalSlide = before.content.presentation.slides[1];
      const layoutPart = 'ppt/slideLayouts/slideLayout3.xml';
      assert.notEqual(originalSlide.layout.partPath, layoutPart);
      const update = await command({ kind:'document.batch', commands: [
        { kind:'presentation.setSlideLayout', slideId:originalSlide.id, layoutPartPath:layoutPart },
        { kind:'presentation.setSlideBackground', slideId:originalSlide.id, background:{ kind:'solid', color:'#F2EBE5' } },
      ] });
      await loaded(page(2), update.revision);
      await loaded(mini(2), update.revision);
      await picture(page(2) + ' img');
      assert.equal(await evaluate('getComputedStyle(' + ui(page(2)) + ').backgroundColor'),'rgb(242, 235, 229)');
      const edited = (await get()).content.presentation.slides[1];
      const slot = edited.elements.find(item => item.placeholderSources?.layout?.partPath === layoutPart);
      assert.equal(edited.layout.partPath, layoutPart);
      assert.ok(slot);
      const emptySlot = shape(2, slot.id) + ' [data-slide-empty-text]';
      await shown(emptySlot, 'paint the new layout slot in the editor');
      assert.equal(await evaluate(`${ui(mini(2))}.dataset.slideId`), originalSlide.id);
      await evaluate('window.pptxRenderFixture.release()');
      await evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
      assert.equal(await version(page(2)), String(update.revision));
      assert.equal(await version(mini(2)), String(update.revision));
      assert.equal(await evaluate(`Boolean(${ui(emptySlot)})`), true);
      assert.equal(await evaluate('getComputedStyle(' + ui(page(2)) + ').backgroundColor'),'rgb(242, 235, 229)');
      const trace = await evaluate('({aborted:window.pptxRenderFixture.aborted,revisions:window.pptxRenderFixture.revisions})');
      assert.equal(trace.aborted,true);
      assert.ok(trace.revisions.includes(before.document.revision) && trace.revisions.includes(update.revision));
      await hit('navigate away from the revised layout', '.office-nav [data-slide-number="1"]');
      await loaded(page(1), update.revision);
      assert.equal(await evaluate(`${ui(page(1))}.dataset.slideId`), before.content.presentation.slides[0].id);
      assert.equal(await evaluate(`Boolean(${ui(page(1) + ' [data-slide-empty-text]')})`), false);
      await hit('return to the page with the revised native layout', '.office-nav [data-slide-number="2"]');
      await shown(emptySlot, 'revisit the same logical layout slot after the stale response');
      await shot('pptx-69-new-version-after-late-resource-response');
      for (const [label, expected] of [['撤销', originalSlide.layout.partPath], ['重做', layoutPart]]) {
        await hit(label + ' the one native layout and background change',
          `.office-quick-actions button[aria-label="${label}"]:not(:disabled)`);
        await until(async () => (await get()).content.presentation.slides[1].layout.partPath === expected,
          'replay the native layout revision');
        await loaded(page(2), (await status()).revision);
        assert.equal(await evaluate(`Boolean(${ui(emptySlot)})`), expected === layoutPart);
      }
      await saveDocument();
      await reopenSavedOffice(pictures, page(1));
      await jump(2);
      await picture(page(2) + ' img');
      assert.equal(await evaluate('getComputedStyle(' + ui(page(2)) + ').backgroundColor'),'rgb(242, 235, 229)');
      const cold = (await get()).content.presentation.slides[1];
      assert.equal(cold.layout.partPath, layoutPart);
      assert.equal(cold.master.partPath, edited.master.partPath);
      assert.equal(cold.elements.find(item => item.id === slot.id)?.placeholderSources.layout.partPath, layoutPart);
      await jump(1);
      await enterEdit();
      await jump(2);
      await hit('display the native slideshow commands', '.document-ribbon [role=tab][aria-label="放映"]');
      await hit('play the corrected source slide', '.document-ribbon button[aria-label="从当前页放映"]');
      const stage = '.office-slideshow[open] .office-slideshow-stage';
      await until(() => evaluate(`${ui(stage)}?.dataset.slideId === ${JSON.stringify(originalSlide.id)}
        && ${ui(stage + ' img')}?.naturalWidth > 1`), 'display the reopened authored image in real playback');
      assert.equal(await evaluate(`Boolean(${ui(stage + ' [data-slide-empty-text]')})`), false);
      await shot('pptx-014-layout-and-media-after-reopen-in-show');
      await hit('close real playback', '.office-slideshow[open] button[aria-label="关闭"]');
      saveWitness(pictures);
      writeProof('pptx-69-render-version-race.json', { before:before.document.revision, after:update.revision, trace,
        page: originalSlide.id, previousLayout: originalSlide.layout.partPath, layout: cold.layout.partPath,
        master: cold.master.partPath, slot: slot.id });
      passed('PPTX-R407');
    } finally { await evaluate('window.pptxRenderFixture?.release?.(); window.pptxRenderFixture?.restore()') }
  }

  async function checkPreviewConsistency() {
    await openFirst(layers);
    await enterEdit();
    const id = await activeDocument();
    const before = await get();
    const content = page(1) + ' [data-slide-text-object="slide:2"]';
    const canvasRoot = '.document-body';
    const readRevisions = () => evaluate(`(() => {
      const paper = ${ui(page(1))};
      const root = paper.closest(${JSON.stringify(canvasRoot)});
      return {
        current: Number(root.dataset.currentDocumentRevision), currentAst: Number(root.dataset.currentAstRevision),
        preview: Number(root.dataset.previewDocumentRevision), previewAst: Number(root.dataset.previewAstRevision),
        painted: Number(paper.dataset.documentRevision), paintedAst: Number(paper.dataset.astRevision),
      };
    })()`);
    const initial = await readRevisions();
    assert.deepEqual(initial, { current: before.document.revision, currentAst: before.content.revision,
      preview: before.document.revision, previewAst: before.content.revision,
      painted: before.document.revision, paintedAst: before.content.revision });
    await evaluate(`(() => {
      const fetch = window.fetch;
      const probe = window.pptxPreviewProbe = { requests:0, arrived:[], failed:0, release:[], restore(){window.fetch=fetch} };
      window.fetch = async (url, init) => {
        const payload = url === '/api/action' && typeof init?.body === 'string' && JSON.parse(init.body);
        if (payload?.action !== 'document.preview' || payload.args?.id !== ${JSON.stringify(id)}
            || payload.args?.view !== 'workbench') return fetch(url, init);
        const index = ++probe.requests;
        if (index === 2) {
          probe.failed++;
          return new Response(JSON.stringify({ error:'Synthetic preview transport 503' }),
            { status:503, headers:{ 'Content-Type':'application/json' } });
        }
        const response = await fetch(url, init);
        if (index !== 1 && index !== 3) return response;
        probe.arrived.push(index);
        return new Promise(resolve => { probe.release[index] = () => resolve(response) });
      };
    })()`);
    const first = 'First revision held in transport';
    const latest = 'Newest AST after preview retry';
    try {
      const replace = (search, replacement) => command({
        kind: 'presentation.replaceText', slideId: before.content.presentation.slides[0].id, search, replacement,
      });
      const firstEdit = await replace('Native shape order', first);
      await until(() => evaluate('window.pptxPreviewProbe.arrived.includes(1)'), 'hold a real workbench projection in transit');
      assert.equal((await readRevisions()).painted, initial.painted);
      const newestEdit = await replace(first, latest);
      assert.ok(newestEdit.revision > firstEdit.revision);
      await evaluate('window.pptxPreviewProbe.release[1]()');
      await until(() => evaluate('window.pptxPreviewProbe.arrived.includes(3)'), 'automatically retry the same revision after 503');
      const pending = await readRevisions();
      assert.deepEqual(pending, { current: newestEdit.revision, currentAst: before.content.revision + 2,
        preview: initial.preview, previewAst: initial.previewAst, painted: initial.painted, paintedAst: initial.paintedAst });
      assert.equal(await evaluate(ui(content) + '.textContent.trim()'), 'Native shape order');
      assert.equal(await evaluate('window.pptxPreviewProbe.failed'), 1);
      const search = await dispatch('document.preview', { id, view: 'search', query: latest });
      assert.equal(search.document.revision, pending.current);
      assert.equal(search.content.revision, pending.currentAst);
      assert.equal(search.content.matches[0].shape, '2');
      await evaluate('window.pptxPreviewProbe.release[3]()');
      await loaded(page(1), newestEdit.revision);
      assert.equal(await evaluate(ui(content) + '.textContent.trim()'), latest);
      const final = await readRevisions();
      assert.equal(final.paintedAst, final.currentAst);
      assert.equal(final.previewAst, final.currentAst);
      await shot('pptx-02-preview-retries-current-ast');
      await saveDocument();
      await reopenSavedOffice(layers, page(1));
      await until(() => evaluate(ui(content) + '?.textContent.trim() === ' + JSON.stringify(latest)), 'cold open the correct native text');
      const restored = await get();
      const restoredSearch = await dispatch('document.preview', { id: await activeDocument(), view: 'search', query: latest });
      assert.equal(restored.document.astRevision, restoredSearch.content.revision);
      assert.equal(restoredSearch.content.matches[0].shape, '2');
      saveWitness(layers, 'pptx-02-preview-current-ast-reopened.pptx');
      writeProof('pptx-02-current-and-painted-revisions.json', { initial, firstEdit: firstEdit.revision, pending, final,
        restoredAst: restored.document.astRevision, failedPreviewResponses: 1, currentSearch: restoredSearch.content.matches });
      passed('PPTX-A012', 'PPTX-A014');
    } finally {
      await evaluate('window.pptxPreviewProbe.release.forEach(release=>release?.()); window.pptxPreviewProbe.restore()');
    }
  }

  async function checkRetiredIdentity() {
    const oldId = '9';
    const replacement = 'New drawing with a new native identity';
    const readShape = async (slideId, shapeId) => dispatch('document.preview', {
      id: await activeDocument(), view: 'pptx-agent-ast', selector: { scope: 'shape', slideId, shapeId },
    });
    const visibleReplacement = async (shapeId) => {
      const node = ui(shape(1, shapeId));
      await shown(shape(1, shapeId), 'render the replacement under its newly allocated node');
      await evaluate(node + '.scrollIntoView({block:"center",inline:"nearest"})');
      await until(() => evaluate(`(() => {
        const target = ${node};
        if (!target || target.textContent.trim() !== ${JSON.stringify(replacement)}) return false;
        const text = document.createRange();
        text.selectNodeContents(target);
        return [...text.getClientRects()].some(bounds => {
          if (!bounds.width || !bounds.height) return false;
          const x = bounds.x + bounds.width / 2, y = bounds.y + bounds.height / 2;
          if (x < 0 || y < 80 || x >= innerWidth || y >= innerHeight - 50) return false;
          return target.contains(document.elementFromPoint(x, y));
        });
      })()`), 'paint the replacement text within the visible canvas');
    };
    await openFirst(layers);
    await enterEdit();
    await shown(shape(1, oldId), 'render the original high-ID drawing');
    const { id: slideId } = (await get()).content.presentation.slides[0];
    const prior = (await readShape(slideId, oldId)).content.pptx.shape;
    const reference = await contextReference(shape(1, oldId), await activeDocument(), slideId, oldId);
    assert.equal(reference.anchor.shapes[0], prior.shapeId);
    const result = await command({ kind: 'document.batch', commands: [
      { kind: 'presentation.deleteShape', slideId, shapeId: oldId },
      { kind: 'presentation.addTextShape', slideId, text: replacement,
        bounds: { x: 5_100_000, y: 4_900_000, width: 5_700_000, height: 650_000 } },
    ] });
    const updated = await get();
    const created = updated.content.presentation.slides[0].elements.find(element => element.text === replacement);
    assert.notEqual(created.id, oldId);
    await loaded(page(1), result.revision);
    assert.equal(await evaluate('Boolean(' + ui(shape(1, oldId)) + ')'), false);
    await visibleReplacement(created.id);
    await assert.rejects(readShape(slideId, reference.anchor.shapes[0]), /形状已失效或不存在/u);
    await shot('pptx-02-retired-identity-current-canvas');
    await saveDocument();
    await reopenSavedOffice(layers, page(1));
    await visibleReplacement(created.id);
    const reopened = (await readShape(slideId, created.id)).content.pptx.shape;
    assert.equal(reopened.text, replacement);
    assert.equal(reopened.nodeId, created.meta.nodeId);
    await assert.rejects(readShape(slideId, reference.anchor.shapes[0]), /形状已失效或不存在/u);
    assert.equal(await evaluate('Boolean(' + ui(shape(1, oldId)) + ')'), false);
    await shot('pptx-02-retired-identity-reopened');
    saveWitness(layers, 'pptx-02-retired-identity-desktop-reopened.pptx');
    writeProof('pptx-02-retired-identity.json', { reference, oldNodeId: prior.nodeId, newNodeId: reopened.nodeId });
    passed('PPTX-A008');
  }

  async function checkSlideLineage() {
    const sameName = 'Same authored page name';
    // The previous identity scenario retires shape 9 in this same saved file.
    // Track the title, which retains its ID in both isolated and combined runs.
    const drawingId = '2';
    const inspect = async (slideId, shapeId) => (await dispatch('document.preview', {
      id: await activeDocument(), view: 'pptx-agent-ast',
      selector: { scope: shapeId ? 'shape' : 'slide', slideId, ...(shapeId ? { shapeId } : {}) },
    })).content;
    const visibleDrawing = async (number, slideId, expected) => {
      if (await evaluate('Boolean(' + ui(reading) + ')')) {
        await valueOf(reading + ' input[aria-label="页码"]', String(number));
      } else {
        await hit('go to native slide ' + number, '[data-slide-number="' + number + '"]');
      }
      const selector = page(number) + '[data-slide-id="' + slideId + '"] [data-slide-text-object="slide:' + drawingId + '"]';
      await until(() => evaluate(`(() => {
        const drawing = ${ui(selector)};
        if (!drawing?.textContent.includes(${JSON.stringify(expected)})) return false;
        const range = document.createRange();
        range.selectNodeContents(drawing);
        for (const bounds of range.getClientRects()) {
          const x = bounds.left + bounds.width / 2;
          const y = bounds.top + bounds.height / 2;
          if (bounds.width && bounds.height && drawing.contains(document.elementFromPoint(x, y))) return true;
        }
        drawing.scrollIntoView({ block: 'center', inline: 'nearest' });
        return false;
      })()`), 'draw the unchanged native object on slide ' + number);
    };
    await openFirst(layers);
    await enterEdit();
    const initial = (await get()).content;
    const { id: sourceId } = initial.presentation.slides[0];
    const source = (await inspect(sourceId, drawingId)).pptx.shape;
    assert.ok(source.text);
    await command({ kind: 'presentation.addSlide', name: sameName, position: 0 });
    assert.equal((await inspect(sourceId)).pptx.slide.page, 2);
    assert.equal((await inspect(sourceId)).revision, (await get()).content.revision);
    const blankId = (await get()).content.presentation.slides[0].id;
    await command({ kind: 'presentation.duplicateSlide', slideId: sourceId, name: sameName, position: 1 });
    const copyId = (await get()).content.presentation.slides[1].id;
    const copied = (await inspect(copyId, drawingId)).pptx.shape;
    assert.notEqual(copied.nodeId, source.nodeId);
    const beforeMove = (await get()).content.revision;
    await command({ kind: 'presentation.moveSlide', slideId: sourceId, position: 1 });
    const view = (await get()).content;
    const current = await inspect(sourceId, drawingId);
    const ids = [blankId, sourceId, copyId, ...initial.presentation.slides.slice(1).map(slide => slide.id)];
    assert.deepEqual(view.presentation.slides.map(slide => slide.id), ids);
    assert.equal(current.revision, view.revision);
    assert.ok(current.revision > beforeMove);
    assert.equal(current.pptx.shape.nodeId, source.nodeId);
    await hit('read the current unsaved presentation', 'button.document-mode[aria-label="只读"]');
    await shown(reading, 'load the reader from the current AST');
    await visibleDrawing(2, sourceId, source.text);
    await visibleDrawing(3, copyId, copied.text);
    await shot('pptx-02-slide-lineage-current');
    await hit('return to the editor to save the native presentation', edit);
    await until(async () => (await status()).mode === 'edit'
      && await evaluate('Boolean(' + ui('.office-quick-actions button[aria-label="保存"]') + ')'), 'show the native save action');
    await saveDocument();
    await reopenSavedOffice(layers, page(1));
    await visibleDrawing(2, sourceId, source.text);
    await visibleDrawing(3, copyId, copied.text);
    const reopened = (await get()).content;
    assert.deepEqual(reopened.presentation.slides.map(slide => slide.id), ids);
    assert.deepEqual(reopened.presentation.slides.filter(slide => slide.name === sameName).map(slide => slide.id), [blankId, copyId]);
    assert.equal((await inspect(sourceId, drawingId)).pptx.shape.nodeId, source.nodeId);
    assert.equal((await inspect(copyId, drawingId)).pptx.shape.nodeId, copied.nodeId);
    await shot('pptx-02-slide-lineage-reopened');
    saveWitness(layers, 'pptx-02-slide-lineage-desktop-reopened.pptx');
    writeProof('pptx-02-slide-lineage-desktop.json', { ids, beforeMove, revision: current.revision, source, copied });
    passed('PPTX-A001', 'PPTX-A002', 'PPTX-A003', 'PPTX-A004', 'PPTX-A005', 'PPTX-C022');
  }

  await resize(1640, 994);
  const scenarios = { snapshots: checkSnapshots, group: checkGroupSelection, text: checkTextSelection,
    resources: checkResources, race: checkLateRender, previewRevision: checkPreviewConsistency,
    identity: checkRetiredIdentity, lineage: checkSlideLineage };
  for (const [key, run] of Object.entries(scenarios)) {
    if (process.env.MOKREW_PPTX_AST_RENDER_CASE && process.env.MOKREW_PPTX_AST_RENDER_CASE !== key) continue;
    await run();
    if (await evaluate(`document.querySelectorAll('.dock').length === 1`)) {
      await toggleMax(false);
      await until(() => evaluate(`document.querySelectorAll('.dock').length > 1`), 'restore the fixture file tree');
    }
  }
}
