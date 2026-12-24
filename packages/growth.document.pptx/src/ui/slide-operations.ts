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
import type { SlideCommand } from './slide-command.js';
import { numbers, strings, itemAt, numeric as number, object as obj, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { exportOfficeObjectImage } from '@mokrew/document/ui/office-object-image';
import type { SlideEditorCursor, SlidePanelState } from './slide-editor-host.js';
import { blobBase64, officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { slideSelectionRoots, slideTargets } from './slide-canvas-controls.js';
import { readSlideClipboard, writeSlideNativeClipboard, type SlideClipboardData } from './slide-clipboard.js';
import { slideClipboardInsertion, type SlidePasteMode } from './slide-clipboard-text.js';
import { slideRosterSignature, slideTitle, type SlideNavigationEdit } from './slide-navigation.js';
import { slideDimensions } from './slide-player.js';

type Deck = {
  id: string;
  panes: SlidePanelState;
  commitInput(): Promise<void> | undefined;
  settleDeletion(): Promise<void>;
  raster(deck: Fields, page: Fields, density: number): Promise<Blob>;
};

const batch = (commands: SlideCommand[]) => commands.length === 1 ? itemAt(commands, 0) : { kind:'document.batch', commands };

export function createSlideOperations(context: SlideEditorCursor, deck: Deck) {
  const { app, currentSlide, currentSlideSurface } = context;
  const { id } = deck;
  const local = (caption: Caption) => officeLabel(app, caption);

  async function editSlideRoster(commands: SlideCommand[], expected: string, intent?: SlideNavigationEdit, baseRevision?: number): Promise<boolean> {
    await deck.commitInput();
    await context.pendingMutation;
    if (!context.editable) return false;
    if ((baseRevision !== undefined && baseRevision !== context.document?.revision) || expected !== slideClipboardRoster().signature) {
      throw new Error(local(['幻灯片顺序已改变，请重新选择落点', 'The slide order changed. Choose the destination again.']));
    }
    const cursor = context.document?.cursor;
    await context.edit(batch(commands), intent);
    return context.document?.cursor !== cursor;
  }
  function slideClipboardRoster() {
    const base = context.presentation;
    const pages = list(base.slides);
    return { pages, signature: slideRosterSignature(pages.map(page => text(page.id)), list(base.sections)) };
  }

  async function copySlidePages(ids: readonly string[], active: string): Promise<boolean> {
    const slideIds = [...ids];
    const selection = new Set(slideIds);
    const sourceDeck = context.presentation;
    const pages = list(sourceDeck.slides);
    const value = pages.flatMap((page, index) => selection.has(text(page.id))
      ? [slideTitle(page) || local(['幻灯片 ' + (index + 1), 'Slide ' + (index + 1)])] : []).join('\n');
    const singlePage = slideIds.length === 1 && pages.find(page => page.id === slideIds[0]);
    const native = await writeSlideNativeClipboard(app, value, async () => {
      await deck.commitInput();
      await context.pendingMutation;
      const { content } = await context.read({ view: 'slide-clipboard', slideIds });
      const token = text(content.token);
      if (token && content.count === slideIds.length) {
        return { kind: 'slides', origin: id, token, slideIds, active: slideIds.includes(active) ? active : itemAt(slideIds, 0) };
      }
      return undefined;
    }, singlePage ? () => deck.raster(sourceDeck, singlePage, 1) : undefined);
    if (!native) app.alert(local(['已复制标题文字，可在画布粘贴', 'Slide titles copied. Paste them onto the canvas.']));
    return native;
  }
  async function cutSlidePages(ids: readonly string[], active: string, expected: string): Promise<void> {
    const { pages } = slideClipboardRoster();
    if (ids.length >= pages.length) return;
    const retained = text(currentSlide().id);
    const position = pages.slice(0, context.slide).filter(page => !ids.includes(text(page.id))).length;
    if (!await copySlidePages(ids, active)) return;
    await editSlideRoster(ids.map(slideId => ({ kind: 'presentation.deleteSlide', slideId })), expected,
      { kind: 'delete', active: retained, position });
  }
  async function pasteSlidePages(position: number, expected: string, snapshot?: SlideClipboardData,
    theme?: 'source' | 'destination'): Promise<void> {
    const source = snapshot ?? await readSlideClipboard(app);
    if (!context.editable) return;
    if (source.native?.kind !== 'slides') {
      if (source.native || source.image || source.plain || source.html) {
        app.alert(local(['请到画布上粘贴剪贴板里的对象、图片或文字', 'Paste the clipboard objects, images, or text onto the canvas']));
      } else app.alert(local(['请先复制需要粘贴的幻灯片', 'Copy the slides you want to paste first']));
      return;
    }
    const { active, origin, token, slideIds } = source.native;
    const sameDocument = origin === id;
    await deck.commitInput();
    await context.pendingMutation;
    const plan = await context.read({ view: 'slide-clipboard', token, sameDocument, native: true });
    const { dataBase64, slideNumbers, duplicateIds, clipboardToken } = plan.content;
    if (sameDocument && strings(duplicateIds)) {
      const commands = duplicateIds.map((slideId, index) => ({
        kind: 'presentation.duplicateSlide', slideId, position: position + index,
      }));
      await editSlideRoster(commands, expected, { kind: 'copy', active, slideIds }, plan.document.revision);
      return;
    }
    if (sameDocument && typeof clipboardToken === 'string') {
      await editSlideRoster([{ kind: 'presentation.importSlides', position, clipboardToken,
        theme: 'destination', preferExistingLayout: true }], expected, { kind: 'copy', active, slideIds }, plan.document.revision);
      return;
    }
    if (typeof dataBase64 !== 'string' || !numbers(slideNumbers)) {
      throw new Error(local(['复制的页面已失效，请重新复制', 'The copied slides have expired. Copy them again.']));
    }
    await editSlideRoster([{ kind: 'presentation.importSlides', position, dataBase64, slideNumbers,
      theme: sameDocument ? 'destination' : theme ?? 'source', preferExistingLayout: sameDocument || theme === 'destination' }], expected,
    { kind: 'copy', active, slideIds });
  }

  async function copySlideObjects(): Promise<boolean> {
    const page = currentSlide();
    const slideId = text(page.id);
    const copiedIds = [...context.shapes];
    if (!slideId || !copiedIds.length) return false;
    const value = slideTargets(list(page.elements)).filter(({ shape }) => copiedIds.includes(text(shape.id)))
      .map(({ shape }) => text(shape.text) || text(shape.name)).filter(Boolean).join('\n');
    const surface = currentSlideSurface();
    const selected = copiedIds.length === 1 && surface?.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(itemAt(copiedIds, 0)) + '"]');
    return writeSlideNativeClipboard(app, value, async () => {
      await context.pendingMutation;
      const result = await context.read({ view: 'shape-clipboard', slideId, shapeIds: copiedIds, native: true });
      const token = text(result.content.token);
      if (!token) throw new Error(local(['未能复制所选对象', 'Unable to copy the selected objects']));
      const loss = obj(result.content.loss);
      const detachedEndpoints = number(loss.detachedEndpoints);
      const omittedTriggers = number(loss.omittedTriggers);
      return { kind: 'objects', token,
        ...(detachedEndpoints || omittedTriggers ? { loss: { detachedEndpoints, omittedTriggers } } : {}) };
    }, selected && surface ? () => exportOfficeObjectImage(selected, surface, 1) : undefined);
  }

  async function cutSlideObjects(): Promise<void> {
    const item = currentSlide();
    const ids = slideSelectionRoots(list(item.elements), context.shapes);
    const revision = context.document?.revision;
    if (!ids.length) return;
    if (!await copySlideObjects()) return;
    if (context.document?.revision !== revision || currentSlide().id !== item.id) return;
    await deleteSlideObjects(text(item.id), ids);
  }

  async function deleteSlideObjects(slideId: string, ids: readonly string[]): Promise<void> {
    if (!ids.length) return;
    await deck.settleDeletion();
    if (!context.editable) return;
    const page = list(context.presentation.slides).find(page => page.id === slideId);
    const removed = new Set(ids);
    const collect = (shapes: Fields[], parentRemoved = false) => {
      for (const shape of shapes) {
        const deleting = parentRemoved || removed.has(text(shape.id));
        if (deleting) removed.add(text(shape.id));
        collect(list(shape.children), deleting);
      }
    };
    collect(list(page?.elements));
    const dependencies = list(page?.animations).filter(effect =>
      removed.has(text(effect.triggerShapeId)) && !removed.has(text(effect.targetShapeId)));
    const commands = ids.map(shapeId => ({ kind: 'presentation.deleteShape', slideId, shapeId }));
    await context.edit(batch(commands));
    if (dependencies.length && context.editable && currentSlide().id === slideId) {
      const remaining = new Set(list(currentSlide().animations).map(effect => effect.id));
      const changed = dependencies.filter(effect => !remaining.has(effect.id)).length;
      if (changed) app.alert(local(['已移除以所删对象为触发条件的 ' + changed + ' 个动画',
        'Removed ' + changed + (changed === 1 ? ' animation' : ' animations') + ' triggered by the deleted objects']));
    }
  }

  async function pasteSlideObjects(snapshotData?: SlideClipboardData, mode: SlidePasteMode = 'source'): Promise<void> {
    const page = currentSlide();
    const slideId = text(page.id);
    const pageChoice = context.pageChoice;
    const current = () => context.editable && !deck.panes.master
      && pageChoice === context.pageChoice && currentSlide().id === slideId;
    if (!slideId) return;
    const source = snapshotData ?? await readSlideClipboard(app);
    await context.pendingMutation;
    if (!current()) return;
    if (source.native?.kind === 'objects') {
      const { token, loss } = source.native;
      const cursor = context.document?.cursor;
      await context.edit({ kind: 'presentation.pasteShapes', slideId, clipboardToken: token });
      if (loss && current() && cursor !== context.document?.cursor) {
        const parts: string[] = [];
        if (loss.detachedEndpoints) parts.push(local([
          loss.detachedEndpoints + ' 个连接线端点因缺少所连接的对象而改为自由端点。',
          loss.detachedEndpoints === 1 ? 'One connector endpoint became free because its drawing was omitted.'
            : loss.detachedEndpoints + ' connector endpoints became free because their drawings were omitted.',
        ]));
        if (loss.omittedTriggers) parts.push(local([
          loss.omittedTriggers + ' 个动画因缺少触发对象而未带入。',
          loss.omittedTriggers === 1 ? 'One animation was omitted because its trigger drawing was missing.'
            : loss.omittedTriggers + ' animations were omitted because their trigger drawings were missing.',
        ]));
        if (parts.length) app.alert(parts.join(' '));
      }
      return;
    }
    const { width, height } = slideDimensions(context.presentation, page);
    const centered = (w: number, h: number) => ({ x: Math.round((width - w) / 2), y: Math.round((height - h) / 2),
      width: Math.max(1, Math.round(w)), height: Math.max(1, Math.round(h)) });
    if (source.image) {
      const bitmap = await createImageBitmap(source.image);
      const scale = Math.min(width * .6 / bitmap.width, height * .6 / bitmap.height);
      const bounds = centered(bitmap.width * scale, bitmap.height * scale);
      bitmap.close();
      const dataBase64 = await blobBase64(source.image);
      if (current()) await context.edit({ kind: 'presentation.addImage', slideId, bounds, dataBase64,
        mimeType: source.image.type, name: local(['粘贴的图片', 'Pasted image']) });
      return;
    }
    const { value, paragraphs } = slideClipboardInsertion(source, mode);
    if (!value) { app.alert(local(['剪贴板里没有可粘贴的对象、图片或文字', 'The clipboard has no usable objects, images, or text'])); return }
    await context.edit({ kind: 'presentation.addTextShape', slideId, bounds: centered(width * .55, height * .25),
      paragraphs: (paragraphs ?? value.split('\n').map(text => [{ text }])).map(runs => ({ runs: runs.length ? runs : [{ text: '' }] })) });
  }

  return {
    pages: { roster: slideClipboardRoster, edit: editSlideRoster, copy: copySlidePages, cut: cutSlidePages, paste: pasteSlidePages },
    objects: { copy: copySlideObjects, cut: cutSlideObjects, paste: pasteSlideObjects, remove: deleteSlideObjects },
  };
}
