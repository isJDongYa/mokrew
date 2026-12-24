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
import { object as obj, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { safeFilename, downloadFile } from '@mokrew/workbench/ui/download';
import { blobBase64, decodeBase64 } from '@mokrew/workbench/ui/values';
import type { PictureSession } from './slide-picture-session.js';
import { exportOfficeObjectImage } from '@mokrew/document/ui/office-object-image';
import { slideDimensions } from './slide-player.js';
import { button, element, field } from '@mokrew/workbench/ui/elements';
import { openOfficeCapture } from '@mokrew/document/ui/office-capture';
import { slideTitle } from './slide-navigation.js';
import { slidePictureResources } from './slide-picture-sources.js';

export function createSlideImageInput(session: PictureSession, raster: (deck: Fields, page: Fields) => Promise<Blob>) {
  const { context, host, local, sourceFor } = session;
  const { app, currentSlide, currentSlideSurface } = context;

  const textLabel = local(['插入为文本框', 'Insert as text box']);

  function insertText(slideId: string, value: string, fromPicture?: SlideCommand['fromPicture']) {
    const { width, height } = slideDimensions(context.presentation, currentSlide());
    return context.edit({ kind: 'presentation.addTextShape', slideId, ...(fromPicture && { fromPicture }),
      bounds: { x: Math.round(width * .1), y: Math.round(height * .1), width: Math.round(width * .8), height: Math.round(height * .8) },
      paragraphs: value.split('\n').map(line => ({ runs: [{ text: line }] })) });
  }

  function planSlideQr(anchor: HTMLElement): void {
    const original = host.document;
    const page = currentSlide();
    if (!original || original.mode !== 'edit' || !page.id) return;
    app.form(anchor, [{ id: 'value', label: local(['二维码内容', 'QR code content']), type: 'textarea' }], async ({ value = '' }) => {
      if (!value.trim() || new TextEncoder().encode(value).length > 2000) {
        throw new RangeError(local(['输入 1 至 2000 字节的二维码内容', 'Enter 1–2000 bytes of QR code content']));
      }
      await context.pendingMutation;
      if (host.document?.id !== original.id || !context.editable || currentSlide().id !== page.id) return;
      const source = sourceFor(text(page.id), ['幻灯片已变化，请重新插入。', 'The slide changed. Insert again.']);
      const { encodeSlideQr } = await import('./slide-qr-engine.js');
      const png = await encodeSlideQr(value);
      await source.verify();
      const { width, height } = slideDimensions(context.presentation, page);
      const size = Math.round(Math.min(width, height) * 0.27);
      await context.edit({ kind: 'presentation.addImage', slideId: text(page.id), name: 'QR code.png',
        mimeType: 'image/png', dataBase64: png.slice(png.indexOf(',') + 1),
        bounds: { x: Math.round((width - size) / 2), y: Math.round((height - size) / 2), width: size, height: size } });
    });
  }

  async function recognizeSlideImage(png: Blob, signal: AbortSignal): Promise<string> {
    const language = app.language.startsWith('zh') ? ['zh-Hans', 'en-US'] : ['en-US'];
    const result = await host.read({ view: 'screenshot-ocr', pngBase64: await blobBase64(png), languages: language }, signal);
    return list(result.content.lines).map(line => text(line.text)).filter(Boolean).join('\n');
  }

  async function openSlideScreenshot(screenSource?: 'screen' | 'hidden'): Promise<void> {
    await context.pendingMutation;
    const current = host.document;
    const deck = context.presentation;
    const page = currentSlide();
    if (!current || !page.id || current.mode !== 'edit') return;
    const slideId = text(page.id);
    const { signal, id, verify: guard } = sourceFor(slideId, ['幻灯片已变化，请重新截图。', 'The slide has changed. Capture it again.']);
    const originalFocus = window.document.activeElement;
    const restore = () => {
      if (signal.aborted || host.document?.id!==id || currentSlide().id!==slideId) return;
      const focused = originalFocus instanceof HTMLElement && originalFocus.isConnected && originalFocus!==window.document.body
        ? originalFocus : currentSlideSurface()?.querySelector<HTMLElement>('.office-active-object[data-slide-shape]') ?? currentSlideSurface();
      focused?.focus({preventScroll:true});
    };
    let source: Blob;
    if (screenSource) {
      let bytes:Uint8Array<ArrayBuffer>|undefined;
      try { bytes = await window.mokrew?.captureScreen?.(screenSource === 'hidden'); }
      catch (error) { restore(); throw error }
      if (!bytes || signal.aborted) { restore(); return }
      source = new Blob([bytes], { type: 'image/png' });
    } else source = await raster(deck, page);
    await guard();
    const { width, height } = slideDimensions(deck, page);
    const name = safeFilename(slideTitle(page), 'slide') + '-capture.png';
    await openOfficeCapture(app, {
      title: local(['幻灯片截图', 'Slide screenshot']),
      insertLabel: local(['插入当前页', 'Insert onto current slide']),
      textLabel,
      signal, source, recognize: recognizeSlideImage, save: image => downloadFile(image, name),
      insertText: async value => {
        await guard();
        await insertText(slideId, value);
      },
      insert: async (image, region) => {
        const dataBase64 = await blobBase64(image);
        let bounds = { x: Math.round(region.x * width), y: Math.round(region.y * height),
          width: Math.max(1, Math.round(region.width * width)), height: Math.max(1, Math.round(region.height * height)) };
        if (screenSource) {
          const picture = await createImageBitmap(image);
          const ratio = Math.min(width / picture.width, height / picture.height) * .85;
          bounds = { x: Math.round((width - picture.width * ratio) / 2), y: Math.round((height - picture.height * ratio) / 2),
            width: Math.max(1, Math.round(picture.width * ratio)), height: Math.max(1, Math.round(picture.height * ratio)) };
          picture.close();
        }
        await guard();
        await context.edit({ kind: 'presentation.addImage', slideId, name, mimeType: 'image/png', dataBase64, bounds });
      },
    });
  }

  function showSlideOcr(recognized: string, signal: AbortSignal,
    insert?: (value: string) => Promise<void>): void {
    if (signal.aborted) return;
    const title = local(['图片识别文字', 'Recognized image text']);
    const dialog = element('dialog', 'office-slide-ocr');
    dialog.setAttribute('aria-label', title);
    const area = element('textarea');
    area.value = recognized;
    area.rows = 9;
    area.placeholder = local(['没有识别到文字', 'No text detected']);
    const close = () => dialog.close();
    dialog.append(field(title, area), button(local(['复制结果', 'Copy result']), () => app.act(() => navigator.clipboard.writeText(area.value))));
    if (insert) {
      const submit = button(textLabel, () => app.act(async () => {
        if (!area.value.trim() || signal.aborted || !dialog.open) return;
        area.readOnly = submit.disabled = true;
        try {
          await insert(area.value);
          close();
        } finally { area.readOnly = submit.disabled = false; }
      }));
      submit.disabled = !area.value.trim();
      area.addEventListener('input', () => { submit.disabled = !area.value.trim(); });
      dialog.append(submit);
    }
    dialog.append(button(app.tr('close'), close));
    dialog.addEventListener('close', () => {
      signal.removeEventListener('abort', close);
      dialog.remove();
    }, { once: true });
    signal.addEventListener('abort', close, { once: true });
    document.body.append(dialog);
    dialog.showModal();
  }

  async function recognizeSlidePicture(shape: Fields): Promise<void> {
    app.popups.closeAll();
    const surface = currentSlideSurface();
    const node = surface?.querySelector<HTMLElement>(`[data-slide-shape="${CSS.escape(text(shape.id))}"]`);
    if (!surface || !node) return;
    const slideId = text(currentSlide().id);
    const { resource } = slidePictureResources(shape);
    if (!host.document || !slideId || !resource) return;
    const source = sourceFor(slideId, ['图片或页面已变化，请重新识别。', 'The picture or slide changed. Recognize it again.'], false);
    const { signal } = source;
    const asset = await source.resource(resource);
    const original = decodeBase64(asset.base64);
    const fromPicture = { shapeId: text(shape.id), resourceId: resource, sourceHash: sha256Hex(original) };
    const checkSource = async () => {
      await source.verify();
      if (!node.isConnected) throw new Error(local(['图片或页面已变化，请重新识别。', 'The picture or slide changed. Recognize it again.']));
    };
    // A plain PNG can go to OCR at its native resolution. For transformed
    // pictures use the visible region, so hidden crop pixels stay hidden.
    const plain = asset.mime === 'image/png' && !shape.rotation && !shape.flipHorizontal && !shape.flipVertical
      && !list(shape.pictureEffects).length && !Object.values(obj(shape.crop)).some(Number)
      && (!obj(shape.geometry).preset || obj(shape.geometry).preset === 'rect');
    const result = await recognizeSlideImage(plain ? new Blob([original], { type: asset.mime })
      : await exportOfficeObjectImage(node, surface), signal);
    await checkSource();
    showSlideOcr(result, signal, !context.editable ? undefined : async value => {
      await checkSource();
      if (!context.editable) throw new Error(local(['文稿已变为只读。', 'The presentation is now read-only.']));
      await insertText(slideId, value, fromPicture);
    });
  }

  return { capture: openSlideScreenshot, recognizePicture: recognizeSlidePicture, insertQr: planSlideQr };
}
