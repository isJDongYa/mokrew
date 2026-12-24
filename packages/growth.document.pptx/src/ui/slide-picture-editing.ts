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
import { readShapeBounds } from './slide-inputs.js';
import type { SlideCommand } from './slide-command.js';
import { optional, reader, shape, text as isText } from '@mokrew/contracts/response-checks';
import { optionalField, itemAt, object as obj, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { safeFilename, downloadFile } from '@mokrew/workbench/ui/download';
import { pictureBitmap } from '@mokrew/workbench/ui/picture';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import { decodeBase64 } from '@mokrew/workbench/ui/values';
import type { SlideEditorCursor, SlideEditorHost } from './slide-editor-host.js';
import { pictureSession } from './slide-picture-session.js';
import { createSlideImageInput } from './slide-image-input.js';
import { slideDimensions } from './slide-player.js';
import { pictureExportNames } from '@mokrew/document/drawing/picture-export';
import { confirmPresentationReplace } from './pptx-file-actions.js';
import { slideSvgPaintTargets, type SlideSvgPaint } from './slide-svg-paint.js';
import { openPptxPictureBackgroundPreview } from './pptx-picture-background.js';
import { openPictureLayout } from './pptx-picture-layout.js';
import { openPictureAdjustment, type AdjustmentMode, type PictureAdjustment } from './pptx-picture-adjustment.js';
import type { PictureExportSettings } from './pptx-picture-batch.js';
import { openPictureCarousel } from './pptx-picture-carousel.js';
import { picturePositions } from './pptx-picture-scope.js';
import { slidePictureResources, slideSvgFile } from './slide-picture-sources.js';

const readSavedFile = reader(shape({path: isText, existingVersion: optional(isText)}), 'document.save');

export function createSlidePictureEditing(context: SlideEditorCursor, host: SlideEditorHost,
  raster: Parameters<typeof createSlideImageInput>[1]) {
  const session = pictureSession(context, host);
  const { local, sourceFor } = session;
  const { app, currentSlide, currentSlideSurface } = context;
  const { scope } = host;

  async function prepareSlideSvgPaint(slideId: string, shape: Fields, paint: SlideSvgPaint): Promise<SlideCommand> {
    await context.pendingMutation;
    const sourceGuard = sourceFor(slideId, ['图标已变化，请重新打开样式工具', 'The graphic changed. Open the style tool again.']);
    const { signal } = sourceGuard;
    const resourceId = text(obj(obj(shape.pictureSources).vector).resourceId);
    if (!resourceId) throw new Error(local(['图标没有内嵌的 SVG', 'The graphic has no embedded SVG']));
    const asset = await sourceGuard.resource(resourceId);
    const source = decodeBase64(asset.base64);
    const targets = await slideSvgPaintTargets(source, paint, signal);
    const command = { kind: 'presentation.setSvgPaint', slideId, shapeId: text(shape.id), resourceId, sourceHash: sha256Hex(source), paint, targets };
    const result = await host.read({ ...command, view: 'svg-paint' }, signal);
    const { mimeType, dataBase64 } = await slideSvgFile(text(result.content.svgBase64));
    sourceGuard.check(result.document);
    await sourceGuard.verify();
    return { ...command, mimeType, dataBase64, paintedHash: text(result.content.hash) };
  }

  async function exportSlidePictureSource(shape: Fields): Promise<void> {
    const source = slidePictureResources(shape).resource;
    if (!source) return;
    const part = source.split('/').at(-1) ?? '';
    const suffix = part.match(/\.[A-Za-z0-9]+$/u)?.[0] ?? '';
    await host.download(source, safeFilename(text(shape.name), 'slide-picture') + suffix);
  }

  async function layoutSlidePictures(slideId: string, shapes: Fields[], stitchBounds?: Fields, carousel = false): Promise<void> {
    app.popups.closeAll();
    await context.pendingMutation;
    if (!host.signal || !context.editable || currentSlide().id !== slideId) return;
    const source = sourceFor(slideId, carousel
      ? ['图片已变化，请重新打开轮播', 'Pictures changed. Reopen the carousel.']
      : ['图片已变化，请重新排版', 'Pictures changed. Reopen the layout.']);
    const { signal } = source;
    const images: ImageBitmap[] = [];
    const dimensions: { width: number; height: number }[] = [];
    try {
      const size = slideDimensions(context.presentation, currentSlide());
      if (carousel) {
        const surface=currentSlideSurface();
        if (!surface) return;
        openPictureCarousel(app,size,surface,shapes,signal,async options=>{
          await source.verify();
          await context.edit({ kind:'presentation.processPictures', slideId, shapeIds:shapes.map(s=>text(s.id)), ...options });
        });
        return;
      }
      for (const shape of shapes) {
        const resource = slidePictureResources(shape).resource;
        const asset = await source.resource(resource);
        const image = await pictureBitmap(decodeBase64(asset.base64), asset.mime);
        try {
          dimensions.push({ width: image.width, height: image.height });
          const scale = Math.min(1, 720 / Math.max(image.width, image.height));
          images.push(await createImageBitmap(image, { resizeWidth: Math.max(1, Math.round(image.width * scale)),
            resizeHeight: Math.max(1, Math.round(image.height * scale)) }));
        } finally { image.close() }
        source.check();
      }
      openPictureLayout(app, size, shapes, images, signal, async (shapeIds, options) => {
        await source.verify();
        await context.edit({ kind: 'presentation.processPictures', slideId, shapeIds, ...options,
          ...(options.mode === 'stitch' && stitchBounds ? { bounds: readShapeBounds(stitchBounds) } : {}) });
      }, stitchBounds ? dimensions : undefined);
    } catch (error) {
      images.forEach(image => image.close());
      throw error;
    }
  }

  async function adjustSlidePictures(slideId: string, shapes: Fields[], mode: AdjustmentMode): Promise<void> {
    app.popups.closeAll();
    await context.pendingMutation;
    if (!host.signal || host.signal.aborted || !context.editable || currentSlide().id !== slideId) return;
    const { signal, check, verify } = sourceFor(slideId, ['图片已变化，请重新打开工具', 'The pictures changed. Reopen the tool.']);
    const render = async (items: Fields[], adjustment: PictureAdjustment) => {
      const result = await host.read({ view: 'presentation-export-pictures', picturePositions:picturePositions(items), format: 'image/png', adjustment }, signal);
      check(result.document);
      return result.content;
    };
    openPictureAdjustment(app, mode, list(context.presentation.slides), slideId, shapes, signal, {
      preview: async (picture, adjustment) => {
        const result = await render([picture], adjustment);
        const correction = list(result.members)[0]?.correction;
        return { base64: text(result.base64), ...(typeof correction === 'number' ? { correction } : {}) };
      },
      apply: async (items,adjustment) => {
        await verify();
        const pages = new Map<string,string[]>();
        for (const {slideId:page,shapeId} of picturePositions(items)) {
          const ids = pages.get(page) ?? [];
          ids.push(shapeId);
          pages.set(page,ids);
        }
        const commands: SlideCommand[] = [];
        for (const [page,ids] of pages) for (let i=0;i<ids.length;i+=16)
          commands.push({kind:'presentation.processPictures',slideId:page,shapeIds:ids.slice(i,i+16),...adjustment});
        await context.edit(commands.length === 1 ? itemAt(commands, 0) : { kind: 'document.batch', commands });
      },
      download: async (items,adjustment) => {
        const { base64, mime, filename } = await render(items, adjustment);
        downloadFile(new Blob([decodeBase64(text(base64))], { type: text(mime) }), text(filename));
      },
    });
  }

  async function removeSlidePictureBackground(slideId: string, shape: Fields): Promise<void> {
    app.popups.closeAll();
    await context.pendingMutation;
    if (!host.signal || !context.editable || currentSlide().id !== slideId) return;
    const source = sourceFor(slideId, ['图片已变化，请重新打开背景工具', 'The picture changed. Open the background tool again.']);
    const { signal } = source;
    const sourceResource = slidePictureResources(shape).resource;
    const asset = await source.resource(sourceResource);
    const sourceHash = sha256Hex(decodeBase64(asset.base64));
    await openPptxPictureBackgroundPreview(app,asset,signal,async picture => {
      await source.verify();
      await context.edit({ kind:'presentation.replaceImage', slideId, shapeId:text(shape.id),
        sourceResource, sourceHash, ...picture });
    });
  }

  async function exportSlidePictureSelection(slideId: string, shapes: Fields[], settings: PictureExportSettings): Promise<void> {
    await context.pendingMutation;
    if (!host.document || currentSlide().id !== slideId) return;
    const positions = picturePositions(shapes);
    const { signal, revision, check: validate } = sourceFor(slideId,
      ['图片已变化，请重新选择要导出的图片', 'The pictures changed. Select the pictures again.'], false);
    if (settings.local) {
      const name = shapes.length===1 ? itemAt(pictureExportNames(shapes.map(shape=>({
        part:slidePictureResources(shape).resource,name:text(shape.name),
      })),settings), 0) : 'slide-pictures.zip';
      openPathPicker(app,{kind:'save',title:local(['另存图片','Save pictures']),accept:app.tr('save'),
        ...optionalField('workspace', scope.workspace),...optionalField('path', host.document.path),name,
        async confirm([path]) {
          const save=(overwriteVersion?:string)=>app.api('document.save',
            {...scope,copy:'pptx-pictures',path,revision,picturePositions:positions,...settings,overwriteVersion},signal).then(readSavedFile);
          validate();
          const check=await save();
          if (check.existingVersion) {
            if (!await confirmPresentationReplace(app,check.path)) throw new Error(local(['未替换文件，请更改名称或取消。','No file replaced. Choose another name or cancel.']));
            validate();
            await save(check.existingVersion);
          }
        },
      });
      return;
    }
    const result = await host.read({ view: 'presentation-export-pictures',picturePositions:positions,...settings },signal);
    validate(result.document);
    const { base64, mime, filename } = result.content;
    downloadFile(new Blob([decodeBase64(text(base64))], { type: text(mime) }), text(filename));
  }

  return {
    ...createSlideImageInput(session, raster),
    exportSource: exportSlidePictureSource,
    prepareSvgPaint: prepareSlideSvgPaint,
    layoutPictures: layoutSlidePictures,
    adjustPictures: adjustSlidePictures,
    removePictureBackground: removeSlidePictureBackground,
    exportPictureSelection: exportSlidePictureSelection,
  };
}
