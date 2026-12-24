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
import { readDocumentAsset } from '@mokrew/document/ui/document-results';
import { finite, reader, shape, text as isText } from '@mokrew/contracts/response-checks';
import { itemAt, numeric as number, object as obj, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { captureDocumentRevision } from '@mokrew/document/ui/document-output';
import { safeFilename, downloadFile } from '@mokrew/workbench/ui/download';
import { element } from '@mokrew/workbench/ui/elements';
import { blobBase64, officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { SlideEditorCursor, SlideEditorHost } from './slide-editor-host.js';
import type { createPresentationMedia } from './slide-media-frame.js';
import type { SlideAssetScope } from './slide-resources.js';
import { exportOfficeObjectImage } from '@mokrew/document/ui/office-object-image';
import { slideShowPages, slideDimensions } from './slide-player.js';
import { openPresentationOutput } from './pptx-publish.js';
import { exportSlideVideo } from './slide-video.js';
import { slideNotes } from './office-slides.js';
import { openPageImages } from './pptx-page-images.js';
import { exportSlideBackgroundImage, waitForSlideBackgrounds } from './slide-background.js';
import { slideTitle } from './slide-navigation.js';
import { slideNotesDocument } from './slide-notes-document.js';
import { waitForSlideTextPaint } from './slide-text-paint.js';
import { planVideo } from './slide-video-scene.js';

const readDocumentId = reader(shape({id: isText, revision: finite}), 'presentation');
const readSavedFile = reader(shape({path: isText}), 'document.save');

type SlideRenderer = {
  image(run: () => Promise<void>): Promise<void>;
  resources: ReturnType<typeof createPresentationMedia>['resources'];
  render(deck: Fields, page: Fields, work: SlideAssetScope): HTMLElement;
};

export function createSlideOutput(host: SlideEditorHost, cursor: SlideEditorCursor, renderer: SlideRenderer) {
  const { app, tab, scope, pictureUrl } = host;
  const { currentSlide, documentRoot } = cursor;
  const { resources, render } = renderer;
  const local = (caption: Caption) => officeLabel(app, caption);
  const captureSource = () => captureDocumentRevision(host, local(['文稿已修改，请重新预览', 'Presentation changed. Reopen the preview.']));

  async function mountSlideForExport(deck: Fields, page: Fields): Promise<HTMLElement> {
    const { width, height } = slideDimensions(deck, page);
    const source = captureSource();
    const rendering = resources.assets(source.signal, source.revision, source.astRevision);
    const capture = render(deck, { ...page, hidden:false }, rendering);
    capture.style.cssText += `;position:relative;inline-size:${width / 9525}px;block-size:${height / 9525}px;box-shadow:none;margin:0;`;
    const stage = element('div');
    stage.style.cssText = 'position:fixed;top:0;left:-100000px;pointer-events:none;';
    stage.setAttribute('aria-hidden', 'true');
    stage.append(capture);
    window.document.body.append(stage);
    try {
      // Picture loading may still be assigning src, in particular after the first
      // unsaved edit. Wait for the resource and any effect/fallback decode before cloning.
      await Promise.all([rendering.ready(),waitForSlideBackgrounds(capture),waitForSlideTextPaint(capture)]);
      await document.fonts.ready;
      source.check();
      return capture;
    } catch (error) { stage.remove(); throw error }
  }

  async function rasterSlide(deck: Fields, page: Fields, density?: number, transparent = false): Promise<Blob> {
    const capture = await mountSlideForExport(deck, page);
    if (transparent) capture.style.background = 'none';
    try { return await exportOfficeObjectImage(capture, capture, density) }
    finally { capture.parentElement?.remove() }
  }

  async function publishPresentation(initial:'pdf'|'png'|'pictures') {
    await cursor.flush();
    await host.pending;
    if (!host.signal || !host.document) return;
    const {id, revision, signal: lifetime} = captureSource();
    openPresentationOutput(app,tab,id,initial,lifetime,(source,signal)=>{
      const work=resources.assets(signal,revision,undefined,resource=>app.api(
        'document.resource',{...scope,id:source.id,revision:source.revision,resource},signal).then(readDocumentAsset));
      return {
        draw:page=>render(source.deck,page,work),
        ready:async () => { await work.ready() },
      };
    });
  }

  async function planPageImages(): Promise<void> {
    await cursor.flush();
    await host.pending;
    if (!host.signal || !host.document) return;
    const { name } = host.document;
    const { signal, check } = captureSource();
    const deck = cursor.presentation;
    const pages = list(deck.slides);
    if (!pages.length || signal.aborted) return;
    openPageImages(app, {
      name: safeFilename(name.replace(/\.[^.]+$/u, ''), 'slides'), count: pages.length, current: cursor.slide + 1, signal,
      render: async (page, density, transparent) => {
        check();
        const blob = await rasterSlide(deck, itemAt(pages, page-1), density, transparent);
        check();
        return blob;
      },
      download: async (file, filename) => {
        const state = readDocumentId(await app.api('document.status', scope, signal));
        check(state);
        downloadFile(file, filename);
      },
    });
  }

  function exportCurrentSlideRaster(): Promise<void> {
    return renderer.image(async () => {
      await cursor.flush();
      await host.pending;
      const source = captureSource();
      const deck = cursor.presentation;
      const page = currentSlide();
      const result = await rasterSlide(deck, page);
      source.check();
      downloadFile(result, safeFilename(slideTitle(page), 'slide') + '.png');
    });
  }

  function planSlideVideo(anchor: HTMLElement): void {
    const current = host.document;
    if (!current) return;
    const looping = obj(cursor.presentation.showProperties).loop === true;
    app.form(anchor, [
      { id: 'fallback', label: local(['无计时页的停留毫秒数', 'Untimed slide duration (ms)']), type: 'number', value: '5000' },
      { id: 'fps', label: local(['每秒帧数', 'Frames per second']), value: '30',
        options: ['30','24','15'].map(value => ({ value, label: value })) },
      { id: 'style', label: local(['导出内容', 'Export content']), value: 'show', options: [
        { value: 'show', label: local(['放映效果和本地音轨', 'Animations and local audio']) },
        { value: 'posters', label: local(['静态页面，无声硬切', 'Static slides, silent cuts']) },
      ] },
      ...(looping ? [{ id: 'rounds', label: local(['循环放映次数', 'Show repetitions']), type: 'number' as const, value: '' }] : []),
      { id: 'events', type: 'textarea', value: '', label: local([
        '每行一项，按放映次序计毫秒。示例「顺序 1 3 1」「1 500 1200」「1.90 500」「暂停 1 800 300」「结束 1 2000」。暂停时长另计，未指定的手动媒体显示封面',
        'One per line, in ms by occurrence. Try “route 1 3 1”, “1 500 1200”, “1.90 500”, “pause 1 800 300”, “end 1 2000”. Pauses add time. Unscheduled manual media show posters.',
      ]) },
      { id:'output', label:local(['视频保存路径（可选 .webm）','Video path (optional .webm)']),value:'' },
    ], async ({ fallback, fps, rounds, events = '', style, output = '' }) => {
      if(output.trim()&&!/\.webm$/iu.test(output.trim()))throw new Error(local(['请使用 .webm 文件名','Use a .webm filename']));
      const fallbackMs = Number(fallback);
      if (!Number.isSafeInteger(fallbackMs) || fallbackMs <= 0) throw new RangeError(local(['请输入有效的停留时间', 'Enter a valid slide duration']));
      await cursor.flush();
      await host.pending;
      if (host.document?.id !== current.id) return;
      const { signal, revision, check } = captureSource();
      const deck = cursor.presentation;
      const pages = slideShowPages(deck, 'beginning', cursor.slide);
      const size = slideDimensions(deck, pages[0] ?? {});
      const plan = planVideo(pages, { settings: obj(deck.showProperties), fallback: fallbackMs, rounds: looping ? Number(rounds) : 1,
        posters: style === 'posters', events, media: async id => {
          check();
          const asset = await resources.exportMedia(id);
          check();
          return asset;
        },
        surface: page => mountSlideForExport(deck, page), signal, check });
      const video = await exportSlideVideo(plan.pages, size.width / size.height, signal, Number(fps), plan.audio);
      check();
      if(output.trim()){
        const base64=await blobBase64(video);
        check();
        const result=readSavedFile(await app.api('document.save',{...scope,revision,path:output.trim(),copy:'pptx-output',base64},signal));
        app.alert(local(['已输出视频 ','Exported video '])+result.path);
      }else downloadFile(video, safeFilename(current.name.replace(/\.\w+$/u, ''), 'presentation') + '.webm');
    },local(['输出','Export']),undefined,{label:local(['输出为视频','Export video'])});
  }

  function exportSlideNotesDocument(): void {
    const deck = cursor.presentation;
    const slides = list(deck.slides).map((item, index) => ({
      title: slideTitle(item), number: index + (number(obj(deck.properties).firstSlideNumber) || 1),
      outline: list(item.elements), notes: slideNotes(item),
    }));
    const title = (host.document?.name ?? 'slides').replace(/\.(?:pptx|pptm|potx)$/iu, '');
    const asset = slideNotesDocument(title, slides, local(['页面摘要', 'Page summary']), local(['讲者备注', 'Speaker notes']));
    downloadFile(asset, safeFilename(title, 'presentation') + '-notes.docx');
  }

  async function exportSlideBackground(id?: string, design?: Fields): Promise<void> {
    const presentation = cursor.presentation;
    const slide = design ?? (id ? list(presentation.slides).find(item => item.id === id) : currentSlide());
    if (!slide) return;
    const fill = obj(obj(slide.background).fill);
    const source = captureSource();
    const asset = await exportSlideBackgroundImage(fill, slideDimensions(presentation, slide), pictureUrl);
    source.check();
    downloadFile(asset, safeFilename(text(slide.name), 'slide') + '-background.png');
  }

  async function exportSlideObject(shape: Fields): Promise<void> {
    const page = (list(cursor.presentation.slides).findIndex(item => item.id === currentSlide().id) + 1);
    const selector = `.slide-surface[data-document-page="${page}"] [data-slide-shape="${CSS.escape(text(shape.id))}"]`;
    const node = documentRoot.querySelector<HTMLElement>(selector);
    const surface = node?.closest<HTMLElement>('.slide-surface');
    if (!node || !surface) return;
    const source = captureSource();
    const asset = await exportOfficeObjectImage(node, surface);
    source.check();
    downloadFile(asset, safeFilename(text(shape.name), 'slide-object') + '.png');
  }

  return {
    publish: publishPresentation, images: planPageImages, video: planSlideVideo, raster: rasterSlide,
    notes: exportSlideNotesDocument, page: exportCurrentSlideRaster,
    object: exportSlideObject, background: exportSlideBackground,
  };
}
