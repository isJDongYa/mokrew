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
import { finite, isObject } from '@mokrew/contracts/field-values';
import { tabKey } from '@mokrew/workbench/workbench';
import type { Tab } from '@mokrew/workbench/workbench';
import { button, element, icon } from '@mokrew/workbench/ui/elements';
import type { Panel } from './panels.js';
import type { Workbench } from './web.js';

type Loader = (signal: AbortSignal) => Promise<Blob>;
type Tiff = ReturnType<typeof import('./tiff-engine.js').openTiff>;
type ViewState = { zoom: number; fit: boolean; page: number };
const minZoom = 10;
const maxZoom = 800;

export function unsupportedFile(app: Workbench, name: string): HTMLElement {
  const panel = element('div', 'unsupported-file');
  panel.append(icon('file-warning'), element('strong', '', app.tr('unsupportedFileFormat')), element('span', 'muted', name));
  return panel;
}

export function createImageView(app: Workbench, tab: Tab, host: HTMLElement, load: Loader): Panel {
  host.classList.add('image-pane');
  const storage = app.storage(':image:' + tabKey(tab));
  const previous: Partial<ViewState> = {};
  try {
    const saved:unknown=JSON.parse(localStorage.getItem(storage) || '{}');
    if(isObject(saved)){
      if(finite(saved.zoom))previous.zoom=saved.zoom;
      if(typeof saved.fit==='boolean')previous.fit=saved.fit;
      if(finite(saved.page))previous.page=saved.page;
    }
  } catch { /* Use the defaults. */ }
  const state: ViewState = {
    zoom: Math.min(maxZoom, Math.max(minZoom, Number(previous.zoom) || 100)),
    fit: previous.fit !== false,
    page: Math.max(0, Math.floor(Number(previous.page) || 0)),
  };
  const controller = new AbortController();
  const { signal } = controller;
  const toolbar = element('div', 'panel-toolbar image-toolbar');
  const viewport = element('div', 'image-viewport');
  const stage = element('div', 'image-stage');
  const status = element('span', 'image-zoom');
  const pageCount = element('span', 'image-page');
  const paging = element('div', 'image-paging');
  const less = button(app.tr('zoomOut'), () => zoom(state.zoom - 25), 'minus');
  const more = button(app.tr('zoomIn'), () => zoom(state.zoom + 25), 'plus');
  const fit = button(app.tr('fitImage'), () => { state.fit = true; layout(); remember() }, 'maximize-2');
  const actual = button(app.tr('actualSize'), () => zoom(100), 'ratio');
  const before = button(app.tr('previousPage'), () => page(state.page - 1), 'chevron-left');
  const after = button(app.tr('nextPage'), () => page(state.page + 1), 'chevron-right');
  toolbar.append(less, more, fit, actual, status, paging);
  paging.append(before, pageCount, after);
  paging.hidden = true;
  viewport.append(stage);
  host.append(toolbar, viewport);
  viewport.tabIndex = 0;
  viewport.setAttribute('aria-label', tab.name);

  let picture: HTMLImageElement | HTMLCanvasElement | undefined;
  let url: string | undefined;
  let width = 0;
  let height = 0;
  let tiff: Tiff | undefined;
  function remember(): void { localStorage.setItem(storage, JSON.stringify(state)) }
  function layout(): void {
    const factor = state.fit && width && height
      ? Math.min(1, Math.max(1, viewport.clientWidth - 24) / width, Math.max(1, viewport.clientHeight - 24) / height)
      : state.zoom / 100;
    if (picture && width && height) {
      picture.style.inlineSize = Math.max(1, width * factor) + 'px';
      picture.style.blockSize = Math.max(1, height * factor) + 'px';
    }
    status.textContent = state.fit ? app.tr('fitImage') : state.zoom + '%';
    less.disabled = !width || (!state.fit && state.zoom <= minZoom);
    more.disabled = !width || (!state.fit && state.zoom >= maxZoom);
    actual.disabled = fit.disabled = !width;
    fit.setAttribute('aria-pressed', String(state.fit));
    actual.setAttribute('aria-pressed', String(!state.fit && state.zoom === 100));
  }
  function zoom(value: number): void {
    state.fit = false;
    state.zoom = Math.min(maxZoom, Math.max(minZoom, value));
    layout();
    remember();
  }
  function error(): void {
    if (signal.aborted) return;
    width = height = 0;
    stage.replaceChildren(element('span', 'muted', app.tr('imageLoadFailed')));
    layout();
  }
  function page(index: number): void {
    if (!tiff || !(picture instanceof HTMLCanvasElement) || index < 0 || index >= tiff.pages) return;
    try {
      const pixels = tiff.image(index);
      picture.width = width = pixels.width;
      picture.height = height = pixels.height;
      picture.getContext('2d')?.putImageData(pixels, 0, 0);
      stage.replaceChildren(picture);
      layout();
    } catch { error() }
    state.page = index;
    paging.hidden = tiff.pages < 2;
    pageCount.textContent = (index + 1) + ' / ' + tiff.pages;
    before.disabled = index === 0;
    after.disabled = index + 1 >= tiff.pages;
    remember();
  }
  const observer = new ResizeObserver(layout);
  observer.observe(viewport);
  layout();
  app.act(async () => {
    try {
      const blob = await load(signal);
      if (signal.aborted) return;
      const mime = tab.mime ?? blob.type;
      const signature = await blob.slice(0, 4).arrayBuffer();
      if (signal.aborted) return;
      const hex = [...new Uint8Array(signature)].map(byte => byte.toString(16).padStart(2, '0')).join('');
      if (mime === 'image/tiff' || /\.tiff?$/iu.test(tab.name) || /^(?:49492[ab]00|4d4d002[ab])$/u.test(hex)) {
        const [{ openTiff }, bytes] = await Promise.all([import('./tiff-engine.js'), blob.arrayBuffer()]);
        if (signal.aborted) return;
        tiff = openTiff(bytes);
        if (!tiff.pages) { error(); return }
        picture = element('canvas', 'preview-image');
        picture.setAttribute('role', 'img');
        picture.setAttribute('aria-label', tab.name);
        page(Math.min(state.page, tiff.pages - 1));
      } else {
        const image = element('img', 'preview-image');
        picture = image;
        image.alt = tab.name;
        image.addEventListener('load', () => {
          width = image.naturalWidth; height = image.naturalHeight; layout();
        }, { once: true });
        image.addEventListener('error', error, { once: true });
        const typed = mime.startsWith('image/') && mime !== blob.type ? new Blob([blob], { type: mime }) : blob;
        image.src = url = URL.createObjectURL(typed);
        stage.append(image);
      }
    } catch { error() }
  });
  return { key: tabKey(tab), dispose: () => {
    controller.abort(); observer.disconnect(); if (url) URL.revokeObjectURL(url);
  } };
}
