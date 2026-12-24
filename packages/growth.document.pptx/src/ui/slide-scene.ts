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
import { button, element } from '@mokrew/workbench/ui/elements';
import { officeLabel, officeLinkTarget, type Caption } from '@mokrew/workbench/ui/values';
import { isList, object as obj, numeric as number, solidColor as color, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { renderOfficeChart } from '@mokrew/document/ui/office-chart';
import { pptxPlaceholderContent, type PptxPlaceholderContent } from '@mokrew/pptx-shared/pptx-placeholders';
import { createSlidePainter } from './slide-painter.js';
import { slideDiagramNodes } from './slide-diagram-pane.js';
import { slideContentInsertions } from './slide-insert-pickers.js';
import { slideVmlClipRegion } from './slide-vml-clip.js';
import { paintSlideBackground } from './slide-background.js';
import { slideDimensions } from './slide-player.js';
import { previewSlideAssets } from './slide-resources.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Painter = ReturnType<typeof createSlidePainter>;
type Drawing = ReturnType<Painter['draw']>;
type Text = ReturnType<Painter['paintText']>;
type Table = ReturnType<Painter['paintTable']>;
type Cell = Parameters<Parameters<Painter['paintTable']>[1]>[0];
type Shape = { shape:Fields; node:HTMLDivElement };
type TextTarget = Shape & Pick<Drawing,'geometry'|'vector'|'lineShape'|'paintRotation'> & {
  source:'slide'|'inherited'; rect:Fields; axisRatio:number; wordArt:ReturnType<Text['paintArt']>;
};

export interface SceneBindings {
  editing:boolean;
  transition:boolean;
  placing(shape:Fields):boolean;
  cell(target:Shape, cell:Cell, editable:boolean):void;
  table(target:Shape, table:Table):void;
  chart(target:Shape, theme:Fields, signal:AbortSignal):void;
  diagram(target:Shape, id:string, control:HTMLButtonElement):void;
  insert(target:Shape, anchor:HTMLButtonElement, kind:PptxPlaceholderContent):void;
  text(target:TextTarget, text:Text):(() => void) | undefined;
}

export function createSlideCanvas(app: Workbench, base: Fields, item: Fields) {
  const surface = element('div', 'slide-surface');
  surface.dataset.pointerSurface = '';
  if (typeof item.id === 'string') surface.dataset.slideId = item.id;
  if (item.hidden) { surface.dataset.hiddenSlide = ''; surface.setAttribute('aria-label', app.tr('slideHidden')) }
  const { width, height } = slideDimensions(base, item);
  surface.style.aspectRatio = String(width / height);
  return surface;
}

// A converted presentation can be viewed before an editor exists. Resolve
// each slide's resources within its preview lifetime, never via a live deck.
export function previewConvertedSlides(app: Workbench, conversion: Fields, navigate: (page: number) => void) {
  const slides = list(conversion.slides).map(row => obj(row.model));
  const base = { slideSize: conversion.dimensions, slides };
  return async (row: Fields, container: HTMLElement, signal: AbortSignal) => {
    const item = obj(row.model);
    const media = new Map(list(row.media).map(entry => [text(entry.key), text(entry.resource)]));
    const work = previewSlideAssets(signal, async key => {
      const id = media.get(key);
      if (!id) throw new Error(officeLabel(app, ['缺少幻灯片资源', 'Missing slide resource']));
      return app.resourceBlob(id);
    });
    const surface = createSlideCanvas(app, base, item);
    container.replaceChildren(surface);
    mountSlideScene(surface, slideDimensions(base, item), {
      app, item, base, slides, work, pictureUrl: work.url, lifetime: signal, navigate,
      staticPreview: true, documentSurface: false, printing: false, master: false,
      get disposed() { return signal.aborted },
    });
    await work.ready();
  };
}

// The same scene is used for the editor, slide show, print and previews.
// Only the panel that owns the active document can mutate a selection.
export function mountSlideScene(surface:HTMLElement, size:{width:number;height:number},
  page:Parameters<typeof createSlidePainter>[0], bind?:SceneBindings) {
  const {width,height} = size;
  const {base,item,staticPreview,documentSurface,editingSignal,actionInShow,master,navigate} = page;
  const fill = obj(obj(item.background).fill);
  if (fill.kind) paintSlideBackground(surface, fill, size, page.pictureUrl, page.work?.signal);
  else surface.style.background = color(item.background);
  const presenting = !!actionInShow;
  const local = (caption:Caption) => officeLabel(page.app,caption);
  const { groupLabel, unavailableSlideLink, markUnavailableSlideLink, paintText, paintTable, draw } = createSlidePainter(page);
  const addShape = (shape: Fields, parent: HTMLElement, parentWidth: number, parentHeight: number,
    offsetX: number, offsetY: number, editable: boolean, source: 'slide' | 'inherited', announce = true,
    inheritedFill: Fields = {}, axisRatio = 1, ancestorOrientation?: DOMMatrixReadOnly) => {
    const rect = obj(shape.bounds ?? shape.transform ?? shape);
    const node = element('div', 'slide-shape');
    const placement = Boolean(bind?.placing(shape));
    const pointSize = (value: number) => value * 12700 / parentWidth * 100 + 'cqw';
    if (shape.hidden === true) return;
    editable = editable && obj(shape.locks).noSelect !== true;
    const accessible = announce && (editable || shape.decorative !== true);
    const group = accessible && shape.type === 'group' && !editable ? groupLabel(shape) : '';
    if (!accessible) node.setAttribute('aria-hidden', 'true');
    else if (group) {
      node.setAttribute('role', 'img');
      node.setAttribute('aria-label', group);
    }
    if ((documentSurface || bind?.transition) && !placement && typeof shape.id === 'string') node.dataset.slideTextObject = source + ':' + shape.id;
    if (shape.legacyVml === true) node.dataset.legacyVml = '';
    if (number(rect.width) > 0 || number(rect.height) > 0) {
      node.style.position = 'absolute';
      node.style.left = ((number(rect.x) - offsetX) / parentWidth * 100) + '%';
      node.style.top = ((number(rect.y) - offsetY) / parentHeight * 100) + '%';
      node.style.width = Math.max(.2, number(rect.width) / parentWidth * 100) + '%';
      node.style.height = Math.max(.2, number(rect.height) / parentHeight * 100) + '%';
    }
    let syncResizeHandles: (() => void) | undefined;
    const { childFill, geometry, preset, vector, lineShape, orientation, paintRotation } = draw({
      shape, node, rect, pointSize, editable, accessible, source, inheritedFill, parentWidth, parentHeight, axisRatio, ancestorOrientation,
      resized: () => syncResizeHandles?.(),
    });
    const target = { shape, node };
    if (shape.type === 'table') {
      const result = paintTable({ shape, node, pointSize, editable, accessible, inheritedFill },
        cell => bind?.cell(target, cell, editable));
      if (editable) bind?.table(target, result);
    }
    if (shape.type === 'chart') {
      const theme = obj(obj(item.theme).colors);
      node.classList.add('office-slide-chart-shape');
      if (editable && editingSignal && documentSurface && !master) bind?.chart(target, theme, editingSignal);
      else node.append(renderOfficeChart(shape, theme));
    }
    if (shape.type === 'diagram') {
      const diagram = obj(shape.diagram);
      const cached = list(diagram.drawing);
      const labels = isList(diagram.labels) ? diagram.labels.filter((label): label is string => typeof label === 'string') : [];
      const frame = element('div', 'office-slide-diagram');
      frame.style.cssText = 'position:absolute;inset:0;container-type:inline-size;overflow:hidden;';
      frame.dataset.slideDiagram = String(shape.id);
      const interactive = editable && documentSurface && source === 'slide' && !master;
      if (accessible) {
        frame.setAttribute('role', interactive ? 'group' : 'img');
        frame.setAttribute('aria-label', [text(shape.description ?? shape.name), ...labels].filter(Boolean).join(' · '));
      }
      const view = obj(diagram.viewport);
      if (cached.length && number(view.width) && number(view.height)) {
        frame.dataset.diagramLayout = text(obj(diagram.layout).name);
        const byDrawing = new Map<string, Fields>();
        if (interactive) for (const item of slideDiagramNodes(shape)) for (const id of isList(item.drawingIds) ? item.drawingIds : []) {
          byDrawing.set(text(id), item);
        }
        const controls: HTMLButtonElement[] = [];
        const positionControls = local(['节点位置由图示版式决定', 'The SmartArt layout determines node position']);
        for (const child of cached) {
          const rendered = addShape(child, frame, number(view.width), number(view.height), number(view.x), number(view.y), false, 'inherited', false);
          const semantic = rendered && byDrawing.get(text(child.diagramModelId));
          if (!rendered || !semantic) continue;
          const nodeId = text(semantic.id);
          const control = element('button', 'office-slide-diagram-node-hit');
          control.type = 'button';
          control.dataset.slideDiagramNode = nodeId;
          control.setAttribute('aria-label', text(semantic.text) || local(['图示节点', 'SmartArt node']));
          control.setAttribute('aria-description', positionControls);
          control.title = positionControls;
          const { left, top, width, height, transform } = rendered.style;
          Object.assign(control.style, { left, top, width, height, transform });
          control.addEventListener('pointerdown', event => event.stopPropagation());
          bind?.diagram(target, nodeId, control);
          control.addEventListener('keydown', event => {
            event.stopPropagation();
            if (event.key === 'Escape') {
              event.preventDefault();
              node.focus({ preventScroll: true });
            }
          });
          controls.push(control);
        }
        frame.append(...controls);
      } else frame.append(element('div', 'word-diagram-fallback', labels.join(' · ') || local(['无法渲染 SmartArt', 'SmartArt preview unavailable'])));
      node.append(frame);
    }
    if (shape.type === 'group') {
      const children = obj(shape.childBounds);
      const childWidth = number(children.width) || number(rect.width) || parentWidth;
      const childHeight = number(children.height) || number(rect.height) || parentHeight;
      const nextAxisRatio = axisRatio * ((number(rect.width) || childWidth) / childWidth)
        / ((number(rect.height) || childHeight) / childHeight);
      node.classList.add('office-slide-group');
      if (shape.groupCompensation) node.dataset.groupCompensation = text(shape.groupCompensation);
      for (const member of list(shape.children)) addShape(member, node,
        childWidth, childHeight,
        number(children.x), number(children.y), editable, source, accessible && !group,
        childFill, nextAxisRatio, orientation);
    }
    const layout = paintText({
      shape, node, pointSize, editable, accessible, geometry, preset, vector: !!vector, source, rect, placement,
    });
    const { selectable, placeholderType, paintArt, attachLayout } = layout;
    if (documentSurface && selectable && source === 'slide' && parent === surface && !master) {
      const kinds = pptxPlaceholderContent(shape);
      if (kinds.length) {
        const actions = element('div', 'office-slide-content-actions');
        actions.setAttribute('role', 'group');
        actions.setAttribute('aria-label', local(['在内容占位符中插入', 'Insert into content placeholder']));
        node.dataset.slideContentPlaceholder = placeholderType;
        if (obj(shape.placeholder).orientation === 'vert') actions.dataset.vertical = 'true';
        node.setAttribute('aria-label', text(shape.name) || local(['内容占位符', 'Content placeholder']));
        for (const kind of kinds) {
          const { caption, icon: glyph } = slideContentInsertions[kind];
          const insert = button(local(['在占位符中插入' + caption[0], 'Insert ' + caption[1].toLowerCase() + ' into placeholder']), event => {
            const anchor = event.currentTarget as HTMLButtonElement;
            bind?.insert(target, anchor, kind);
          }, glyph);
          insert.dataset.slidePlaceholderInsert = kind;
          actions.append(insert);
        }
        node.append(actions);
      }
    }
    const wordArt = paintArt();
    if (!editable && !staticPreview) {
      const action = obj(shape.clickAction);
      const href = action.kind === 'external' ? officeLinkTarget(text(action.target)) : undefined;
      const unavailable = unavailableSlideLink(action);
      if (href || action.kind === 'slide' || unavailable || presenting && action.kind === 'relative') {
        node.classList.add('office-slide-link');
        if (accessible) {
          node.tabIndex = 0;
          node.setAttribute('role', 'link');
          node.setAttribute('aria-label', group || text(action.tooltip || shape.description || shape.title || shape.text || shape.name || action.target));
        }
        if (typeof action.tooltip === 'string' && action.tooltip) node.title = action.tooltip;
        if (unavailable) markUnavailableSlideLink(node);
        const activate = (event: Event) => {
          if (event.target instanceof Element && event.target.closest('a, button, audio, video')) return;
          event.preventDefault();
          event.stopPropagation();
          if (unavailable) return;
          if (href) {
            actionInShow?.(action,node,false);
            window.open(href, '_blank', 'noopener,noreferrer');
          } else if (actionInShow) actionInShow(action, node, false);
          else {
            const destination = list(base.slides).findIndex(page => page.partPath === action.target);
            if (destination >= 0) navigate(destination + 1);
          }
        };
        node.addEventListener('click', activate);
        if (accessible) node.addEventListener('keydown', event => { if (event.key === 'Enter' || event.key === ' ') activate(event) });
      }
      const hover = obj(shape.hoverAction);
      if (unavailableSlideLink(hover)) {
        const hint = local(['悬停动作的目标幻灯片不可用', 'Hover destination slide unavailable']);
        node.dataset.hoverUnavailable = 'true';
        node.title = node.title ? node.title + ' · ' + hint : hint;
        if (!unavailable) node.setAttribute('aria-description',hint);
      }
      if (actionInShow && (hover.kind === 'relative' || hover.kind === 'slide')) {
        node.addEventListener('pointermove', event => { event.stopPropagation(); actionInShow(hover, node, true) });
      }
    }
    if (presenting && typeof shape.id === 'string') node.dataset.presentationShape = shape.id;
    if (page.printing && typeof shape.id === 'string') node.dataset.videoShape = shape.id;
    syncResizeHandles = bind?.text({ ...target, rect, source, axisRatio, geometry, vector, lineShape, paintRotation, wordArt }, layout);
    parent.append(node);
    attachLayout();
    return node;
  };
  const paperLayer = () => {
    if (!surface.parentElement?.classList.contains('office-slide-workspace')) return surface;
    const layer = element('div', 'office-slide-paper-layer');
    surface.append(layer);
    return layer;
  };
  const inherited = list(item.inheritedElements);
  if (inherited.length) {
    const layer = paperLayer();
    if (layer !== surface) layer.classList.add('office-slide-inherited-layer');
    for (const shape of inherited) addShape(shape, layer, width, height, 0, 0, false, 'inherited');
  }
  for (const shape of list(item.elements ?? item.shapes)) addShape(shape, surface, width, height, 0, 0, Boolean(bind?.editing), 'slide');
  const legacy = list(obj(item.legacy).preview);
  if (legacy.length) {
    const layer = paperLayer();
    for (const shape of legacy) {
      const area = slideVmlClipRegion(shape, { host: layer, width, height, x: 0, y: 0 });
      addShape(shape, area.host, area.width, area.height, area.x, area.y, false, 'inherited');
    }
  }
  return (shape:Fields) => addShape(shape, surface, width, height, 0, 0, true, 'slide');
}
