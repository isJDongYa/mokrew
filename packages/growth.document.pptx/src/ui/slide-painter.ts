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
import { paintSlideText, paintSlideTable, type SlideTextPage } from './slide-text-painter.js';
import { element, icon } from '@mokrew/workbench/ui/elements';
import { omitUndefined, isList, object as obj, numeric as number, records as list, stringValue as text, solidColor as color, type Fields } from '@mokrew/contracts/field-values';
import { officeLabel, officeLinkTarget, type Caption } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { renderWordMath, wordMathNode, wordMathSlot } from '@mokrew/document/ui/office-math';
import type { createPresentationMedia } from './slide-media-frame.js';
import type { SlideAssetScope } from './slide-resources.js';
import type { slideShowAudio } from './office-slide-media.js';
import { slidePictureResources } from './slide-picture-sources.js';
import { mountPptxDrawing3d } from './pptx-drawing-3d.js';
import { mountPptxDrawingShapeEffects, mountPptxPictureShapeEffects } from './pptx-picture-shape-effects.js';
import { placedPictureUrl, slidePaintCss } from './slide-background.js';
import { slideDrawingTransform } from './slide-canvas-coordinates.js';
import { isSlideLineShape } from './slide-connector-controls.js';
import { renderSlideInk } from './slide-ink.js';
import { slidePictureNeedsRaster } from './slide-picture-effects.js';
import { mountSlideStrokeHitArea, slideShapeGeometry } from './slide-shape-geometry.js';

type Page = Pick<SlideTextPage, 'lifetime' | 'measure' | 'slideTypography'> & {
  app: Workbench;
  base: Fields;
  item: Fields;
  slides: Fields[];
  staticPreview: boolean;
  documentSurface: boolean;
  master: boolean;
  printing: boolean;
  readonly disposed: boolean;
  actionInShow?: (action: Fields, node: HTMLElement, hover: boolean) => void;
  navigate(page: number): void;
  submit?(command: SlideCommand): void;
  pictureUrl(resource: string): Promise<string>;
  work?: SlideAssetScope;
  editingSignal?: AbortSignal;
  media?: ReturnType<typeof createPresentationMedia>;
  mediaLifetime?: AbortSignal;
  showAudio?: ReturnType<typeof slideShowAudio>;
};

type Drawing = {
  shape: Fields;
  node: HTMLElement;
  rect: Fields;
  pointSize(value: number): string;
  editable: boolean;
  accessible: boolean;
  source: 'slide' | 'inherited';
  inheritedFill: Fields;
  parentWidth: number;
  parentHeight: number;
  axisRatio: number;
  ancestorOrientation?: DOMMatrixReadOnly;
  resized(): void;
};

export function createSlidePainter(host: Page) {
  const { app, submit, item, base, slides, staticPreview, documentSurface, actionInShow,
    work, pictureUrl, editingSignal, media, mediaLifetime, showAudio } = host;
  const pictures = work ?? media?.resources;
  if (!pictures) throw new Error('A presentation surface needs a resource provider');
  const resourceUrl = work?.url ?? pictureUrl;
  const local = (caption: Caption) => officeLabel(app, caption);

  const alternative = (shape: Fields): string => text(shape.description) || text(shape.title);
  const groupLabel = (shape: Fields): string => alternative(shape) || list(shape.children)
    .filter(child => child.hidden !== true && child.decorative !== true)
    .map(child => child.type === 'group' ? groupLabel(child) : alternative(child) || text(child.text))
    .filter(Boolean).join(' ').trim() || text(shape.name);
  const unavailableSlideLink = (action: Fields) => action.kind === 'unresolved' && obj(action.actionSetting).kind === 'slide';
  const markUnavailableSlideLink = (node: HTMLElement) => {
    const reason = local(['目标幻灯片不可用', 'Destination slide unavailable']);
    node.classList.add('office-slide-link-unavailable');
    node.setAttribute('aria-disabled', 'true');
    node.setAttribute('aria-description', reason);
    node.title = node.title ? node.title + ' · ' + reason : reason;
  };
  const slideRun = (run: Fields, editable: boolean, accessible: boolean, address?: { shapeId: string; paragraph: number }, mathPointSize?: (points: number) => string): HTMLElement => {
    if (run.math) {
      const data = obj(run.math);
      const canEdit = submit && editable && address && typeof item.id === 'string';
      const math = renderWordMath(data, canEdit ? local(['编辑公式项', 'Edit equation term']) : undefined,
        local(['填写空白公式项', 'Fill blank equation term']), mathPointSize);
      if (math) {
        const span = element('span', 'slide-equation');
        math.style.fontFamily = '"Cambria Math", "STIX Two Math", "Latin Modern Math", "STIX Math", math';
        math.setAttribute('data-slide-math', text(data.id));
        span.append(math);
        if (canEdit) {
          const edit = (event: Event, placeholderOnly = false) => {
            if (!(event.target instanceof Element)) return;
            const slot = event.target.closest('[data-word-math-slot]');
            if (!slot || placeholderOnly && !slot.hasAttribute('data-word-math-placeholder')) return;
            const cursor = slot.getAttribute('data-word-math-slot') ?? '';
            const source = wordMathNode(data, cursor);
            const expected = source && (wordMathSlot(source) ?? (typeof source.linear === 'string' ? source.linear : undefined));
            if (expected === undefined || typeof data.ordinal !== 'number') return;
            const equation = data.ordinal;
            event.preventDefault();
            event.stopPropagation();
            app.form(slot.getBoundingClientRect(), [{ id: 'text', label: local(['公式项内容', 'Equation term']), value: expected }],
              ({ text: value }) => submit({ kind: 'presentation.setMathSlot', slideId: text(item.id), shapeId: address.shapeId,
                paragraph: address.paragraph, equation, address: cursor, expected, text: value ?? '' }));
          };
          span.addEventListener('click', event => edit(event, true));
          span.addEventListener('dblclick', event => edit(event));
          span.addEventListener('keydown', event => { if (event.key === 'Enter' || event.key === 'F2') edit(event) });
        }
        return span;
      }
    }
    const hyperlink = obj(run.hyperlink);
    const target = text(hyperlink.target);
    const external = hyperlink.kind === 'external' ? officeLinkTarget(target) : undefined;
    const slide = hyperlink.kind === 'internal' && target ? slides.findIndex(page => page.partPath === target) : -1;
    if (!staticPreview && !editable && unavailableSlideLink(obj(run.clickAction))) {
      const link = element('span', 'office-slide-link', text(run.text));
      if (accessible) {
        link.setAttribute('role', 'link');
        link.tabIndex = 0;
      }
      link.title = text(run.tooltip);
      markUnavailableSlideLink(link);
      link.addEventListener('click', event => event.stopPropagation());
      return link;
    }
    if (host.printing && external) {
      // Chromium emits a PDF annotation from the link. Keep paper preview
      // passive and never resolve internal links against a filtered range.
      const link = element('a','slide-text-link',text(run.text));
      link.href = external;
      link.tabIndex = -1;
      link.rel = 'noopener noreferrer';
      link.addEventListener('click', event => event.preventDefault());
      link.addEventListener('auxclick', event => event.preventDefault());
      return link;
    }
    if (staticPreview || !external && slide < 0) return element('span', '', text(run.text));
    const link = element('a', 'slide-text-link', text(run.text));
    link.href = external ?? '#slide-' + (slide + 1);
    if (external) {
      link.target = '_blank';
      link.rel = 'noopener noreferrer';
    }
    if (!accessible) link.tabIndex = -1;
    if (run.tooltip) link.title = text(run.tooltip);
    link.addEventListener('click', event => {
      if (editable && event.detail > 0 && !event.ctrlKey && !event.metaKey) {
        event.preventDefault();
        return;
      }
      event.stopPropagation();
      if (external) return;
      event.preventDefault();
      if (actionInShow) actionInShow({ kind: 'slide', target }, link, false);
      else host.navigate(slide + 1);
    });
    return link;
  };

  const draw = ({ shape, node, rect, pointSize, editable, accessible, source, inheritedFill, parentWidth,
    parentHeight, axisRatio, ancestorOrientation, resized }: Drawing) => {
    const directFill = obj(shape.fill);
    const effectiveFill = directFill.kind === 'group' ? inheritedFill : directFill;
    const geometry = obj(shape.geometry);
    if (geometry.unavailable && documentSurface) {
      node.dataset.slideGeometryUnavailable = text(obj(geometry.unavailable).reason);
      node.title = local(['自定义几何公式循环，当前显示矩形外观。','Circular geometry reference. Showing a rectangle.']);
    }
    const preset = text(shape.preset ?? geometry.preset);
    if (preset) node.dataset.shapePreset = preset;
    const stroke = color(obj(shape.line).color) || color(obj(obj(shape.line).fill).color);
    const solidThumbnailRect = item.paperThumbnail === true && preset === 'rect'
      && effectiveFill.kind === 'solid' && !stroke;
    const rotation = number(shape.rotation);
    const drawingTransform = (degrees: number) =>
      slideDrawingTransform(degrees, axisRatio, Boolean(shape.flipHorizontal), Boolean(shape.flipVertical));
    function paintRotation(degrees: number): void {
      node.style.transform = drawingTransform(degrees);
      resized();
    }
    let orientation = ancestorOrientation;
    if (rotation || shape.flipHorizontal || shape.flipVertical) {
      paintRotation(rotation);
      const matrix = new DOMMatrix(drawingTransform(rotation));
      orientation = ancestorOrientation?.multiply(matrix) ?? matrix;
    }
    const gradientOrientation = [effectiveFill, obj(shape.line)].some(paint => paint.kind === 'gradient' && paint.rotateWithShape === false)
      ? axisRatio === 1 ? orientation : (orientation ?? new DOMMatrix()).scale(axisRatio, 1) : undefined;
    const vector = !solidThumbnailRect && (shape.type === 'shape' || shape.type === 'connector')
      ? slideShapeGeometry(shape, effectiveFill, pointSize, resourceUrl, gradientOrientation, work?.track,
        axisRatio === 1 ? orientation : (orientation ?? new DOMMatrix()).scale(1, 1 / axisRatio)) : undefined;
    const lineShape = isSlideLineShape(shape);
    if (vector) {
      if (lineShape) {
        const view = vector.viewBox.baseVal;
        // Match the minimum display box without stretching a zero-width or zero-height native line.
        const visibleWidth = Math.max(view.width, parentWidth * .002), visibleHeight = Math.max(view.height, parentHeight * .002);
        if (visibleWidth !== view.width || visibleHeight !== view.height) {
          vector.setAttribute('viewBox', `0 0 ${visibleWidth} ${visibleHeight}`);
          node.style.transformOrigin = `${number(rect.width) / visibleWidth * 50}% ${number(rect.height) / visibleHeight * 50}%`;
        }
      }
      node.classList.add('office-slide-vector-shape');
      const unfilled = editable && effectiveFill.kind === 'none' && shape.textBox !== true && !shape.placeholder;
      if (unfilled) node.classList.add('office-slide-unfilled-shape');
      if (unfilled || lineShape || (preset !== 'rect' && effectiveFill.kind && effectiveFill.kind !== 'none')) {
        node.classList.add('office-slide-geometry-hit');
      }
      node.append(vector);
      mountPptxDrawingShapeEffects(node,vector,list(shape.effects),rect,pointSize);
      if (editable && editingSignal && (unfilled || lineShape)) mountSlideStrokeHitArea(vector, editingSignal);
    } else if (shape.type !== 'group') {
      const fill = solidThumbnailRect ? slidePaintCss(effectiveFill) : color(shape.fill) || color(effectiveFill.color);
      if (fill) node.style.background = fill;
      if (stroke && shape.type !== 'image') node.style.border = '1px solid ' + stroke;
    }
    const shadows = list(shape.type === 'table' ? shape.tableEffects : shape.effects).flatMap(effect => {
      const shade = color(effect);
      if (vector || shape.type === 'image' || !shade || effect.type !== 'outerShdw') return [];
      const radians = number(effect.direction) * Math.PI / 180;
      const distance = number(effect.distance);
      const unit = (value: number) => value * 12700 / parentWidth * 100 + 'cqw';
      const opacity = Math.max(0, Math.min(100, 100 - number(effect.transparency)));
      return [unit(distance * Math.cos(radians)) + ' ' + unit(distance * Math.sin(radians)) + ' ' + unit(Math.max(0, number(effect.radius)))
        + ' color-mix(in srgb, ' + shade + ' ' + opacity + '%, transparent)'];
    });
    if (shadows.length) node.style.boxShadow = shadows.join(', ');
    let threeDimensionalFront: HTMLElement | SVGSVGElement | undefined = vector;
    const picture = shape.type === 'image' ? slidePictureResources(shape) : undefined;
    const model = obj(shape.modelPreview);
    const resource = picture ? picture.resource || text(model.previewResourceId)
      : text(shape.resourceId ?? shape.imageResourceId ?? obj(shape.image).resourceId ?? obj(shape.image).src);
    if (picture && model.preview) {
      node.dataset.modelPreview = text(model.preview);
      const issues = isList(model.issues) ? model.issues : [];
      if (issues.length) {
        node.dataset.modelIssues = issues.join(' ');
        node.title = issues.map(issue => issue === 'missing-model'
          ? local(['缺少三维模型', '3D model unavailable'])
          : issue === 'missing-model-picture'
            ? local(['缺少替代图片，显示模型内的预览图', 'Fallback picture unavailable, showing the model raster'])
            : local(['缺少三维模型预览图', '3D model preview unavailable'])).join(' · ');
      }
    }
    if (shape.type === 'embedded-object') {
      const embedded = obj(shape.embeddedObject);
      const picture = obj(embedded.fallback);
      const sources = slidePictureResources(picture);
      const frame = element('div','slide-picture-frame office-slide-object-preview');
      const status = element('span','office-slide-object-status');
      const label = text(shape.description ?? embedded.name ?? shape.name);
      function unavailable(reason: 'missing' | 'decode-error', message: string): void {
        frame.dataset.objectPreviewStatus = reason;
        status.replaceChildren(icon('image-off'),element('span','',message));
        if (accessible) status.setAttribute('aria-label', [label,message].filter(Boolean).join(' · '));
      }
      const resources = [...new Set([sources.resource,sources.fallback].filter((value): value is string => Boolean(value)))];
      if (resources.length) {
        const image = element('img','preview-image');
        image.alt = accessible ? label : '';
        status.hidden = true;
        frame.dataset.objectPreviewStatus = 'loading';
        const paint = async () => {
          let decodeFailures = 0;
          for (const resource of resources) {
            try {
              const url = await (work?.load ?? pictureUrl)(resource);
              work?.signal.throwIfAborted();
              if (host.disposed) return;
              image.src = url;
              try { await image.decode() }
              catch (error) {
                if (error instanceof DOMException && error.name === 'EncodingError') decodeFailures++;
                throw error;
              }
              work?.signal.throwIfAborted();
              frame.dataset.objectPreviewStatus = 'ready';
              return;
            } catch { work?.signal.throwIfAborted() }
          }
          image.hidden = true;
          status.hidden = false;
          unavailable('decode-error', local(['无法显示后备图', 'Fallback image unavailable']));
          // Only an OLE preview read successfully but rejected by the image
          // decoder can settle the workbench on its visible error tile.
          // Missing bytes, cancelled jobs and export still fail the request.
          if (work && (!work.allowOleDecodeFailure || decodeFailures !== resources.length))
            throw new Error('PPTX object preview could not be decoded');
        };
        const pending = paint();
        if (work) work.track(pending);
        else void pending;
        frame.append(image);
      } else {
        unavailable('missing', local(['没有可用后备图', 'No fallback image']));
      }
      frame.append(status);
      node.append(frame);
    } else if (shape.type === 'ink' && shape.ink) {
      const artwork = renderSlideInk({ ...shape, width: number(rect.width) / 12700, height: number(rect.height) / 12700 }, local(['墨迹', 'Ink']));
      artwork.classList.add('office-slide-ink');
      artwork.style.inlineSize = '100%';
      artwork.style.blockSize = '100%';
      node.append(artwork);
    } else if (shape.type === 'audio' || shape.type === 'video') {
      const editor = editable && documentSurface && source === 'slide' && !host.master ? node : undefined;
      if (!media) throw new Error(local(['预览中无法加载音视频', 'No media provider for this preview']));
      node.append(media.render(shape, staticPreview, accessible, Boolean(actionInShow), obj(base.showProperties),
        work, mediaLifetime, editor, showAudio));
    } else if (resource) {
      const effects = shape.type === 'image' ? list(shape.pictureEffects) : [];
      const raster = slidePictureNeedsRaster(effects);
      const tile=shape.type==='image' && shape.fillMode==='tile' ? (url:string)=> {
        const crop=obj(shape.crop);
        return placedPictureUrl({mode:'tile',tile:shape.tile,...obj(shape.naturalSize),
          sourceBounds:{l:crop.left,t:crop.top,r:crop.right,b:crop.bottom}},
        {width:number(rect.width),height:number(rect.height)},url);
      } : undefined;
      const image = pictures.picture(resource, raster ? effects : undefined, picture?.fallback, tile);
      image.alt = accessible ? alternative(shape) || text(shape.name) : '';
      if (picture?.linked) image.title = picture.linked;
      const crop = obj(shape.crop);
      const ratio = (key: string) => number(crop[key]);
      const horizontal = 100 - ratio('left') - ratio('right');
      const vertical = 100 - ratio('top') - ratio('bottom');
      if (shape.type === 'image') {
        const frame = element('div', 'slide-picture-frame');
        frame.dataset.slidePictureSource = '';
        image.style.opacity = String(raster ? 1 : Math.max(0, Math.min(1, 1 - number(shape.transparency) / 100)));
        if (!tile && horizontal > 0 && vertical > 0) {
          image.style.width = 10_000 / horizontal + '%';
          image.style.height = 10_000 / vertical + '%';
          image.style.left = -100 * ratio('left') / horizontal + '%';
          image.style.top = -100 * ratio('top') / vertical + '%';
        }
        frame.append(image);
        const mask = preset && preset !== 'rect'
          ? slideShapeGeometry(shape, {kind:'none'}, pointSize, resourceUrl, gradientOrientation, work?.track) : undefined;
        if (mask) {
          const view=mask.viewBox.baseVal;
          const clip=window.document.createElementNS('http://www.w3.org/2000/svg','clipPath');
          clip.id='pptx-picture-mask-'+crypto.randomUUID();
          clip.setAttribute('clipPathUnits','objectBoundingBox');
          for (const path of mask.querySelectorAll<SVGPathElement>(':scope > path')) {
            const outline=window.document.createElementNS('http://www.w3.org/2000/svg','path');
            outline.setAttribute('d',path.getAttribute('d')??'');
            outline.setAttribute('transform','scale('+1/view.width+' '+1/view.height+')');
            clip.append(outline);
          }
          mask.querySelector('defs')?.append(clip);
          frame.style.clipPath='url(#'+clip.id+')';
          frame.append(mask);
        } else if (stroke) {
          const outline = element('span', 'slide-picture-outline');
          const line = obj(shape.line);
          const pointWidth = number(line.width) || 1;
          outline.style.borderWidth = `max(1px, ${pointWidth * 12700 / parentWidth * 100}cqw)`;
          const dash = text(line.dash).toLowerCase();
          outline.style.borderStyle = dash.includes('dot') && !dash.includes('dash') ? 'dotted' : dash.includes('dash') ? 'dashed' : 'solid';
          outline.style.borderColor = stroke;
          outline.style.opacity=String(1-number(line.transparency)/100);
          const inset=outline.style.borderWidth;
          if(line.join==='round')outline.style.borderRadius=inset;
          if(line.join==='bevel'){
            const far='calc(100% - '+inset+')';
            outline.style.clipPath='polygon('+inset+' 0,'+far+' 0,100% '+inset+',100% '+far+','+
              far+' 100%,'+inset+' 100%,0 '+far+',0 '+inset+')';
          }
          frame.append(outline);
        }
        mountPptxPictureShapeEffects(node,frame,image,list(shape.effects),rect,pointSize);
        threeDimensionalFront = frame;
      } else {
        node.append(image);
      }
    } else if (picture) {
      const missing = element('div', 'office-slide-thumbnail-media');
      const linked = !!shape.externalSource || ['vectorLink', 'link'].some(source =>
        obj(obj(shape.pictureSources)[source]).targetMode === 'External');
      const label = linked
        ? local(['链接图片', 'Linked picture']) : node.dataset.modelIssues ? node.title
          : local(['图片资源不可用', 'Picture resource unavailable']);
      node.dataset.slideResourceState = linked ? 'external' : 'missing';
      missing.append(icon('image-off'), element('span', '', label));
      if (linked && picture.linked) missing.title = picture.linked;
      if (accessible) {
        missing.setAttribute('role', 'img');
        missing.setAttribute('aria-label', [alternative(shape) || text(shape.name), label].filter(Boolean).join(' · '));
      }
      node.append(missing);
    }
    if (shape.appearance3d && threeDimensionalFront) mountPptxDrawing3d(node,threeDimensionalFront,shape,pointSize);
    return { childFill: directFill.kind ? effectiveFill : inheritedFill, geometry, preset, vector, lineShape, orientation, paintRotation };
  };
  const textPage: SlideTextPage = omitUndefined({
    base, item, slides, local, documentSurface, resourceUrl, slideRun, editingSignal,
    lifetime: host.lifetime, measure: host.measure, slideTypography: host.slideTypography,
  });
  return {
    groupLabel, unavailableSlideLink, markUnavailableSlideLink, draw,
    paintTable: paintSlideTable.bind(undefined, textPage),
    paintText: paintSlideText.bind(undefined, textPage),
  };
}
