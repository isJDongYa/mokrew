import { numeric, object, stringValue } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/workbench/ui/values';

import { rasterizeOfficeSvg } from './office-svg-file.js';

export function slidePictureResources(shape: Fields) {
  const sources = object(shape.pictureSources);
  const vector = stringValue(object(sources.vector).resourceId);
  const embedded = stringValue(shape.resourceId);
  return {
    resource: vector || embedded,
    fallback: vector && embedded && vector !== embedded ? embedded : undefined,
    linked: stringValue(object(sources.vectorLink ?? sources.link).target),
  };
}

export async function slideSvgFile(base64: string): Promise<{ mimeType: string; dataBase64: string; svgBase64: string }> {
  const raster = await rasterizeOfficeSvg(base64);
  return { mimeType: 'image/png', dataBase64: raster.pngBase64, svgBase64: base64 };
}

const exportStyles = [
  'display', 'box-sizing', 'position', 'left', 'top', 'right', 'bottom', 'width', 'height',
  'min-width', 'min-height', 'max-width', 'max-height', 'transform', 'transform-origin', 'translate', 'rotate', 'scale',
  'overflow-x', 'overflow-y', 'clip-path', 'object-fit', 'object-position',
  'background-color', 'background-image', 'background-size', 'background-position', 'background-repeat',
  'border', 'border-top', 'border-right', 'border-bottom', 'border-left', 'border-radius', 'border-collapse', 'border-spacing',
  'box-shadow', 'filter', 'mask-image', 'color', 'opacity', 'visibility', 'padding', 'margin', 'gap', 'row-gap', 'column-gap',
  'align-items', 'justify-content', 'flex-direction', 'flex-grow', 'flex-shrink',
  'font-family', 'font-size', 'font-style', 'font-weight', 'font-variant', 'line-height', 'letter-spacing',
  'direction', 'writing-mode', 'text-align', 'text-indent', 'text-decoration', 'text-transform', 'text-shadow',
  'vertical-align', 'white-space', 'overflow-wrap', 'word-break',
  'stroke', 'stroke-width', 'stroke-linecap', 'stroke-linejoin', 'fill', 'fill-rule', 'vector-effect',
] as const;

// Sample the rendered video in the same task as its animation styles. A DOM
// clone alone loses the decoded frame and can restart a media request.
function videoFrame(video: HTMLVideoElement): HTMLImageElement {
  const canvas = document.createElement('canvas');
  canvas.width = video.videoWidth;
  canvas.height = video.videoHeight;
  const context = canvas.getContext('2d');
  if (!context || !canvas.width || !canvas.height || video.seeking || video.readyState < 2) {
    throw new Error('Video frame is not ready');
  }
  context.drawImage(video, 0, 0);
  const frame = document.createElement('img');
  frame.src = canvas.toDataURL('image/png');
  return frame;
}

function exportClone(node: Element, ancestors = false, playback = false): Element {
  const computed = getComputedStyle(node);
  const clone = playback && node instanceof HTMLVideoElement ? videoFrame(node)
    : node instanceof HTMLCanvasElement ? document.createElement('img') : node.cloneNode(false) as Element;
  if (node instanceof HTMLCanvasElement) clone.setAttribute('src', node.toDataURL('image/png'));
  else if (node instanceof HTMLImageElement) {
    const source = node.currentSrc || node.getAttribute('src') || '';
    if (source.startsWith('data:image/')) clone.setAttribute('src', source);
    else clone.removeAttribute('src');
  } else if (node instanceof HTMLVideoElement && !playback) {
    clone.removeAttribute('src');
  }
  const style = (clone as HTMLElement | SVGElement).style;
  style.cssText = '';
  for (const name of exportStyles) {
    const value = computed.getPropertyValue(name);
    if (value) style.setProperty(name, value);
  }
  if (node instanceof HTMLElement && node.dataset.pictureSoftEdge) style.filter = node.style.filter;
  if (ancestors) {
    style.background = 'none';
    style.boxShadow = 'none';
    style.filter = 'none';
    style.borderColor = 'transparent';
    return clone;
  }
  if (playback && node instanceof HTMLVideoElement) return clone;
  for (const child of Array.from(node.childNodes)) {
    if (!(child instanceof Element)) clone.append(child.cloneNode());
    else if (playback && child.matches('audio, track')) continue;
    else if (!child.matches('button, textarea, .office-slide-resize-handles, .slide-text-selection')) clone.append(exportClone(child, false, playback));
  }
  return clone;
}

export async function exportSlideObjectImage(node: HTMLElement, surface: HTMLElement, pageScale?: number, playback = false): Promise<Blob> {
  const fullSlide = node === surface;
  const origin = surface.getBoundingClientRect();
  const bounds = node.getBoundingClientRect();
  const width = surface.offsetWidth;
  const height = surface.offsetHeight;
  if (!width || !height) throw new Error('Slide canvas is not visible');
  const scaleX = origin.width / width, scaleY = origin.height / height;
  const left = (bounds.left - origin.left) / scaleX;
  const top = (bounds.top - origin.top) / scaleY;
  let sizeX = Math.max(1, bounds.width / scaleX);
  let sizeY = Math.max(1, bounds.height / scaleY);
  // A mounted slide has decoded its resources. Yielding before capturing a
  // live surface would mix two points in the timeline if a slide changes.
  if (!playback) await Promise.all(Array.from(node.querySelectorAll('img')).map(image => image.decode().catch(() => {})));
  let tree = exportClone(node, false, playback);
  for (let parent = fullSlide ? null : node.parentElement; parent && parent !== surface; parent = parent.parentElement) {
    const branch = exportClone(parent, true);
    branch.append(tree);
    tree = branch;
  }
  if (fullSlide) (tree as HTMLElement).style.cssText += ';margin:0;box-shadow:none;';
  const content = document.createElement('div');
  content.style.cssText = `position:relative;width:${width}px;height:${height}px;margin:0;`;
  content.append(tree);
  const overhang = (values: string) => Array.from(values.matchAll(/(-?[\d.]+)px/gu), value => Math.abs(numeric(Number(value[1]))))
    .reduce((sum, value) => sum + value, 0);
  let padding = fullSlide ? 0 : Math.ceil(overhang(getComputedStyle(node).boxShadow));
  for (const effect of fullSlide ? [] : node.querySelectorAll<HTMLElement>('[data-picture-shadow], [data-picture-glow], [data-picture-reflection]')) {
    const extent = effect.getBoundingClientRect();
    const overflow = Math.max(0,(bounds.left-extent.left)/scaleX,(extent.right-bounds.right)/scaleX,
      (bounds.top-extent.top)/scaleY,(extent.bottom-bounds.bottom)/scaleY);
    padding = Math.max(padding,Math.ceil(overflow+overhang(getComputedStyle(effect).filter)*3));
  }
  sizeX += padding * 2;
  sizeY += padding * 2;
  const density = fullSlide && pageScale !== undefined ? pageScale
    : Math.min(fullSlide ? 1 : 2, 4096 / Math.max(sizeX, sizeY), Math.sqrt(8_000_000 / (sizeX * sizeY)));
  if (!Number.isFinite(density) || density <= 0 || density * Math.max(sizeX, sizeY) > 8192
    || sizeX * sizeY * density * density > (fullSlide ? 36_000_000 : 24_000_000)) throw new RangeError('Reduce the slide output scale');
  const pixelsX = Math.max(1, Math.round(sizeX * density));
  const pixelsY = Math.max(1, Math.round(sizeY * density));
  const xml = new XMLSerializer().serializeToString(content);
  const source = `<svg xmlns="http://www.w3.org/2000/svg" width="${pixelsX}" height="${pixelsY}" viewBox="${left - padding} ${top - padding} ${sizeX} ${sizeY}"><foreignObject width="${width}" height="${height}">${xml}</foreignObject></svg>`;
  const image = new Image();
  image.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(source);
  await image.decode();
  const canvas = document.createElement('canvas');
  canvas.width = pixelsX;
  canvas.height = pixelsY;
  const context = canvas.getContext('2d');
  if (!context) throw new Error('Image export canvas is unavailable');
  context.drawImage(image, 0, 0);
  return new Promise((resolve, reject) => canvas.toBlob(blob => blob ? resolve(blob) : reject(new Error('PNG export failed')), 'image/png'));
}
