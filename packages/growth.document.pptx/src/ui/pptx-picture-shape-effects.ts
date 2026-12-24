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
import { drawingInnerShadow } from './slide-inner-shadow.js';
import { numeric, solidColor } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';

const SVG = 'http://www.w3.org/2000/svg';
let softEdgeNumber = 0;
let blurNumber = 0;

function svgElement(name: string, attrs: Record<string,string>) {
  const node = document.createElementNS(SVG,name);
  for (const [key,value] of Object.entries(attrs)) node.setAttribute(key,value);
  return node;
}

function softEdge(host: HTMLElement, pointRadius: number, rect: Fields): string | undefined {
  const radius = pointRadius * 12700;
  const width = numeric(rect.width), height = numeric(rect.height);
  if (radius <= 0 || width <= 0 || height <= 0) return;
  const rx = Math.min(.48,radius/width), ry = Math.min(.48,radius/height);
  const id = 'pptx-soft-edge-' + ++softEdgeNumber;
  const definition = svgElement('svg',{ width:'0',height:'0','aria-hidden':'true',style:'position:absolute;pointer-events:none' });
  const defs = svgElement('defs',{});
  const filter = svgElement('filter',{ id,x:'0',y:'0',width:'1',height:'1',primitiveUnits:'objectBoundingBox' });
  filter.append(
    svgElement('feMorphology',{ in:'SourceAlpha',operator:'erode',radius:`${rx*.5} ${ry*.5}` }),
    svgElement('feGaussianBlur',{ stdDeviation:`${rx*.30} ${ry*.30}`,result:'picture-edge' }),
    svgElement('feComposite',{ in:'SourceGraphic',in2:'picture-edge',operator:'in' }),
  );
  defs.append(filter);
  definition.append(defs);
  host.append(definition);
  return 'url(#' + id + ')';
}

function drawingBlur(host: HTMLElement, blur: Fields, rect: Fields): string | undefined {
  const radius = numeric(blur.radius) * 12700;
  const width = numeric(rect.width), height = numeric(rect.height);
  if (radius <= 0 || width <= 0 || height <= 0) return;
  const sigmaX = radius / width / 2, sigmaY = radius / height / 2;
  const marginX = blur.grow === false ? 0 : 2 * sigmaX;
  const marginY = blur.grow === false ? 0 : 2 * sigmaY;
  const id = 'pptx-shape-blur-' + ++blurNumber;
  const definition = svgElement('svg',{ width:'0',height:'0','aria-hidden':'true',style:'position:absolute;pointer-events:none' });
  const filter = svgElement('filter',{ id,filterUnits:'objectBoundingBox',primitiveUnits:'objectBoundingBox',
    x:String(-marginX),y:String(-marginY),width:String(1 + 2 * marginX),height:String(1 + 2 * marginY) });
  filter.append(svgElement('feGaussianBlur',{ in:'SourceGraphic',stdDeviation:`${sigmaX} ${sigmaY}` }));
  const defs = svgElement('defs',{});
  defs.append(filter);
  definition.append(defs);
  host.append(definition);
  return 'url(#' + id + ')';
}

const alpha = (value: number) => Math.min(100,Math.max(0,value));
const effectInk = (value: Fields) => {
  const ink = solidColor(value.color);
  return ink ? 'color-mix(in srgb, ' + ink + ' ' + alpha(100-numeric(value.transparency)) + '%, transparent)' : '';
};

function addReflection(
  host: HTMLElement, original: HTMLImageElement | SVGSVGElement, reflection: Fields, length: (value: number) => string,
): void {
  const opacity = alpha(numeric(reflection.startOpacity));
  const tail = alpha(numeric(reflection.endOpacity));
  if (!opacity && !tail) return;
  const extent = alpha(numeric(reflection.endPosition));
  const start = Math.min(extent,alpha(numeric(reflection.startPosition)));
  const reverse = typeof reflection.scaleY === 'number' ? reflection.scaleY/100 : -1;
  const horizontal = typeof reflection.scaleX === 'number' ? reflection.scaleX/100 : 1;
  const gap = length(Math.max(0,numeric(reflection.distance)));
  const fade = (numeric(reflection.fadeDirection) || 90) + 90;
  const rgba = (strength: number) => `rgb(0 0 0 / ${strength}%)`;
  const wrap = document.createElement('div');
  const picture = original instanceof HTMLImageElement;
  wrap.dataset[picture ? 'pictureReflection' : 'shapeReflection'] = 'true';
  wrap.setAttribute('aria-hidden','true');
  Object.assign(wrap.style,{ position:'absolute',left:'0',width:'100%',height:Math.abs(reverse)*100 + '%',
    top:`calc(100% + ${gap})`,pointerEvents:'none',
    maskImage:`linear-gradient(${fade}deg, ${rgba(opacity)} ${start}%, ${rgba(tail)} ${extent}%, ${rgba(tail)} 100%)`,
  });
  const mirror = document.createElement('div');
  if (picture) mirror.className = 'slide-picture-frame';
  else Object.assign(mirror.style, { position:'absolute', inset:'0' });
  mirror.style.transform = `scale(${horizontal}, ${reverse < 0 ? -1 : 1})`;
  if (numeric(reflection.radius) > 0) mirror.style.filter = 'blur(' + length(numeric(reflection.radius)/2) + ')';
  if (picture) {
    const copy = original.ownerDocument.importNode(original, false);
    copy.alt = '';
    copy.removeAttribute('title');
    const source = () => {
      if (original.currentSrc || original.getAttribute('src')) copy.src = original.currentSrc || original.src;
    };
    original.addEventListener('load',source);
    source();
    mirror.append(copy);
  } else {
    const copy = original.ownerDocument.importNode(original, true);
    copy.querySelector('defs')?.remove();
    copy.removeAttribute('style');
    for (const path of copy.querySelectorAll('path')) path.style.pointerEvents = 'none';
    mirror.append(copy);
  }
  wrap.append(mirror);
  host.append(wrap);
}

export function mountPptxPictureShapeEffects(
  host: HTMLElement, frame: HTMLElement, image: HTMLImageElement, effects: Fields[],
  rect: Fields, length: (value: number) => string,
): void {
  const find = (type: string) => effects.find(effect => effect.type === type);
  const glow = find('glow');
  const shadow = find('outerShdw');
  const soft = find('softEdge');
  const reflection = find('reflection');
  if (!glow && !shadow && !soft && !reflection) { host.append(frame); return; }
  host.style.overflow = 'visible';
  const composed = document.createElement('div');
  Object.assign(composed.style,{ position:'absolute',inset:'0',borderRadius:'inherit' });
  const filters = shadowAndGlow(composed,shadow,glow,length,'picture');
  if (filters.length) composed.style.filter = filters.join(' ');
  const feather = soft && softEdge(composed,numeric(soft.radius),rect);
  if (feather) {
    frame.style.filter = feather;
    frame.dataset.pictureSoftEdge = 'true';
  }
  composed.append(frame);
  if (reflection) addReflection(host,image,reflection,length);
  host.append(composed);
}

function shadowAndGlow(
  object: HTMLElement | SVGSVGElement, shadow: Fields | undefined, glow: Fields | undefined,
  length: (value: number) => string, owner: 'picture' | 'shape',
): string[] {
  const filters: string[] = [];
  const glowColor = glow && effectInk(glow);
  if (glow && glowColor && numeric(glow.radius) > 0) {
    filters.push(`drop-shadow(0 0 ${length(numeric(glow.radius)/2)} ${glowColor})`);
    object.dataset[owner + 'Glow'] = 'true';
  }
  const shadowColor = shadow && effectInk(shadow);
  if (shadow && shadowColor) {
    const radians = numeric(shadow.direction)*Math.PI/180;
    const distance = numeric(shadow.distance);
    const [x, y] = [Math.cos(radians)*distance,Math.sin(radians)*distance].map(length);
    const blur = length(Math.max(0,numeric(shadow.radius))/(owner === 'picture' ? 2 : 1));
    filters.push(`drop-shadow(${x} ${y} ${blur} ${shadowColor})`);
    object.dataset[owner + 'Shadow'] = 'true';
  }
  return filters;
}

export function mountPptxDrawingShapeEffects(
  host: HTMLElement, vector: SVGSVGElement, effects: Fields[], rect: Fields,
  length: (value: number) => string,
): void {
  const find = (type: string) => effects.find(effect => effect.type === type);
  const soft = find('softEdge');
  const feather = soft && softEdge(host,numeric(soft.radius),rect);
  if (feather) vector.dataset.shapeSoftEdge = 'true';
  const blur = find('blur');
  const blurred = blur && drawingBlur(host,blur,rect);
  if (blurred) vector.dataset.shapeBlur = 'true';
  const filters = shadowAndGlow(vector,find('outerShdw'),find('glow'),length,'shape');
  const inner = find('innerShdw'), defs=vector.querySelector('defs');
  if (inner && defs) {
    filters.unshift(drawingInnerShadow(defs,inner,{width:numeric(rect.width)/12700,height:numeric(rect.height)/12700}));
    vector.dataset.shapeInnerShadow='true';
  }
  if (feather) filters.unshift(feather);
  if (blurred) filters.unshift(blurred);
  if (filters.length) vector.style.filter = filters.join(' ');
  const reflection = find('reflection');
  if (reflection) addReflection(host,vector,reflection,length);
}
