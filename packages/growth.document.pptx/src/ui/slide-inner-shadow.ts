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
import { numeric, solidColor, type Fields } from '@mokrew/contracts/field-values';

const namespace='http://www.w3.org/2000/svg';
function primitive(tag:string,attrs:Record<string,string|number>) {
  const node=document.createElementNS(namespace,tag);
  for (const [key,value] of Object.entries(attrs)) node.setAttribute(key,String(value));
  return node;
}

// Subtract a displaced, blurred alpha mask from the original. The remaining
// strip is bounded by the painted shape or glyph, including interior holes.
export function drawingInnerShadow(defs:SVGElement, shadow:Fields, extent?:{width:number;height:number}) {
  const distance=numeric(shadow.distance);
  const angle=numeric(shadow.direction)*Math.PI/180;
  const radius=numeric(shadow.radius)*.5;
  const width=extent?.width||1,height=extent?.height||1;
  const filter=primitive('filter',{id:'slide-inner-shadow-'+crypto.randomUUID(),x:'-50%',y:'-50%',width:'200%',height:'200%',
    primitiveUnits:extent?'objectBoundingBox':'userSpaceOnUse','color-interpolation-filters':'sRGB'});
  filter.append(
    primitive('feGaussianBlur',{in:'SourceAlpha',stdDeviation:(radius/width)+' '+(radius/height)}),
    primitive('feOffset',{dx:distance*Math.cos(angle)/width,dy:distance*Math.sin(angle)/height,result:'offset'}),
    primitive('feComposite',{in:'SourceAlpha',in2:'offset',operator:'out',result:'edge'}),
    primitive('feFlood',{'flood-color':solidColor(shadow.color)||'#000000','flood-opacity':1-numeric(shadow.transparency)/100}),
    primitive('feComposite',{in2:'edge',operator:'in'}),
    primitive('feComposite',{in2:'SourceGraphic',operator:'over'}),
  );
  defs.append(filter);
  return 'url(#'+filter.id+')';
}

let measure: CanvasRenderingContext2D | null | undefined;
export function glyphInnerShadow(node:HTMLElement, style:Fields, effect:Fields) {
  const svg=primitive('svg',{width:0,height:0,'aria-hidden':'true',style:'position:absolute;pointer-events:none'});
  const defs=primitive('defs',{});
  svg.append(defs);
  measure ??= document.createElement('canvas').getContext('2d');
  const size=numeric(style.fontSize ?? style.fontSizePt)||18;
  const family=style.resolvedFontFamily || style.fontFamily || 'sans-serif';
  if (measure) measure.font=(style.italic?'italic ':'')+(style.bold?'bold ':'')+size+'px "'+family+'"';
  const width=measure?.measureText(node.textContent || String(style.text || 'A')).width || size;
  const filter=drawingInnerShadow(defs,effect,{width,height:size*1.2});
  node.append(svg);
  return filter;
}
