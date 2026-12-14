import { resolveDrawingShapeGeometry } from '@mokrew/document/drawing/shape-geometry-core';
import { freePaths } from '@mokrew/document/drawing/worksheet-shapes';
import { records, stringValue } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';

export function shapePreview(preset:string,width:number,height:number,style:Fields={}) {
  const ns='http://www.w3.org/2000/svg';
  const svg=document.createElementNS(ns,'svg');
  svg.setAttribute('viewBox','0 0 '+width+' '+height);
  svg.setAttribute('preserveAspectRatio','none');
  svg.setAttribute('aria-hidden','true');
  svg.classList.add('sheet-preset-preview');
  const free=Object.hasOwn(freePaths,preset)?freePaths[preset]:undefined;
  const connector=/Connector|^line|^curve$|^scribble$/u.test(preset);
  const box=preset==='textBox'||preset==='verticalTextBox';
  const custom=records(style.paths);
  const source=resolveDrawingShapeGeometry({kind:'preset',preset:preset==='upArrow'?'downArrow':box?'rect':preset,adjustments:[]},width,height);
  const paths:Fields[]=custom.length ? custom : free ?
    [{d:free.map((p,i)=>(i===0?'M':preset==='curve'?i===1?'C':' ':'L')+(p.x*width/100)+' '+(p.y*height/100)).join(' ')+(preset==='freeform'?'Z':''),stroke:true}] :
    'paths' in source?source.paths:[];
  const stroke=String(style.stroke??'#376892');
  const markerId='shape-end-'+crypto.randomUUID();
  if (style.marker==='arrow'||style.marker==='double') {
    const defs=document.createElementNS(ns,'defs'),marker=document.createElementNS(ns,'marker');
    marker.id=markerId;
    for (const [key,v] of Object.entries({markerWidth:'6',markerHeight:'6',refX:'5',refY:'3',orient:'auto-start-reverse'})) marker.setAttribute(key,v);
    const tip=document.createElementNS(ns,'path');
    tip.setAttribute('d','M0 0 L6 3 L0 6 Z');
    tip.setAttribute('fill',stroke);
    marker.append(tip);defs.append(marker);svg.append(defs);
  }
  for (const item of paths) {
    const path=document.createElementNS(ns,'path');
    path.setAttribute('d',stringValue(item.d));
    if (custom.length) path.setAttribute('transform','scale('+width/100+' '+height/100+')');
    if (preset==='upArrow') path.setAttribute('transform','translate(0 '+height+') scale(1 -1)');
    const fill=item.fill==='none'||connector?'none':item.fill==='darken'?'#0003':item.fill==='darkenLess'?'#0002':
      item.fill==='lighten'?'#fff6':item.fill==='lightenLess'?'#fff4':String(style.fill??'#bedcf0');
    path.setAttribute('fill',fill);
    path.setAttribute('fill-opacity',String(Number(style.opacity??100000)/100000));
    path.setAttribute('stroke',item.stroke===false?'none':stroke);
    path.setAttribute('stroke-width',String(style.lineWidth??1.2));
    path.setAttribute('stroke-linejoin','round');
    path.setAttribute('vector-effect','non-scaling-stroke');
    if (style.dash && style.dash!=='solid') path.setAttribute('stroke-dasharray',style.dash==='dot'?'1 3':'6 4');
    if (style.marker==='arrow'||style.marker==='double') path.setAttribute('marker-end','url(#'+markerId+')');
    if (style.marker==='double') path.setAttribute('marker-start','url(#'+markerId+')');
    svg.append(path);
  }
  if (box) {
    const t=document.createElementNS(ns,'text');
    t.setAttribute('x',String(width/2));t.setAttribute('y',String(height*.67));t.setAttribute('text-anchor','middle');
    t.setAttribute('font-size',String(height*.54));t.setAttribute('fill',stroke);t.textContent=preset==='textBox'?'Ab':'文';svg.append(t);
  }
  return svg;
}
