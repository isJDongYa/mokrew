import { element } from './dom.js';
import { numeric, stringValue } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';

function paint(color: unknown, opacity: unknown, fallback: string): string {
  const value=stringValue(color);
  const shade=CSS.supports('color',value) ? value : fallback;
  return typeof opacity==='number' && Number.isFinite(opacity)
    ? 'color-mix(in srgb,' + shade + ' ' + Math.min(100,Math.max(0,opacity*100)) + '%, transparent)' : shade;
}

export function renderWordVmlShape(drawing: Fields, label: string): HTMLElement {
  const frame=element('span','word-vml-shape');
  frame.dataset.wordVmlShape=stringValue(drawing.drawingId ?? drawing.id);
  frame.setAttribute('role','img');
  frame.setAttribute('aria-label',stringValue(drawing.name)||label);
  const width=Math.max(1,numeric(drawing.width)||72);
  const height=Math.max(1,numeric(drawing.height)||36);
  const angle=numeric(drawing.rotation);
  Object.assign(frame.style,{
    display:'inline-block', boxSizing:'border-box', verticalAlign:'baseline',
    width:width+'pt', height:height+'pt',
    borderRadius:drawing.geometry==='oval' ? '50%' : drawing.geometry==='roundrect' ? '12%' : '0',
    backgroundColor:drawing.filled===false ? 'transparent' : paint(drawing.fillColor,drawing.fillOpacity,'#ffffff'),
    border:drawing.stroked===false ? '0' : (numeric(drawing.strokeWidth)||0.75)+'pt solid '+paint(drawing.strokeColor,drawing.strokeOpacity,'#000000'),
    transform:'rotate('+angle+'deg) scale('+(drawing.flipHorizontal ? -1 : 1)+','+(drawing.flipVertical ? -1 : 1)+')',
  });
  return frame;
}
