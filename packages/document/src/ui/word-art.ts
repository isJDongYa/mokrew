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
import { drawingTextWarpPaths } from '../drawing/shape-geometry-core.js';
import { glyphDefaults } from '../drawing/glyph-defaults.js';
import { itemAt, object, numeric, records, stringValue, type Fields } from '@mokrew/contracts/field-values';

function wordArtPath(preset: string, width: number, height: number): string | undefined {
  const left = width * 0.045, right = width - left, middle = width / 2;
  switch (preset) {
    case 'textArchUp': return 'M ' + left + ' ' + height * 0.79 + ' Q ' + middle + ' ' + height * -0.04 + ' ' + right + ' ' + height * 0.79;
    case 'textArchDown': return 'M ' + left + ' ' + height * 0.43 + ' Q ' + middle + ' ' + height * 1.18 + ' ' + right + ' ' + height * 0.43;
    case 'textWave1': return 'M ' + left + ' ' + height * 0.65 + ' C ' + width * 0.29 + ' ' + height * 0.04
      + ' ' + width * 0.70 + ' ' + height * 1.10 + ' ' + right + ' ' + height * 0.57;
    default: return drawingTextWarpPaths(preset,[],width,height)[0];
  }
}

export function renderWordArt(box: Fields, width: number, height: number): SVGSVGElement | undefined {
  const preset = stringValue(box.wordArtPreset);
  const pathData = wordArtPath(preset, width, height);
  const paragraphs = records(box.paragraphs);
  const runs = records(paragraphs[0]?.runs);
  if (!pathData || paragraphs.length !== 1 || runs.length !== 1) return;
  const run = itemAt(runs, 0);
  const value = stringValue(run.text);
  if (!value) return;
  const ns = 'http://www.w3.org/2000/svg';
  const svg = document.createElementNS(ns, 'svg');
  svg.classList.add('word-art-viewport');
  svg.setAttribute('viewBox', '0 0 ' + width + ' ' + height);
  svg.setAttribute('role', 'img');
  svg.setAttribute('aria-label', value);
  Object.assign(svg.style, { inlineSize: '100%', blockSize: '100%', display: 'block', overflow: 'visible', pointerEvents: 'none' });
  const path = document.createElementNS(ns, 'path');
  path.id = 'word-art-' + crypto.randomUUID();
  path.setAttribute('d', pathData);
  path.setAttribute('fill', 'none');
  path.setAttribute('aria-hidden', 'true');
  const words = document.createElementNS(ns, 'text');
  const source = document.createElementNS(ns, 'textPath');
  source.setAttribute('href', '#' + path.id);
  source.setAttribute('startOffset', '50%');
  source.textContent = value;
  const family = stringValue(run.fontFamily) || 'Arial';
  const size = Math.min(height * 0.33, numeric(run.fontSize) || 28);
  words.setAttribute('font-family', family);
  words.setAttribute('font-size', String(size));
  words.setAttribute('fill', run.glyphFill==='none'?'none':stringValue(run.glyphFill)||stringValue(run.color) || '#125a7c');
  words.setAttribute('font-weight', run.bold ? '700' : '400');
  words.setAttribute('font-style', run.italic ? 'italic' : 'normal');
  words.setAttribute('text-anchor', 'middle');
  const outline = object(run.glyphOutline);
  const shadow=object(run.shadowProperties ?? (run.glyphShadow ? glyphDefaults.glyphShadow:{}));
  if (outline.color && numeric(outline.width) > 0) {
    words.setAttribute('stroke', stringValue(outline.color));
    words.setAttribute('stroke-width', String(numeric(outline.width)));
    words.setAttribute('stroke-linejoin', 'round');
  }
  if (shadow.color) {
    const radians = numeric(shadow.direction) * Math.PI / 180;
    const distance = numeric(shadow.distance);
    const alpha = Math.round(255 * Math.min(1, Math.max(0, numeric(shadow.alpha))));
    const color = stringValue(shadow.color) + alpha.toString(16).padStart(2, '0');
    words.style.filter = 'drop-shadow(' + distance * Math.cos(radians) + 'px ' + distance * Math.sin(radians) +
      'px ' + numeric(shadow.blur) / 2 + 'px ' + color + ')';
  }
  if(run.glyphGlow) {
    const glow=object(run.glyphGlow===true?glyphDefaults.glyphGlow:run.glyphGlow);
    const color=stringValue(glow.color)+Math.round(255*numeric(glow.alpha)).toString(16).padStart(2,'0');
    words.style.filter+=' drop-shadow(0 0 '+numeric(glow.radius)/2+'px '+color+')';
  }
  const measure = document.createElement('canvas').getContext('2d');
  if (measure) {
    measure.font = (run.italic ? 'italic ' : '') + (run.bold ? 'bold ' : '') + size + 'px ' + JSON.stringify(family);
    if (measure.measureText(value).width > width * 0.82) {
      source.setAttribute('textLength', String(width * 0.82));
      source.setAttribute('lengthAdjust', 'spacingAndGlyphs');
    }
  }
  words.append(source);
  svg.append(path, words);
  if(run.glyphReflection)reflectWordArt(svg,words,width,height,path.id);
  return svg;
}

// Reference the painted text once. Mirroring the entire SVG would put
// the reflection outside the document's fixed-size text-box viewport.
function reflectWordArt(svg:SVGSVGElement,words:SVGTextElement,width:number,height:number,uid:string) {
  const ns='http://www.w3.org/2000/svg';
  words.id=uid+'-text';
  const defs=document.createElementNS(ns,'defs');
  const fade=document.createElementNS(ns,'linearGradient');
  fade.id=uid+'-fade';
  fade.setAttribute('x1','0');fade.setAttribute('x2','0');fade.setAttribute('y1','0');fade.setAttribute('y2','1');
  for(const [offset,alpha] of [['0.25','0'],['1','0.5']] as const){
    const stop=document.createElementNS(ns,'stop');
    stop.setAttribute('offset',offset);stop.setAttribute('stop-color','white');stop.setAttribute('stop-opacity',alpha);
    fade.append(stop);
  }
  const mask=document.createElementNS(ns,'mask');
  mask.id=uid+'-mask';mask.setAttribute('maskContentUnits','objectBoundingBox');
  const rect=document.createElementNS(ns,'rect');
  rect.setAttribute('width','1');rect.setAttribute('height','1');rect.setAttribute('fill','url(#'+fade.id+')');
  mask.append(rect);defs.append(fade,mask);
  const mirror=document.createElementNS(ns,'use');
  mirror.setAttribute('aria-hidden','true');mirror.setAttribute('href','#'+words.id);
  mirror.setAttribute('mask','url(#'+mask.id+')');
  svg.append(defs,mirror);
  const place=(top:number,h:number)=>{
    mirror.setAttribute('transform','translate(0 '+(2*(top+h)+1)+') scale(1 -1)');
    const span=Math.max(height,h*1.85+2);
    svg.setAttribute('viewBox',[0,top+h*.9-span/2,width,span].join(' '));
  };
  place(height*.26,height*.34);
  requestAnimationFrame(()=>{
    if(!svg.isConnected)return;
    const box=words.getBBox();
    if(box.height>0)place(box.y,box.height);
  });
}
