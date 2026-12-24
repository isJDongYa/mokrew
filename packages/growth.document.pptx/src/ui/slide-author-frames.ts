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
import { optionalField, itemAt, isList } from '@mokrew/contracts/field-values';
type Line = { start:number; end:number; paragraph:number; x:number; y:number; width:number };
export type SlideFrame = {scale:number;displayScale?:number;clipped:boolean;exhausted:boolean;lines:Line[]};

function isLine(line: unknown): line is Line {
  return !!line && typeof line === 'object'
    && 'start' in line && typeof line.start === 'number' && 'end' in line && typeof line.end === 'number'
    && 'paragraph' in line && typeof line.paragraph === 'number' && 'x' in line && typeof line.x === 'number'
    && 'y' in line && typeof line.y === 'number' && 'width' in line && typeof line.width === 'number';
}

export function readSlideFrame(value: unknown): SlideFrame | undefined {
  if (!value || typeof value !== 'object' || !('lines' in value) || !isList(value.lines) || !value.lines.every(isLine)
    || !('scale' in value) || typeof value.scale !== 'number' || !('clipped' in value) || typeof value.clipped !== 'boolean'
    || !('exhausted' in value) || typeof value.exhausted !== 'boolean') return;
  const displayScale = 'displayScale' in value && typeof value.displayScale === 'number' ? value.displayScale : undefined;
  return { scale: value.scale, ...optionalField('displayScale', displayScale), clipped: value.clipped, exhausted: value.exhausted, lines: value.lines };
}

// Keep the logical runs for editing and lookup. Visual line fragments are
// not paragraph breaks and add no characters to the selection or clipboard.
export function slideFramePainter(box:HTMLElement, shape:HTMLElement, frame:SlideFrame, source:string) {
  const width=shape.style.width, height=shape.style.height;
  let current: {part:HTMLElement; line:Line}[]=[];
  let original: {parent:HTMLElement; runs:HTMLElement[]; parts:HTMLElement[]}[]=[];
  const clear=()=>{
    for (const {parent,runs,parts} of original)
      if (parent.parentNode===box && parts.every(n=>n.parentElement===parent)) parent.replaceChildren(...runs);
    current=[];original=[];
    delete box.dataset.slideTextOwner;
  };
  const build=()=>{
    const paragraphs=[...box.querySelectorAll<HTMLElement>(':scope > .slide-text-paragraph')];
    if (paragraphs.map(p=>p.textContent).join('\n')!==source || box.querySelector('[data-slide-font-missing]')) return false;
    let offset=0;
    const jobs:{parent:HTMLElement; runs:HTMLElement[]; lines:Line[]}[]=[];
    for(const [i,parent] of paragraphs.entries()){
      const lines=frame.lines.filter(l=>l.paragraph===i);
      const runs=[...parent.children];
      if (!runs.length || parent.childNodes.length!==runs.length ||
          !runs.every((run): run is HTMLSpanElement=>run instanceof HTMLSpanElement && !run.childElementCount && !!run.textContent) ||
          lines[0]?.start!==offset || lines.at(-1)?.end!==offset+parent.textContent.length ||
          lines.some((l,i)=>l.end<=l.start || i>0 && l.start!==itemAt(lines, i-1).end)) return false;
      jobs.push({parent,runs,lines});
      offset+=parent.textContent.length+1;
    }
    if (!jobs.length) return false;
    for (const {parent,runs,lines} of jobs) {
      const parts:HTMLElement[]=[];
      original.push({parent,runs,parts});
      let index=0,offset=itemAt(lines, 0).start;
      for (const line of lines) {
        const pieces:HTMLElement[]=[];
        for (let pos=line.start;pos<line.end;) {
          const run=itemAt(runs, index);
          const next=offset+run.textContent.length;
          const end=Math.min(next,line.end);
          const copy=run.ownerDocument.importNode(run, false);
          if (copy.dataset.slideTextOffset!==undefined) {
            copy.dataset.slideTextOffset=String(pos);
            copy.dataset.slideTextLength=String(end-pos);
          }
          copy.textContent=source.slice(pos,end);
          pieces.push(copy);
          if (end===next) {index++;offset=end}
          pos=end;
        }
        const part=pieces.length===1?itemAt(pieces, 0):box.ownerDocument.createElement('span');
        if (pieces.length>1) part.append(...pieces);
        part.dataset.slideLine=String(line.start);
        part.style.left=line.x*100+'%';
        part.style.top=line.y*100+'%';
        parts.push(part);
        current.push({part,line});
      }
      parent.replaceChildren(...parts);
    }
    return true;
  };
  const paint=()=>{
    if (shape.style.width!==width || shape.style.height!==height) {
      if (current.length) clear();
      return false;
    }
    if (current.length && !box.contains(itemAt(current, 0).part)) clear();
    if (!current.length && !build()) return false;
    box.dataset.slideTextOwner='engine';
    box.style.setProperty('--slide-text-scale',String(frame.displayScale??frame.scale));
    // Measure only the device's baseline and advance. The engine has already
    // chosen the line ends and font size, including in small thumbnails.
    const probes=current.map(({part,line})=>{
      const marker=box.ownerDocument.createElement('span');
      marker.style.cssText='display:inline-block;width:0;height:0;vertical-align:baseline';
      part.append(marker);
      return {part,line,marker};
    });
    const extent=parseFloat(getComputedStyle(box).width);
    const metrics=probes.map(({part,marker})=>[marker.offsetTop,parseFloat(getComputedStyle(part).width)] as const);
    for (const [i,{part,marker,line}] of probes.entries()) {
      const [ascent,advance]=itemAt(metrics, i);
      marker.remove();
      part.style.marginTop=-ascent+'px';
      if (advance>0 && extent>0) part.style.transform='scaleX('+line.width*extent/advance+')';
    }
    return true;
  };
  return {paint,clear};
}
