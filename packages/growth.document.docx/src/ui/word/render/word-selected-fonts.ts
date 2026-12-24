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
import { wordSourceOffset } from './word-paragraph-flow.js';
import { officeFontList, officeFontAvailable, type OfficeTypography } from '@mokrew/document/ui/office-typography';

type Point={paragraphId:string;offset:number};
const clusters=new Intl.Segmenter(undefined,{granularity:'grapheme'});
const alternatives=['Times','Times New Roman','Arial','Helvetica','PingFang SC','Hiragino Sans','Menlo',
  'Arial Unicode MS','Apple Color Emoji','Noto Sans CJK SC','Microsoft YaHei','Segoe UI Emoji','Liberation Serif','Liberation Sans'];

// Match painted glyphs, not CSS availability alone. The browser may fall
// through a real, installed family for only one cluster in a mixed run.
function identifyGlyphs(typography:OfficeTypography) {
  const canvas=document.createElement('canvas');
  canvas.width=100;
  canvas.height=72;
  const ctx=canvas.getContext('2d',{willReadFrequently:true});
  if(!ctx)return;
  const available=(family:string)=>officeFontAvailable(family,typography.availability);
  const cache=new Map<string,{family:string;source:string}>();
  return (style:CSSStyleDeclaration,declared:string,text:string)=>{
    const key=[style.fontStyle,style.fontWeight,style.fontFamily,declared,text].join('/');
    const cached=cache.get(key);
    if(cached)return cached;
    const draw=(fonts:string,value:string)=>{
      ctx.clearRect(0,0,100,72);
      ctx.font=style.fontStyle+' '+style.fontWeight+' 40px '+fonts;
      ctx.fillText(value,8,52);
      const image=ctx.getImageData(0,0,100,72);
      const pixels=new Uint32Array(image.data.buffer);
      let hash=2166136261;
      for(const pixel of pixels)hash=Math.imul(hash^pixel,16777619);
      return [ctx.measureText(value).width,hash].join('/');
    };
    const actual=draw(style.fontFamily,text);
    const unknown=['\u0378','\u{10ffff}','\uf8ef'].some(c=>c!==text&&actual===draw('sans-serif',c));
    const candidates=style.fontFamily.split(',').map(f=>f.trim().replace(/^['"]|['"]$/gu,''));
    const family=!unknown&&[...new Set([...candidates,...alternatives])].find(name=>{
      if(!available(name)||['serif','sans-serif','monospace'].includes(name))return false;
      // Reject candidates whose glyph was actually supplied by a second
      // family. Use dissimilar Latin and Eastern faces for the two controls.
      return actual===draw(officeFontList([name,'Times New Roman','PingFang SC','serif']),text)
        && actual===draw(officeFontList([name,'Menlo','Hiragino Sans','monospace']),text);
    });
    const data={family:family||'',source:unknown?'missing':!family?'system':
      family.toLowerCase()===declared.toLowerCase()?'declared':
      typography.parts.some(p=>p.family===family)?'embedded':'fallback'};
    cache.set(key,data);
    return data;
  };
}

// Only inspect a bounded selection. Publish addresses and device metrics.
// The Agent gets the text from those addresses on the matching AST revision.
export function selectedWordFonts(root:HTMLElement,selection:{start:Point;end:Point}|undefined,typography?:OfficeTypography){
  if(!selection||!typography)return;
  const {start,end}=selection;
  if(start.paragraphId!==end.paragraphId||start.offset===end.offset||end.offset-start.offset>512)return;
  const identify=identifyGlyphs(typography);
  if(!identify)return;
  const positions: { baseline: number; ascent: number; descent: number; advance: number; family: string; source: string;
    start: number; end: number; declared: string }[]=[];
  const context=document.createElement('canvas').getContext('2d');
  if(!context)return;
  for(const p of root.querySelectorAll<HTMLElement>('p[data-paragraph="'+CSS.escape(start.paragraphId)+'"]')){
    if(p.closest('[data-word-repeated-header]'))continue;
    const walk=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
    for(let node=walk.nextNode();node;node=walk.nextNode()){
      if(!(node instanceof Text))continue;
      const owner=node.parentElement;
      if(!owner||owner.closest('[data-word-inline-length],rt,[hidden]'))continue;
      const base=wordSourceOffset(p,{node,offset:0});
      if(base>=end.offset||base+node.length<=start.offset)continue;
      const style=getComputedStyle(owner);
      const declared=owner.closest<HTMLElement>('[data-word-declared-font]')?.dataset.wordDeclaredFont??'';
      for(const {index,segment} of clusters.segment(node.data)){
        const from=base+index,to=from+segment.length;
        if(from<start.offset||to>end.offset||!segment.trim())continue;
        const face=identify(style,declared,segment);
        context.font=style.fontStyle+' '+style.fontWeight+' '+style.fontSize+' '+style.fontFamily;
        const glyph=context.measureText(segment);
        positions.push({start:from,end:to,declared,...face,baseline:glyph.fontBoundingBoxAscent,
          ascent:glyph.actualBoundingBoxAscent,descent:glyph.actualBoundingBoxDescent,advance:glyph.width});
        if(positions.length===128)return positions;
      }
    }
  }
  return positions.length?positions:undefined;
}
