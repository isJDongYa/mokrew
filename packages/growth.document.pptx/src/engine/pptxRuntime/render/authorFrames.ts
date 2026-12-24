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
import { pptxDictionary } from '../ast/dictionary.js';
import { isDeepStrictEqual } from 'node:util';
import { effectivePptxRun } from '../ast/textCascade.js';
import { pageFrame } from '@mokrew/pptx-shared/drawing-frame';
import { pptxPictureCanvas } from '../presentation/pictureRaster.js';
import { measurePptxText } from './textLayout.js';
import { pageFonts } from './pageFonts.js';
import { localFontGeneration } from './localFonts.js';
import type { Source, RenderOptions } from './pageRaster.js';
import type { PresentationSnapshot, PresentationSlide, PresentationDrawing, PresentationTheme } from '../presentationTypes.js';
import type { PresentationCharacterStyle } from '../presentation/drawingModel.js';

// Keep authored objects separate from the derived, shape-local line records.
// Browser-only effects, field expansion and unresolved fonts stay on the
// existing interactive layout path until a complete line map is available.
function supportsFrame(shape:PresentationDrawing, fonts?:PresentationTheme['fonts']) {
  const body=shape.textBody, p=body?.properties;
  if (!body || !shape.bounds || !shape.text || shape.hidden || shape.type!=='shape' || !shape.textBox ||
      shape.geometry?.preset && shape.geometry.preset!=='rect' ||
      p?.overflow!=='text-autofit' || (p.columns ?? 1)>1 || p.vertical && p.vertical!=='horizontal' ||
      p.rotation || p.textWarp || p.textFormat3d || p.textRotation3d || shape.text.length>16000) return false;
  return body.paragraphs.every(paragraph=>{
    if (paragraph.bullet || paragraph.rightToLeft || !paragraph.runs.length) return false;
    const simpleText = paragraph.runs.length>1 && paragraph.runs.every(run=>/^[\x20-\x7e]+$/u.test(run.text));
    let first: PresentationCharacterStyle | undefined;
    return paragraph.runs.every(r=>{
      if (!r.text || r.math || r.break || r.fieldId || r.fieldType || r.hyperlink || r.hoverAction ||
          r.rightToLeft || r.baseline || ('textEffect' in r && r.textEffect) || /[\t\r\n\v\p{Script=Hebrew}\p{Script=Arabic}]/u.test(r.text)) return false;
      if (paragraph.runs.length===1) return true;
      // Editors may split one style at a language change. Keep the runs and
      // their languages intact. Only compare the effective drawing attributes.
      const values=effectivePptxRun(paragraph,r,fonts).values;
      const {language,alternativeLanguage,...appearance}=values;
      const style=simpleText ? appearance : values;
      first ??= style;
      return isDeepStrictEqual(first,style);
    });
  });
}


type TextFrame = Readonly<{
  scale:number;displayScale:number;fitMethod?:string;lineSpaceReduction:number;clipped:boolean;exhausted:boolean;
  lines:readonly {start:number;end:number;paragraph:number;x:number;y:number;width:number}[];
}>;
type Frames = Readonly<Record<string,TextFrame>>;

export function createFrameProjection() {
  let key:WeakRef<PresentationSnapshot>|undefined;
  let generation=-1, environment:string|undefined;
  let measurements=new WeakMap<PresentationSlide,Frames>();
  return <D extends {slides:readonly {id?:string}[]}>(source:Source, presentation:D,
    focus?:{slideId:string;shapeId:string}, options?:RenderOptions)=>{
    const current=localFontGeneration();
    if (source.ast!==key?.deref() || generation!==current || environment!==options?.renderTarget) {
      key=new WeakRef(source.ast); generation=current; environment=options?.renderTarget;
      measurements=new WeakMap<PresentationSlide,Frames>();
    }
    const {slides:input,...deck}=presentation;
    const slides=input.map((slide,index): {id?:string;textFrames?:Frames}=>{
      if (focus && slide.id!==focus.slideId) return slide;
      const original=source.ast.presentation.slides[index];
      if (!original) return slide;
      const candidates=original.elements.filter(s=>(!focus || s.id===focus.shapeId) && supportsFrame(s,original.theme?.fonts));
      if (!candidates.length) return slide;
      const cached=!focus && measurements.get(original);
      if (cached) return {...slide,textFrames:cached};
      const frames=pptxDictionary<TextFrame>();
      const typefaces=pageFonts(source,new Map<string, string>());
      try {
        const context=pptxPictureCanvas(1,1);
        const page={...options,...source.ast.presentation.slideSize,frame:pageFrame,sx:1,sy:1,
          theme:original.theme ?? {},remaining:100000,typefaces};
        for (const shape of candidates) {
          const {width,height}=shape.bounds;
          if (!shape.text || !shape.textBody || !(width>0 && height>0) || page.remaining<shape.text.length) continue;
          let box: ReturnType<typeof measurePptxText> | undefined;
          try {
            box=measurePptxText(context,page,{x:0,y:0,width,height},shape.textBody);
          } catch(error) {
            // One unreadable run must not prevent the document from opening.
            if (!(error instanceof RangeError)) throw error;
            continue;
          }
          page.remaining-=shape.text.length;
          if (!box.measured || box.limitations.length || box.fonts.some(f=>f.fallback || !f.digest) ||
              !box.lines.length || box.lines.some(l=>l.start===undefined || l.end===undefined)) continue;
          const lines=box.lines.flatMap(l=>{
            const origin=l.baseline[0];
            return l.start===undefined || l.end===undefined || !origin ? [] :
              [Object.freeze({start:l.start,end:l.end,paragraph:l.paragraph,x:origin.x/width,y:origin.y/height,width:l.bounds.width/width})];
          });
          if (lines.length!==box.lines.length) continue;
          const font=box.fonts[0];
          const displayScale=font && box.fitMethod==='joint-reflow' ? font.size/font.originalSize : box.scale;
          frames[shape.id]=Object.freeze({scale:box.scale,displayScale,fitMethod:box.fitMethod,lineSpaceReduction:box.lineSpaceReduction,clipped:box.clippedRanges.length>0,
            exhausted:box.fitExhausted===true,lines:Object.freeze(lines)});
        }
      } finally { typefaces.close() }
      if (!focus) measurements.set(original,Object.freeze(frames));
      return {...slide,textFrames:frames};
    });
    return {...deck,slides};
  };
}
