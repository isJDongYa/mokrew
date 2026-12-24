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
import { numeric as number, stringValue as text } from '@mokrew/contracts/field-values';

type Fields=Record<string,unknown>;
const points=(v:unknown)=>typeof v==='number' && Number.isFinite(v) ? v+'pt' : '';

// Word gives logical start/end priority over the legacy physical sides.
// Character indents stay relative to type size, including after reopening.
export function wordTextIndent(style: Fields, before: boolean) {
  const logical = before ? 'start' : 'end';
  const physical = before !== (style.bidi === true && style.mirrorIndents !== true) ? 'left' : 'right';
  const side = typeof style[logical+'Chars'] === 'number' || typeof style[logical+'Indent'] === 'number'
    ? logical : physical;
  const chars = side+'Chars', points = side+'Indent';
  const relative = typeof style[chars] === 'number' || typeof style[points] !== 'number';
  return { chars, points, relative, value: number(style[relative ? chars : points]) };
}

export function wordParagraphInsets(style:Fields,sizePt:number,continued=false) {
  const measure=(before:boolean)=>{
    const {relative,value}=wordTextIndent(style,before);
    return relative ? value*sizePt : value;
  };
  const start=measure(true),end=measure(false);
  const first=continued ? 0 : typeof style.firstLineChars==='number' ? style.firstLineChars*sizePt :
    typeof style.hangingChars==='number' ? -style.hangingChars*sizePt :
    number(style.firstLineIndent ?? -number(style.hangingIndent));
  return {start,end,first};
}

// Resolve both the visible side and the authored key for ruler updates.
export function wordDisplayedInsets(style:Fields,sizePt:number,node?:HTMLElement) {
  const page=node?.closest<HTMLElement>('.office-page');
  const reversed=style.mirrorIndents===true &&
    (page?.style.getPropertyValue('--word-swap-indents')==='1') !== (style.bidi===true);
  const {start,end,first}=wordParagraphInsets(style,sizePt);
  return {start:reversed?end:start,end:reversed?start:end,first,
    startKey:wordTextIndent(style,!reversed).points,endKey:wordTextIndent(style,reversed).points};
}

// The same paragraph can have fragments on facing pages. The page owns the
// switch, so moving a fragment does not require rewriting its source style.
function mirroredLength(before:number,after:number) {
  return 'calc('+before+'pt + var(--word-swap-indents, 0) * '+(after-before)+'pt)';
}

export function wordParagraphEnd(style:Fields,sizePt:number) {
  const {start,end}=wordParagraphInsets(style,sizePt);
  if (style.mirrorIndents!==true) return points(end);
  return style.bidi===true ? mirroredLength(start,end) : mirroredLength(end,start);
}

export function paintWordRunDirection(span:HTMLElement,rightToLeft:unknown,content:unknown) {
  if (typeof rightToLeft!=='boolean') return;
  span.dir=rightToLeft?'rtl':'ltr';
  // Keep the paragraph embedding level for words and numbers. Isolate an
  // explicit RTL punctuation run so a preceding number cannot absorb it.
  const marksOnly=/^[\p{P}\p{Zs}]+$/u.test(text(content));
  span.style.unicodeBidi=rightToLeft && marksOnly?'isolate-override':'normal';
}

export function paintWordParagraphWidth(paragraph:HTMLElement,style:Fields,sizePt:number,alignment:unknown,continued=false) {
  const {start,end,first}=wordParagraphInsets(style,sizePt,continued);
  if (typeof style.bidi==='boolean') paragraph.dir=style.bidi?'rtl':'ltr';
  const align = text(style.align ?? style.alignment ?? alignment);
  if (['left', 'right', 'center', 'justify', 'start', 'end'].includes(align)) paragraph.style.textAlign = align;
  if (align === 'distribute') {
    paragraph.style.textAlign = 'justify';
    paragraph.style.textAlignLast = 'justify';
    paragraph.style.setProperty('text-justify','inter-character');
  }
  if (style.mirrorIndents===true) {
    paragraph.style.marginLeft=mirroredLength(start,end);
    paragraph.style.marginRight=mirroredLength(end,start);
  } else {
    paragraph.style.marginLeft=points(typeof style.leftChars==='number'?style.leftChars*sizePt:style.leftIndent);
    paragraph.style.marginRight=points(typeof style.rightChars==='number'?style.rightChars*sizePt:style.rightIndent);
    if (typeof style.startIndent==='number'||typeof style.startChars==='number') paragraph.style.marginInlineStart=points(start);
    if (typeof style.endIndent==='number'||typeof style.endChars==='number') paragraph.style.marginInlineEnd=points(end);
  }
  paragraph.style.textIndent=first ? points(first) : '';
}
