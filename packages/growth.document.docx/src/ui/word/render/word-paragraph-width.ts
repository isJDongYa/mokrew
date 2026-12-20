import { numeric as number, stringValue as text } from '@mokrew/contracts/field-values';
type Fields=Record<string,unknown>;
const points=(v:unknown)=>typeof v==='number' && Number.isFinite(v) ? v+'pt' : '';

// Word gives logical start/end priority over the legacy physical sides.
// Character indents stay relative to type size, including after reopening.
export function wordTextIndent(style: Fields, before: boolean) {
  const logical = before ? 'start' : 'end';
  const physical = before !== (style.bidi === true) ? 'left' : 'right';
  const side = typeof style[logical+'Chars'] === 'number' || typeof style[logical+'Indent'] === 'number'
    ? logical : physical;
  const chars = side+'Chars', points = side+'Indent';
  const relative = typeof style[chars] === 'number' || typeof style[points] !== 'number';
  return { chars, points, relative, value: number(style[relative ? chars : points]) };
}

export function wordParagraphInsets(style:Fields,sizePt:number,continued=false) {
  const rtl=style.bidi===true;
  const measure=(side:string)=>typeof style[side+'Chars']==='number'
    ? number(style[side+'Chars'])*sizePt : style[side+'Indent'];
  const start=number(measure('start') ?? measure(rtl?'right':'left'));
  const end=number(measure('end') ?? measure(rtl?'left':'right'));
  const first=continued ? 0 : typeof style.firstLineChars==='number' ? style.firstLineChars*sizePt :
    typeof style.hangingChars==='number' ? -style.hangingChars*sizePt :
    number(style.firstLineIndent ?? -number(style.hangingIndent));
  return {start,end,first};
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
  paragraph.style.marginLeft=points(typeof style.leftChars==='number'?style.leftChars*sizePt:style.leftIndent);
  paragraph.style.marginRight=points(typeof style.rightChars==='number'?style.rightChars*sizePt:style.rightIndent);
  if (typeof style.startIndent==='number'||typeof style.startChars==='number') paragraph.style.marginInlineStart=points(start);
  if (typeof style.endIndent==='number'||typeof style.endChars==='number') paragraph.style.marginInlineEnd=points(end);
  paragraph.style.textIndent=first ? points(first) : '';
}
