import { numeric as number, stringValue as text } from '../../office-ribbon.js';
type Fields=Record<string,unknown>;
const points=(v:unknown)=>typeof v==='number' && Number.isFinite(v) ? v+'pt' : '';

export function wordParagraphInsets(style:Fields,sizePt:number,continued=false) {
  const rtl=style.bidi===true;
  const start=number(style.startIndent ?? (rtl ? style.rightIndent : style.leftIndent));
  const end=number(style.endIndent ?? (rtl ? style.leftIndent : style.rightIndent));
  const first=continued ? 0 : typeof style.firstLineChars==='number' ? style.firstLineChars*sizePt :
    typeof style.hangingChars==='number' ? -style.hangingChars*sizePt :
    number(style.firstLineIndent ?? -number(style.hangingIndent));
  return {start,end,first};
}

export function paintWordParagraphWidth(paragraph:HTMLElement,style:Fields,sizePt:number,alignment:unknown,continued=false) {
  const {first}=wordParagraphInsets(style,sizePt,continued);
  if (typeof style.bidi==='boolean') paragraph.dir=style.bidi?'rtl':'ltr';
  const align = text(style.align ?? style.alignment ?? alignment);
  if (['left', 'right', 'center', 'justify', 'start', 'end'].includes(align)) paragraph.style.textAlign = align;
  if (align === 'distribute') {
    paragraph.style.textAlign = 'justify';
    paragraph.style.textAlignLast = 'justify';
    paragraph.style.setProperty('text-justify','inter-character');
  }
  paragraph.style.marginLeft = points(style.leftIndent);
  paragraph.style.marginRight = points(style.rightIndent);
  if (typeof style.startIndent === 'number') paragraph.style.marginInlineStart = points(style.startIndent);
  if (typeof style.endIndent === 'number') paragraph.style.marginInlineEnd = points(style.endIndent);
  paragraph.style.textIndent=first ? points(first) : '';
}
