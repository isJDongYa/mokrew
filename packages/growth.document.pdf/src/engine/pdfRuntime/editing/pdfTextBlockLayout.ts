import { decodeAndMeasurePdfText } from '../font/pdfTextRun.js';
import type { createPdfFontDefinition } from '../font/pdfFontDefinition.js';
import { encodePdfTextForFont } from './pdfPageTextEditing.js';

type Font = ReturnType<typeof createPdfFontDefinition>;
type TextState = {
  fontSize: number;
  charSpacing: number;
  wordSpacing: number;
  horizontalScale: number;
};

export type PdfTextBlockOptions = {
  text: string;
  width: number;
  height: number;
  lineHeight: number;
  indent: number;
  align: 'left' | 'center' | 'right' | 'justify';
};
type Line = {
  text: string;
  codes: string;
  width: number;
  dividedWord: boolean;
  final: boolean;
  x: number;
  y: number;
  justified?: (number | string)[];
};

export function measurePdfTextBlock(font: Font, state: TextState, layout: PdfTextBlockOptions) {
  if (!layout || typeof layout.text !== 'string' || !layout.text.trim() || layout.text.length > 4000 ||
    !['left', 'center', 'right', 'justify'].includes(layout.align) ||
    !Number.isFinite(layout.width) || layout.width < 1 || layout.width > 14400 ||
    !Number.isFinite(layout.height) || layout.height < 1 || layout.height > 14400 ||
    !Number.isFinite(layout.lineHeight) || layout.lineHeight < 1 || layout.lineHeight > 720 ||
    !Number.isFinite(layout.indent) || layout.indent < 0 || layout.indent >= layout.width ||
    !(state.horizontalScale > 0) || !(state.fontSize > 0)) {
    throw new Error('PDF 文字块的范围或排版参数无效。');
  }
  const lines: Line[] = [];
  const normalized = layout.text.replace(/\r\n?/gu, '\n').replace(/\t/gu, '    ');
  const widthOf = (text: string) => {
    const codes = encodePdfTextForFont(text,font);
    return { codes, width: decodeAndMeasurePdfText(codes,font,state).advance };
  };
  const limit = () => layout.width - (lines.length === 0 ? layout.indent : 0);
  function add(text: string, final: boolean, dividedWord = false): void {
    const {codes,width} = widthOf(text);
    const first = lines.length === 0 ? layout.indent : 0;
    const space = Math.max(0,limit()-width);
    const x = first + (layout.align === 'right' ? space : layout.align === 'center' ? space / 2 : 0);
    const y = -lines.length * layout.lineHeight;
    const row: Line={text,codes,width,dividedWord,final,x,y};
    const fragments = layout.align === 'justify' && !final && !dividedWord && space > .02
      ? text.split(/(?<=[ ])(?=[^ ])/u) : [];
    if (fragments.length > 1) {
      const delta = -(space / (fragments.length - 1)) * 1000 / state.fontSize / (state.horizontalScale / 100);
      row.justified = fragments.flatMap((fragment,index) => index ? [delta,widthOf(fragment).codes] : [widthOf(fragment).codes]);
      row.width = limit();
    }
    lines.push(row);
  }
  for (const paragraph of normalized.split('\n')) {
    let line = '';
    for (const word of paragraph.match(/[^ \t]+|[ \t]+/gu) ?? []) {
      if (/^ +$/u.test(word)) { if (line) line += word; continue; }
      const joined=line+word;
      if (widthOf(joined).width <= limit()) { line=joined; continue; }
      if (line.trimEnd()) add(line.trimEnd(),false);
      line='';
      if (widthOf(word).width <= limit()) { line=word; continue; }
      for (const char of word) {
        const candidate = line+char;
        if (line && widthOf(candidate).width > limit()) { add(line,false,true); line=char; }
        else line=candidate;
      }
    }
    add(line.trimEnd(),true);
  }
  const usedWidth=Math.max(...lines.map(line => line.x+line.width));
  const usedHeight=(lines.length-1)*layout.lineHeight+state.fontSize;
  return {lines,usedWidth,usedHeight,overflow:usedWidth>layout.width+.01 || usedHeight>layout.height+.01};
}
