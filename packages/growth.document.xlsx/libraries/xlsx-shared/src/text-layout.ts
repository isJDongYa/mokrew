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
export type SheetTextStyle = {
  fontFamily?: string; fontSize?: number; fontWeight?: number; fontStyle?: string; color?: string;
  textDecoration?: string; doubleUnderline?: boolean; verticalAlign?: string; textAlign?: string; whiteSpace?: string;
  textRotation?: number; horizontalMode?:string; indent?: number; shrinkToFit?: boolean; readingOrder?: number;
};
export type SheetTextRun = { text: string; style?: SheetTextStyle };
export type SheetPronunciation = { start: number; end: number; text: string; style?: SheetTextStyle; alignment?: string; type?: string };
export type SheetRichText = { runs: SheetTextRun[]; pronunciations?: SheetPronunciation[] };
export type SheetTextMeasure = (text: string, style: SheetTextStyle) => { width: number; height: number };
type TextUnit = {
  start: number; runs: SheetTextRun[]; width: number; height: number; baseHeight: number;
  pronunciation?: SheetPronunciation; space?: boolean;
};
export type SheetTextLayout = {
  lines: { units: TextUnit[]; width: number; height: number; baseHeight: number; wordSpacing?:number; letterSpacing?:number; centered?:boolean }[];
  width: number; height: number; boxWidth: number; boxHeight: number; angle: number; scale: number; indent: number;
};

export const sheetTextPadding = { horizontal: 3, vertical: 2 };
const words = new Intl.Segmenter(undefined, { granularity: 'word' });
const graphemes = new Intl.Segmenter(undefined, { granularity: 'grapheme' });
const whiteSpace = /^[\t \u3000]+$/u;
const lineBreak = /\r\n?|\n/gu;

// Share the fallback order between the native column metrics and browser
// canvas so that a Chinese serif font doesn't fall through to Arial on macOS.
function sheetFontAlternates(family: string): readonly string[] {
  switch (family.toLowerCase()) {
    case 'calibri': return ['Carlito'];
    case 'carlito': return ['Calibri'];
    case '宋体': return ['SimSun', 'Songti SC', 'STSong'];
    case 'simsun': return ['宋体', 'Songti SC', 'STSong'];
    default: return [];
  }
}

export function sheetTextFamily(family = 'Calibri') {
  const names = [family, ...sheetFontAlternates(family), 'Arial', 'Liberation Sans'];
  return Array.from(new Set(names), name => JSON.stringify(name)).join(', ') + ', sans-serif';
}

// Resolve for this measurement only. Keep the requested family on the
// document so a machine with the original font can lay it out again.
export function resolveSheetFont(requested:string, has:(name:string)=>boolean, fallback:readonly string[]=['Arial','Liberation Sans','DejaVu Sans']) {
  const candidates=[requested,...sheetFontAlternates(requested),...fallback];
  const family=candidates.find(has)??'sans-serif';
  return Object.freeze({requested,family,substituted:family!==requested});
}

export function sheetTextFont(style: SheetTextStyle) {
  return `${style.fontStyle === 'italic' ? 'italic ' : ''}${(style.fontWeight ?? 400) >= 600 ? 'bold ' : ''}${(style.fontSize ?? 11) * 4 / 3}px ${sheetTextFamily(style.fontFamily)}`;
}

export function sheetTextLayout(text: string, style: SheetTextStyle, rich: SheetRichText | undefined,
  available: number, measure: SheetTextMeasure): SheetTextLayout {
  const source = rich?.runs.length && rich.runs.map(run => run.text).join('') === text ? rich.runs : [{ text }];
  let end = 0;
  const segments = source.map(run => {
    const start = end;
    end += run.text.length;
    return { start, end, style: run.style };
  });
  const runParts = (start: number, finish: number) => {
    let index = 0;
    let last = segments.length;
    while (index < last) {
      const middle = (index + last) >>> 1;
      if ((segments[middle]?.end ?? Infinity) <= start) index = middle + 1;
      else last = middle;
    }
    const parts: SheetTextRun[] = [];
    for (; index < segments.length; index++) {
      const segment = segments[index];
      if (!segment || segment.start >= finish) break;
      const value = text.slice(Math.max(start, segment.start), Math.min(finish, segment.end));
      if (value) parts.push({ text: value, ...(segment.style && {style: segment.style}) });
    }
    return parts;
  };
  const nominal = measure('0', style);
  const wrap = style.whiteSpace === 'pre-wrap';
  const stacked = style.textRotation === 255;
  const finiteWidth = Math.max(0, available - 2 * sheetTextPadding.horizontal);
  const indent = Math.max(0, style.indent ?? 0) * 3 * measure(' ', style).width;
  const distributed=style.horizontalMode==='distributed';
  const justify=style.horizontalMode==='justify';
  const limit = Math.max(1, finiteWidth - indent * (distributed?2:1));
  const paragraphs: { start: number; end: number }[] = [];
  let start = 0;
  for (const boundary of text.matchAll(lineBreak)) {
    paragraphs.push({ start, end: boundary.index });
    start = boundary.index + boundary[0].length;
  }
  paragraphs.push({ start, end: text.length });
  const hints = source === rich?.runs ? rich?.pronunciations ?? [] : [];
  const lines: SheetTextLayout['lines'] = [];
  function unit(start: number, end: number, pronunciation?: SheetPronunciation): TextUnit {
    const runs = runParts(start, end);
    let width = 0;
    let baseHeight = nominal.height;
    for (const run of runs) {
      const size = measure(run.text, { ...style, ...run.style });
      width += size.width;
      baseHeight = Math.max(baseHeight, size.height);
    }
    const reading = pronunciation ? measure(pronunciation.text, { ...style, ...pronunciation.style }) : undefined;
    return { start, runs, width: Math.max(width, reading?.width ?? 0), height: baseHeight + (reading?.height ?? 0),
      baseHeight, ...(pronunciation && {pronunciation}), space: !pronunciation && whiteSpace.test(text.slice(start, end)) };
  }
  for (const paragraph of paragraphs) {
    let line: TextUnit[] = [];
    let width = 0;
    function flush() {
      lines.push({ units: line, width, height: line.reduce((height, atom) => Math.max(height, atom.height), nominal.height),
        baseHeight: line.reduce((height, atom) => Math.max(height, atom.baseHeight), nominal.height) });
      line = [];
      width = 0;
    }
    function add(atom: TextUnit) {
      if ((stacked || wrap && width + atom.width > limit) && line.length) flush();
      if (line.length || lines.length === firstLine || !atom.space) {
        line.push(atom);
        width += atom.width;
      }
    }
    function token(start: number, length: number, pronunciation?: SheetPronunciation) {
      if (!length) return;
      const atom = unit(start, start + length, pronunciation);
      if (wrap && !stacked && !pronunciation && !atom.space && atom.width > limit) {
        for (const { segment, index } of graphemes.segment(text.slice(start, start + length))) {
          add(unit(start + index, start + index + segment.length));
        }
      } else add(atom);
    }
    function plain(start: number, finish: number) {
      if (stacked || wrap) {
        for (const { segment, index } of (stacked ? graphemes : words).segment(text.slice(start, finish))) {
          token(start + index, segment.length);
        }
      } else token(start, finish - start);
    }
    const firstLine = lines.length;
    let cursor = paragraph.start;
    for (const hint of hints) {
      if (hint.start < cursor || hint.end > paragraph.end) continue;
      plain(cursor, hint.start);
      token(hint.start, hint.end - hint.start, hint);
      cursor = hint.end;
    }
    plain(cursor, paragraph.end);
    if (line.length || lines.length === firstLine) flush();
    if ((distributed||justify) && Number.isFinite(limit) && !style.textRotation) {
      // Justify wraps before the last line. Distributed alignment uses both
      // insets and centers single Latin words, including the final line.
      for (let i=firstLine;i<lines.length-(distributed?0:1);i++) {
        const row=lines[i];
        if (!row) continue;
        while (row.units.length>1) {
          const last=row.units.at(-1);
          if (!last?.space) break;
          row.units.pop();
          row.width-=last.width;
        }
        const remaining=limit-row.width;
        if (!row.units.length || remaining<=0) continue;
        const text=row.units.flatMap(unit=>unit.runs.map(run=>run.text)).join('');
        const spaces=text.match(/[ \u3000]/gu)?.length??0;
        if (spaces) row.wordSpacing=remaining/spaces;
        else if (/[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]/u.test(text) &&
            !row.units.some(unit=>unit.pronunciation) && [...graphemes.segment(text)].length>1) {
          row.letterSpacing=remaining/([...graphemes.segment(text)].length-1);
        } else if (distributed) row.centered=true;
        else continue;
        row.width=limit;
      }
    }
  }
  const width = lines.reduce((maximum, line) => Math.max(maximum, line.width), 0);
  const height = lines.reduce((total, line) => total + line.height, 0);
  const rotation = style.textRotation ?? 0;
  const angle = stacked ? 0 : rotation <= 90 ? -rotation : rotation - 90;
  const rad = angle * Math.PI / 180;
  const rotatedWidth = Math.abs(Math.cos(rad)) * width + Math.abs(Math.sin(rad)) * height;
  const rotatedHeight = Math.abs(Math.sin(rad)) * width + Math.abs(Math.cos(rad)) * height;
  const scale = style.shrinkToFit && !wrap && !stacked && rotatedWidth > limit ? limit / rotatedWidth : 1;
  return { lines, width, height, boxWidth: rotatedWidth * scale, boxHeight: rotatedHeight * scale, angle, scale, indent };
}

export function sheetTextCanOverflow(cell: { value?: unknown; style?: SheetTextStyle; textKind?: string; richText?: SheetRichText }) {
  return cell.textKind === 'text' && typeof cell.value === 'string' && !!cell.value && !/[\r\n]/u.test(cell.value)
    && !['justify','distributed'].includes(cell.style?.horizontalMode??'') && cell.style?.whiteSpace !== 'pre-wrap' && !cell.style?.shrinkToFit && !cell.style?.textRotation;
}

type CellTextStyle = SheetTextStyle & {
  bold?:boolean; wrapText?:boolean; horizontalMode?:string; horizontal?:string;
  numberFormat?:string; conditionalUnderline?:string; conditionalStrike?:boolean;
};
type CellTextInput<T extends CellTextStyle=CellTextStyle> = {
  value?:unknown;rawValue?:unknown;textKind?:string;richText?:SheetRichText;
  style?:T;conditionalFormatting?:{style?:T};
};

export function sheetCellTextStyle<T extends CellTextStyle>(cell: CellTextInput<T>) {
  const style: Partial<T> = cell.style ?? {};
  const overlay: Partial<T> = cell.conditionalFormatting?.style ?? {};
  const combined = { ...style, ...(style?.bold ? { fontWeight: 700 } : {}),
    ...(style?.wrapText ? { whiteSpace: 'pre-wrap' } : {}), ...overlay };
  if (overlay?.conditionalUnderline !== undefined || overlay?.conditionalStrike !== undefined) {
    const underline = overlay.conditionalUnderline === undefined ? combined.textDecoration?.includes('underline') : overlay.conditionalUnderline !== 'none';
    const strike = overlay.conditionalStrike ?? combined.textDecoration?.includes('line-through');
    combined.textDecoration = [underline ? 'underline' : '', strike ? 'line-through' : ''].filter(Boolean).join(' ') || 'none';
  }
  return combined;
}

export function sheetCellAlignment(cell: CellTextInput): 'left' | 'center' | 'right' {
  const style = sheetCellTextStyle(cell);
  if(style.horizontalMode==='fill'||style.horizontalMode==='justify')return 'left';
  if(style.horizontalMode==='distributed')return 'center';
  const horizontal = style.textAlign ?? style.horizontal;
  if (horizontal === 'left' || horizontal === 'center' || horizontal === 'right') return horizontal;
  if (cell.textKind === 'boolean' || cell.textKind === 'error') return 'center';
  if (cell.textKind === 'number' || cell.textKind === 'date' || cell.style?.readingOrder === 2) return 'right';
  return 'left';
}

function compactSheetNumber(value: number, width: number, style: CellTextStyle, measure: SheetTextMeasure): string | undefined {
  for (let digits = 6; digits >= 0; digits -= 1) {
    const rounded = String(Number(value.toPrecision(digits + 1)));
    if (rounded !== '0' && measure(rounded, style).width <= width) return rounded;
    const scientific = value.toExponential(digits).replace(/e([+-])(\d+)$/u, (_matched, sign: string, exponent: string) => `E${sign}${exponent.padStart(2, '0')}`);
    if (measure(scientific, style).width <= width) return scientific;
  }
  return undefined;
}

// The renderer supplies available space and device measurements. The workbook
// chooses text and overflow without altering the raw value or formula cache.
export function sheetCellPresentation(cell:CellTextInput,width:number,measure:SheetTextMeasure) {
  const style=sheetCellTextStyle(cell);
  const text=String(cell.value??'');
  const layout=sheetTextLayout(text,style,cell.richText,width,measure);
  const available=width-2*sheetTextPadding.horizontal-layout.indent*(style.horizontalMode==='distributed'?2:1);
  const substituted=(value:string,kind:'fill'|'compact'|'width-overflow')=>({
    value,kind,layout:sheetTextLayout(value,style,undefined,width,measure),
  });
  if (style.horizontalMode==='fill' && layout.boxWidth>0 && layout.angle===0 && layout.boxWidth*2<=available) {
    const repeats=Math.min(Math.floor(available/layout.boxWidth),Math.floor(32767/Math.max(1,text.length)));
    return substituted(text.repeat(Math.max(1,repeats)),'fill');
  }
  const numeric=cell.textKind==='number'||cell.textKind==='date';
  if (numeric && layout.angle===0 && style.whiteSpace!=='pre-wrap' && layout.boxWidth>available+.25) {
    const source=Number(cell.rawValue);
    // General numbers can use the leading margin up to the gridline. Keep
    // the trailing inset and any explicit indent intact.
    const numericWidth=available+(sheetCellAlignment(cell)==='right'?sheetTextPadding.horizontal-1:0);
    const compact=style.numberFormat?.toLocaleLowerCase('und')==='general' && Number.isFinite(source)
      ? compactSheetNumber(source,numericWidth,style,measure):undefined;
    if (compact) return substituted(compact,'compact');
    const marker=Math.max(1,measure('#',style).width);
    return substituted('#'.repeat(Math.max(1,Math.floor(available/marker))),'width-overflow');
  }
  return {value:text,kind:'original' as const,layout};
}
