export type SheetTextStyle = {
  fontFamily?: string; fontSize?: number; fontWeight?: number; fontStyle?: string; color?: string;
  textDecoration?: string; doubleUnderline?: boolean; verticalAlign?: string; textAlign?: string; whiteSpace?: string;
  textRotation?: number; indent?: number; shrinkToFit?: boolean; readingOrder?: number;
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
  lines: { units: TextUnit[]; width: number; height: number; baseHeight: number }[];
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
      if (segments[middle]!.end <= start) index = middle + 1;
      else last = middle;
    }
    const parts: SheetTextRun[] = [];
    for (; index < segments.length && segments[index]!.start < finish; index++) {
      const segment = segments[index]!;
      const value = text.slice(Math.max(start, segment.start), Math.min(finish, segment.end));
      if (value) parts.push({ text: value, style: segment.style });
    }
    return parts;
  };
  const nominal = measure('0', style);
  const wrap = style.whiteSpace === 'pre-wrap';
  const stacked = style.textRotation === 255;
  const finiteWidth = Math.max(0, available - 2 * sheetTextPadding.horizontal);
  const indent = Math.max(0, style.indent ?? 0) * 3 * measure(' ', style).width;
  const limit = Math.max(1, finiteWidth - indent);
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
      baseHeight, pronunciation, space: !pronunciation && whiteSpace.test(text.slice(start, end)) };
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
    && cell.style?.whiteSpace !== 'pre-wrap' && !cell.style?.shrinkToFit && !cell.style?.textRotation;
}
