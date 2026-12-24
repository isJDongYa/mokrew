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
import type { XlsxDuration, XlsxSerialDateTime } from '@mokrew/xlsx-shared/date-serial';
import { omitUndefined, itemAt } from '@mokrew/contracts/field-values';
import { sheetConditionalIcon } from './sheet-conditional-icons.js';
import { sheetCellAlignment, sheetCellPresentation, sheetCellTextStyle as textStyle, sheetTextFamily, sheetTextFont, sheetTextLayout, sheetTextPadding } from '@mokrew/xlsx-shared/text-layout';
import type { SheetRichText, SheetTextLayout, SheetTextMeasure, SheetTextStyle } from '@mokrew/xlsx-shared/text-layout';

type CellStyle = SheetTextStyle & {
  backgroundColor?: string; background?: string; backgroundImage?: string; bold?: boolean; locked?: boolean;
  horizontalMode?:string; horizontal?: string; wrapText?: boolean; borderTop?: string; borderRight?: string; borderBottom?: string; borderLeft?: string;
  fontVerticalAlign?: string;
  numberFormat?: string;
  underlineStyle?:string; conditionalUnderline?: string; conditionalStrike?: boolean;
  diagonalBorder?: { up: boolean; down: boolean; style: string; color: string; width: number };
};
export type SheetBorderSide = 'borderTop' | 'borderRight' | 'borderBottom' | 'borderLeft';
type ConditionalVisual =
  | { kind: 'dataBar'; gradient?:boolean; percentage: number; color: string; showValue: boolean }
  | { kind: 'iconSet'; iconSet: string; iconIndex: number; iconCount: number; showValue: boolean }
  | { kind: 'colorScale'; color: string };
export type Cell = { ref: string; row: number; column: number; value?: string | number | boolean | null; rawValue?: string | number | boolean | null; formula?: string; formulaBarValue?: string; style?: CellStyle;
  textKind?: string; occupied?: boolean; richText?: SheetRichText;
  cellControl?: {kind:'checkbox';checked:boolean|null;defaultChecked:boolean|null};
  temporal?: { kind:string; serial?:number; value?:XlsxSerialDateTime | XlsxDuration };
  dataType?: { type: string; icon?: { value: string; visible: boolean } };
  styleDiagnostic?: { code:'invalid-style-index'; value:string; styleCount:number; fallback:number };
  calculationIssue?: {state:'cached'|'pending'; name:string; code:string; source:string; dependency?:string};
  offlineFormula?: {state:'cached'|'pending'; sources: string[] };
  hyperlink?: { ref?:string; kind: string; target?: string; location?: string; tooltip?: string; display?: string; activation?: string; localPath?: string };
  cellImage?: { resourceId: string; alt?: string; displayMode?: number };
  conditionalFormatting?: { ruleIds: string[]; matchedRuleIds: string[]; style?: CellStyle; visuals?: ConditionalVisual[] } };
export type SheetRows = { index: number; cells: Cell[] }[];
export type SheetCellSize = { width: number; height: number };

export const scalar = (value: unknown): string => typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean' ? String(value) : '';

const measurers = new WeakMap<Document, SheetTextMeasure>();
function browserMeasure(document: Document): SheetTextMeasure {
  const previous = measurers.get(document);
  if (previous) return previous;
  const context = document.createElement('canvas').getContext('2d');
  const cache = new Map<string, ReturnType<SheetTextMeasure>>();
  const measure: SheetTextMeasure = (value, style) => {
    const font = sheetTextFont(style);
    const key = font + '\0' + value;
    const known = cache.get(key);
    if (known) return known;
    const pixels = (style.fontSize ?? 11) * 4 / 3;
    if (context) context.font = font;
    const size = { width: context?.measureText(value).width ?? [...value].length * pixels * 0.5, height: pixels * 1.15 };
    if (cache.size >= 8_192) cache.clear();
    cache.set(key, size);
    return size;
  };
  measurers.set(document, measure);
  return measure;
}

export function layoutSheetCell(document: Document, cell: Cell, width: number) {
  return sheetTextLayout(scalar(cell.value), textStyle(cell), cell.richText, width, browserMeasure(document));
}

export function sheetBorderWidth(cell: Cell | undefined, side: SheetBorderSide): number {
  return Number.parseFloat(cell?.conditionalFormatting?.style?.[side] ?? cell?.style?.[side] ?? '') || 0;
}

function font(node: HTMLElement, style: SheetTextStyle) {
  if (style.fontFamily) node.style.fontFamily = sheetTextFamily(style.fontFamily);
  if (style.fontSize) node.style.fontSize = style.fontSize + 'pt';
  if (style.fontWeight) node.style.fontWeight = String(style.fontWeight);
  if (style.fontStyle) node.style.fontStyle = style.fontStyle;
  if (style.color) node.style.color = style.color;
  if (style.textDecoration) node.style.textDecorationLine = style.textDecoration;
  if (style.doubleUnderline) node.style.textDecorationStyle = 'double';
  if (style.verticalAlign === 'superscript' || style.verticalAlign === 'subscript') {
    node.style.verticalAlign = style.verticalAlign === 'superscript' ? 'super' : 'sub';
  }
}

export { sheetCellAlignment };

export function sheetTextLeft(cell: Cell, layout: SheetTextLayout, width: number) {
  const alignment = sheetCellAlignment(cell);
  if (alignment === 'right') return width - sheetTextPadding.horizontal - layout.indent - layout.boxWidth;
  if (alignment === 'center') return (width - layout.boxWidth) / 2;
  return sheetTextPadding.horizontal + layout.indent;
}

export function paintSheetText(container: HTMLElement, cell: Cell, size: SheetCellSize,
  layout: SheetTextLayout, offset = 0, pageScale = 1): void {
  const document = container.ownerDocument;
  const style = textStyle(cell);
  const block = document.createElement('div');
  block.className = 'worksheet-cell-text';
  const { width, height, boxWidth, boxHeight } = layout;
  const x = sheetTextLeft(cell, layout, size.width) + offset;
  const vertical = style.verticalAlign;
  const y = vertical === 'top' ? 1 : vertical === 'middle' || vertical === 'center' ? (size.height - boxHeight) / 2
    : size.height - boxHeight - 1;
  block.style.left = (x + boxWidth / 2) * pageScale - width / 2 + 'px';
  block.style.top = (y + boxHeight / 2) * pageScale - height / 2 + 'px';
  block.style.width = width + 'px';
  block.style.height = height + 'px';
  block.style.transform = `rotate(${layout.angle}deg) scale(${layout.scale * pageScale})`;
  if (style.readingOrder === 2 || style.readingOrder === 1) block.dir = style.readingOrder === 2 ? 'rtl' : 'ltr';
  else block.dir = 'auto';
  font(block, { fontFamily: 'Calibri', fontSize: 11, ...style });
  if (!layout.angle && cell.style?.underlineStyle?.endsWith('Accounting') && style.textDecoration?.includes('underline')) {
    block.style.textDecorationLine=style.textDecoration.replace('underline','').trim()||'none';
    const rule=document.createElement('span');
    rule.className='worksheet-accounting-underline';
    const double=cell.style.underlineStyle==='doubleAccounting';
    const pad=3*pageScale;
    Object.assign(rule.style,{position:'absolute',left:pad+'px',right:pad+'px',
      top:Math.max(0,Math.min(size.height-1,y+boxHeight)*pageScale-(double?3:1))+'px',
      borderBottom:double?'3px double':'1px solid',pointerEvents:'none'});
    container.append(rule);
  }
  if (style.fontVerticalAlign === 'superscript' || style.fontVerticalAlign === 'subscript') {
    block.dataset.fontScript = style.fontVerticalAlign;
  }
  const alignment = sheetCellAlignment(cell);
  for (const line of layout.lines) {
    const content = document.createElement('div');
    content.className = 'worksheet-cell-line';
    content.dataset.alignment = alignment;
    content.style.height = line.height + 'px';
    content.style.textAlign = line.centered?'center':line.letterSpacing||line.wordSpacing?'left':alignment;
    if (line.wordSpacing) content.style.wordSpacing=line.wordSpacing+'px';
    if (line.letterSpacing) content.style.letterSpacing=line.letterSpacing+'px';
    if (line.height > line.baseHeight) content.classList.add('worksheet-cell-pronunciations');
    for (const atom of line.units) {
      const base = document.createElement('span');
      base.className = 'worksheet-cell-base';
      base.dataset.sourceStart = String(atom.start);
      for (const run of atom.runs) {
        if (!run.style) {
          base.append(document.createTextNode(run.text));
          continue;
        }
        const node = document.createElement('span');
        node.className = 'worksheet-cell-run';
        font(node, run.style);
        node.textContent = run.text;
        base.append(node);
      }
      if (!atom.pronunciation) {
        content.append(base);
        continue;
      }
      const ruby = document.createElement('ruby');
      ruby.className = 'worksheet-cell-ruby';
      ruby.dataset.start = String(atom.pronunciation.start);
      ruby.dataset.end = String(atom.pronunciation.end);
      ruby.style.width = atom.width + 'px';
      ruby.style.alignItems = atom.pronunciation.alignment === 'left' ? 'start' : 'center';
      const label = document.createElement('rt');
      label.className = 'worksheet-cell-reading';
      label.setAttribute('aria-hidden', 'true');
      label.textContent = atom.pronunciation.text;
      font(label, atom.pronunciation.style ?? {});
      if (atom.pronunciation.alignment?.startsWith('distributed')) {
        label.style.width = '100%';
        label.style.textAlign = 'justify';
        label.style.textAlignLast = 'justify';
      }
      ruby.append(label, base);
      content.append(ruby);
    }
    block.append(content);
  }
  container.append(block);
}

export function paintConditionalVisual(content: HTMLElement, visual: ConditionalVisual, pageScale: number): number {
  if (visual.kind === 'colorScale') return 0;
  const node = content.ownerDocument.createElement('span');
  if (visual.kind === 'dataBar') {
    node.className = 'worksheet-conditional-bar';
    node.style.inlineSize = visual.percentage + '%';
    node.style.background = visual.gradient===false ? visual.color : 'linear-gradient(to right,' + visual.color + ', transparent)';
    node.dataset.percentage = String(visual.percentage);
    node.setAttribute('aria-hidden', 'true');
    content.append(node);
    return 0;
  }
  const icon = sheetConditionalIcon(content.ownerDocument, visual.iconSet, visual.iconIndex, visual.iconCount, pageScale);
  if (!icon) return 0;
  content.append(icon);
  return 16;
}

// Diagonal headers use ordinary SpreadsheetML rich text, a line break and a down border.
// Keep the leading indentation in a separate run for readers without split-label layout.
export function diagonalHeaderLabels(runs:readonly {text:string}[]|undefined) {
  if (!runs || runs.length!==4 || !/^ +$/u.test(itemAt(runs, 0).text) || itemAt(runs, 2).text!=='\n') return;
  const row=itemAt(runs, 1).text, column=itemAt(runs, 3).text;
  if (row && column && !/[\r\n]/u.test(row+column)) return {row,column};
  return undefined;
}

function paintDiagonalLabels(content: HTMLElement, cell: Cell, style: CellStyle, size: SheetCellSize, scale: number) {
  const labels=diagonalHeaderLabels(cell.richText?.runs);
  if (!labels || !size.width || !size.height || cell.formula || style.textRotation) return false;
  const measure=browserMeasure(content.ownerDocument);
  const {width,height}=size;
  const padX=Math.min(width*.06,3*scale),padY=Math.min(height*.08,2*scale);
  for (const part of ['row','column'] as const) {
    const row=part==='row';
    const title=content.ownerDocument.createElement('span');
    title.className='worksheet-cell-text';
    title.dataset.diagonalLabel=part;
    title.textContent=labels[part];
    const text={fontFamily:'Calibri',fontSize:11,...style,...cell.richText?.runs[row?1:3]?.style};
    font(title,text);
    const box=measure(labels[part],text);
    // The corner nearest the diagonal must satisfy x / width + y / height < 1,
    // measuring both offsets from the outside corner of the corresponding triangle.
    const fit=(.96-padX/width-padY/height)/(box.width/width+box.height/height);
    const ratio=Math.min(scale,fit);
    title.style.transform='scale('+ratio+')';
    title.style.transformOrigin=row?'right top':'left bottom';
    title.style[row?'right':'left']=padX+'px';
    title.style[row?'top':'bottom']=padY+'px';
    content.append(title);
  }
  return true;
}

export function applySheetCell(td: HTMLTableCellElement, cell: Cell | undefined, size: SheetCellSize, pageScale = 1): void {
  const content = td.ownerDocument.createElement('div');
  content.className = 'worksheet-cell-content';
  td.replaceChildren(content);
  delete td.dataset.cellDisplay;
  td.toggleAttribute('data-cell-fill',false);
  if (!cell) return;
  const style = textStyle(cell);
  // Keep the editor and table semantics on the same typeface and foreground as the visible text.
  const { textDecoration: _decoration, ...plain } = style;
    font(td, plain);
  const background = style?.backgroundColor ?? style?.background;
  if (background) td.style.backgroundColor = background;
  if (style?.backgroundImage) td.style.backgroundImage = style.backgroundImage;
  td.toggleAttribute('data-cell-fill',Boolean(background || style?.backgroundImage));
  for (const border of ['borderTop','borderRight','borderBottom','borderLeft'] as const) {
    if (style[border]) td.style[border] = style[border];
  }
  if (style.diagonalBorder) paintDiagonal(td, size, style.diagonalBorder, pageScale);
  const visuals = cell.conditionalFormatting?.visuals ?? [];
  const inset = Math.max(0, ...visuals.map(visual => paintConditionalVisual(content, visual, pageScale)));
  const hidden=visuals.some(visual => visual.kind !== 'colorScale' && !visual.showValue);
  if (!hidden && cell.cellControl?.kind==='checkbox' && (cell.cellControl.checked!==null || !cell.occupied)) {
    const box=td.ownerDocument.createElement('input');
    box.type='checkbox';
    box.className='worksheet-cell-checkbox';
    box.tabIndex=-1;
    box.disabled=true;
    box.checked=cell.cellControl.checked===true;
    box.indeterminate=cell.cellControl.checked===null;
    box.setAttribute('aria-label',cell.ref);
    box.style.setProperty('--checkbox-size',Math.min(14*pageScale,Math.max(1,Math.min(size.height,size.width-inset)-2))+'px');
    content.append(box);
    return;
  }
  if (scalar(cell.value) && !hidden) {
    if (style.diagonalBorder?.down && !style.diagonalBorder.up && paintDiagonalLabels(content, cell, style, size, pageScale)) {
      td.dataset.cellDisplay='diagonal-header';
      return;
    }
    const natural = { width: Math.max(1, size.width / pageScale - inset), height: size.height / pageScale };
    const {value,kind,layout}=sheetCellPresentation(cell,natural.width,browserMeasure(td.ownerDocument));
    if (cell.textKind === 'error' && !cell.cellImage) td.dataset.cellDisplay = 'error';
    if (kind==='fill' || kind==='width-overflow') td.dataset.cellDisplay=kind;
    const presentation=kind==='original' ? cell : omitUndefined({...cell,richText:undefined,value});
    const prefix=kind==='original' && !layout.angle && cell.textKind==='number'
      && style.horizontalMode==='general' && /^_\("([^"]+)"\* /u.exec(style.numberFormat??'')?.[1];
    if (prefix && value.startsWith(prefix)) {
      const symbol={...cell,value:prefix,textKind:'text',style:{...style,textAlign:'left'}};
      const amount={...cell,value:value.slice(prefix.length)};
      const measure=browserMeasure(td.ownerDocument);
      const labelLayout=sheetTextLayout(prefix,textStyle(symbol),undefined,natural.width,measure);
      const valueLayout=sheetTextLayout(amount.value,textStyle(amount),undefined,natural.width,measure);
      if(labelLayout.boxWidth+valueLayout.boxWidth+2*sheetTextPadding.horizontal<natural.width){
        paintSheetText(content,symbol,natural,labelLayout,inset,pageScale);
        paintSheetText(content,amount,natural,valueLayout,inset,pageScale);
        td.dataset.cellDisplay='accounting';
        return;
      }
    }
    paintSheetText(content,presentation,natural,layout,inset,pageScale);
  }
}

function paintDiagonal(td: HTMLTableCellElement, size: SheetCellSize, border: NonNullable<CellStyle['diagonalBorder']>, scale: number) {
  const document = td.ownerDocument;
  const ns = 'http://www.w3.org/2000/svg';
  const svg = document.createElementNS(ns, 'svg');
  svg.classList.add('worksheet-cell-diagonal');
  svg.setAttribute('aria-hidden', 'true');
  svg.setAttribute('viewBox', `0 0 ${size.width} ${size.height}`);
  svg.setAttribute('preserveAspectRatio', 'none');
  svg.setAttribute('stroke', border.color);
  svg.setAttribute('stroke-width', String(border.width * scale));
  const patterns:Readonly<Record<string, readonly number[]>> = { dashed: [4, 3], mediumDashed: [5, 3], dotted: [1, 2], hair: [1, 2], dashDot: [4, 2, 1, 2],
    mediumDashDot: [5, 3, 1, 3], slantDashDot: [5, 2, 1, 2], dashDotDot: [4, 2, 1, 2, 1, 2],
    mediumDashDotDot: [5, 3, 1, 3, 1, 3] };
  const dash = patterns[border.style];
  if (dash) svg.setAttribute('stroke-dasharray', dash.map(length => length * scale).join(' '));
  for (const [direction, slopingDown] of [['up', false], ['down', true]] as const) {
    if (!border[direction]) continue;
    for (const offset of border.style === 'double' ? [-scale, scale] : [0]) {
      const line = document.createElementNS(ns, 'line');
      line.dataset.direction = direction;
      line.setAttribute('x1', '0');
      line.setAttribute('x2', String(size.width));
      line.setAttribute('y1', String((slopingDown ? 0 : size.height) + offset));
      line.setAttribute('y2', String((slopingDown ? size.height : 0) + offset));
      if (border.style === 'double') line.setAttribute('stroke-width', String(scale));
      svg.append(line);
    }
  }
  td.prepend(svg);
}
