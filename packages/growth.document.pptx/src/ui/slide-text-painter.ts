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
import type { SlideCommand } from './slide-command.js';
import { element, icon } from '@mokrew/workbench/ui/elements';
import { itemAt, object as obj, numeric as number, records as list, stringValue as text, solidColor as color, type Fields } from '@mokrew/contracts/field-values';
import { type Caption } from '@mokrew/workbench/ui/values';
import type { SlideTabLayout } from './slide-tabs.js';
import type { SlideTypography } from './slide-typography.js';

import { prepareSlideTabs } from './slide-tabs.js';
import { sameSlideTextFormatting, slideAuthoredParagraphs, slideCharacterEdits, slideEditableParagraphs, slideRunIsProtected, slideTextNeedsNativeEdit } from './slide-inline-text.js';
import { applySlideParagraphStyle, applySlideRunStyle, matchFixedLineFont, markEditableSlideRun, updateSlideRunText } from './slide-paragraph.js';
import { slideTableAppearance } from './slide-table-appearance.js';
import { mountSlideTextScene } from './slide-text-effects.js';
import { configureSlideTextBox, fitSlideTextBox, observeSlideTextLayout, slideNumberLabel } from './slide-text-layout.js';
import { paintSlideTypeface } from './slide-typography.js';
import { slideWordArt } from './slide-word-art.js';

type PointSize = (value: number) => string;
type SlideRun = (run: Fields, editable: boolean, accessible: boolean,
  address?: { shapeId: string; paragraph: number }, mathPointSize?: PointSize) => HTMLElement;

export interface SlideTextPage {
  item: Fields;
  base: Fields;
  slides: Fields[];
  local(caption: Caption): string;
  documentSurface: boolean;
  resourceUrl(resource: string): Promise<string>;
  slideRun: SlideRun;
  slideTypography?: SlideTypography;
  lifetime?: AbortSignal;
  editingSignal?: AbortSignal;
  measure?(command: SlideCommand, signal: AbortSignal): Promise<unknown>;
}

type Shape = {
  shape: Fields;
  node: HTMLElement;
  pointSize: PointSize;
  editable: boolean;
  accessible: boolean;
};

function paragraphText(paragraphs: Fields[], fallback: unknown): string {
  if (!paragraphs.length) return text(fallback);
  return paragraphs.map(p => text(p.text) || list(p.runs).map(run => text(run.text)).join('')).join('\n');
}

function tagEditableText(segment: HTMLElement, run: Fields, offset: number, protectedRuns: boolean): number {
  const next = markEditableSlideRun(segment, text(run.text), offset);
  if (slideRunIsProtected(run) && (protectedRuns || !run.break)) {
    segment.dataset.slideTextProtected = '';
    segment.contentEditable = 'false';
  }
  return next;
}

function slideTextChange(address: { slideId: string; shapeId: string; cellId?: string },
  original: Fields[], inline: Fields[], edited: Fields[], protectedRuns: boolean): SlideCommand | undefined {
  if (!protectedRuns && !sameSlideTextFormatting(original, edited)) {
    const kind = address.cellId === undefined ? 'presentation.setShapeText' : 'presentation.setTableCellText';
    return { kind, ...address, paragraphs: slideAuthoredParagraphs(edited) };
  }
  const replacements = slideCharacterEdits(inline, edited);
  if (!replacements.length) return;
  const kind = address.cellId === undefined ? 'presentation.setShapeTextCharacters' : 'presentation.setTableCellCharacters';
  return { kind, ...address, replacements };
}

type TextShape = Shape & {
  source: 'slide' | 'inherited';
  geometry: Fields;
  preset: string;
  vector: boolean;
  rect: Fields;
  placement: boolean;
};

export function paintSlideText(page: SlideTextPage, drawing: TextShape) {
  const { base, item, slides, local, documentSurface, editingSignal, resourceUrl, slideRun,
    slideTypography, lifetime, measure } = page;
  const { shape, node, pointSize, editable, accessible, geometry, preset, vector, source, rect, placement } = drawing;
  const body = obj(shape.textBody);
  const paragraphs = list(shape.paragraphs ?? body.paragraphs ?? obj(shape.text).paragraphs);
  const selectable = editable && typeof shape.id === 'string';
  const shapeText = paragraphText(paragraphs, shape.text);
  const placeholderType = text(obj(shape.placeholder).type);
  const textPlaceholder = shape.type === 'shape' && ['title', 'ctrTitle', 'vertTitle', 'subTitle', 'body', 'vertBody', 'obj'].includes(placeholderType);
  const canEditText = selectable && !obj(shape.locks).noTextEdit
    && Boolean(shape.textBox || paragraphs.length || shapeText || textPlaceholder);
  const protectedText = canEditText && slideTextNeedsNativeEdit(paragraphs);
  const inlineParagraphs = canEditText ? slideEditableParagraphs(paragraphs, shapeText) : paragraphs;
  const textBox = element('div', 'slide-text-box');
  if (accessible && ['title', 'ctrTitle', 'vertTitle'].includes(text(obj(shape.placeholder).type)) && text(shape.text).trim()) {
    textBox.setAttribute('role', 'heading');
    textBox.setAttribute('aria-level', '2');
  }
  const layout = obj(body.properties);
  const textFlow = configureSlideTextBox(textBox,layout,pointSize);
  const textBounds = obj(geometry.textBounds), geometryView = obj(geometry.view);
  if (vector && preset !== 'rect' && shape.textBox !== true && number(geometryView.width) && number(geometryView.height)
    && number(textBounds.right) > number(textBounds.left) && number(textBounds.bottom) > number(textBounds.top)) {
    textBox.style.position = 'absolute';
    textBox.style.left = number(textBounds.left) / number(geometryView.width) * 100 + '%';
    textBox.style.top = number(textBounds.top) / number(geometryView.height) * 100 + '%';
    textBox.style.width = (number(textBounds.right) - number(textBounds.left)) / number(geometryView.width) * 100 + '%';
    textBox.style.height = (number(textBounds.bottom) - number(textBounds.top)) / number(geometryView.height) * 100 + '%';
  }
  for (const [side, fallback] of [['Top', 3.6], ['Right', 7.2], ['Bottom', 3.6], ['Left', 7.2]] as const) {
    const inset = layout[side.toLowerCase() + 'Inset'];
    textBox.style[`padding${side}`] =
      pointSize(typeof inset === 'number' ? inset : fallback);
  }
  const paragraphTabs = new Map<Element, SlideTabLayout>();
  const measuredFrame=source==='slide' && typeof shape.id==='string' ? obj(item.textFrames)[shape.id] : undefined;
  const textCommand = (edited: Fields[], slideId: string, shapeId: string) =>
    slideTextChange({ slideId, shapeId }, paragraphs, inlineParagraphs, edited, protectedText);
  let renderedText: Fields[] | undefined;
  let draftFrame:ReturnType<typeof fitSlideTextBox>|undefined;
  let measureDraft:AbortController|undefined;
  const renderShapeText = (source: Fields[]) => {
    if (measuredFrame && draftFrame && canEditText && lifetime && measure && !protectedText) {
      measureDraft?.abort();
      const command=textCommand(source,text(item.id),text(shape.id));
      if (!command) draftFrame(shapeText,undefined,true);
      else {
        const value=source.map(p=>list(p.runs).map(r=>text(r.text)).join('')).join('\n');
        measureDraft = new AbortController();
        const signal = AbortSignal.any([lifetime, measureDraft.signal]);
        draftFrame(value, measure(command, signal));
      }
    }
    const previous = renderedText;
    if (canEditText && !protectedText && number(layout.columns) <= 1) renderedText = source;
    if (previous && !paragraphTabs.size && updateSlideRunText(textBox, previous, source)) {
      textBox.dispatchEvent(new Event('slide-text-layout'));
      return;
    }
    paragraphTabs.clear();
    const lines: HTMLDivElement[] = [];
    let textOffset = 0;
    const showPlaceholderMarkers = !textPlaceholder || textBox.hasAttribute('data-slide-inline-editor')
      || source.some(paragraph => {
        const runs = list(paragraph.runs);
        return runs.length ? runs.some(run => text(run.text).trim() || run.math || run.fieldType) : text(paragraph.text).trim();
      });
    const numbering: { type: string; value: number }[] = [];
    for (const [index, paragraph] of source.entries()) {
      const line = element('div', 'slide-text-paragraph');
      if (documentSurface) line.dataset.slideParagraph = String(index);
      applySlideParagraphStyle(line, paragraph, textFlow.fontSize, true);
      if (!line.dir && layout.rightToLeftColumns === true) line.dir = 'ltr';
      const bullet = obj(paragraph.bullet);
      const pictureBullet = showPlaceholderMarkers && bullet.kind === 'picture' && text(bullet.resourceId);
      const mark = showPlaceholderMarkers && (bullet.kind === 'number' || bullet.kind === 'character' || pictureBullet);
      const margin = typeof paragraph.marginLeft === 'number' ? paragraph.marginLeft : mark ? 20 + 18 * number(paragraph.level) : 0;
      const indent = typeof paragraph.indent === 'number' ? paragraph.indent : mark ? -Math.min(margin, 20) : 0;
      line.style.marginInlineStart = pointSize(margin);
      line.style.marginInlineEnd = pointSize(number(paragraph.marginRight));
      if (!mark && indent) line.style.textIndent = pointSize(indent);
      const runs = list(paragraph.runs);
      const defaults = obj(paragraph.defaultRunProperties);
      const level = Math.min(8, Math.max(0, number(paragraph.level)));
      numbering.length = Math.min(numbering.length, level + 1);
      let marker = '';
      if (mark && bullet.kind === 'number') {
        const type = text(bullet.type);
        const previous = numbering[level];
        const value = typeof bullet.explicitStart === 'number' ? bullet.explicitStart
          : previous?.type === type ? previous.value + 1 : number(bullet.startAt) || 1;
        numbering[level] = { type, value };
        marker = slideNumberLabel(type, value);
      } else {
        numbering.length = Math.min(numbering.length, level);
        if (mark && bullet.kind === 'character') marker = text(bullet.character);
      }
      if (marker || pictureBullet) {
        const glyph = element('span', 'slide-paragraph-marker', marker);
        if (pictureBullet) {
          const image = element('img');
          image.alt = '';
          image.draggable = false;
          image.style.width = image.style.height = '.8em';
          image.style.objectFit = 'contain';
          glyph.append(image);
          void resourceUrl(pictureBullet).then(url=>{image.src=url}).catch(()=>image.remove());
        }
        if (paragraph.bulletFont) glyph.style.fontFamily = JSON.stringify(text(paragraph.bulletFont));
        glyph.setAttribute('aria-hidden', 'true');
        if (canEditText) glyph.contentEditable = 'false';
        if (indent < 0) {
          glyph.style.insetInlineStart = pointSize(indent);
          glyph.style.position = 'absolute';
          const gutter = pointSize(-indent);
          glyph.style.translate = line.dir === 'rtl'
            ? `max(0px, calc(100% + .3em - ${gutter}))`
            : `min(0px, calc(${gutter} - 100% - .3em))`;
        } else {
          if (indent) line.style.textIndent = pointSize(indent);
          glyph.style.marginInlineEnd = '.35em';
        }
        line.append(glyph);
      }
      for (const run of runs) {
        const address = typeof shape.id === 'string' && !obj(shape.locks).noTextEdit ? { shapeId: shape.id, paragraph: index } : undefined;
        const segment = slideRun(run, editable, accessible, address, textFlow.fontSize);
        if (canEditText) {
          tagEditableText(segment, run, textOffset, protectedText);
        } else if (editable && !run.math) {
          segment.dataset.slideTextOffset = String(textOffset);
          segment.dataset.slideTextLength = String(text(run.text).length);
        }
        textOffset += text(run.text).length;
        if (run.fieldType) segment.dataset.slideField = text(run.fieldType);
        if (run.fieldType === 'slidenum') {
          if (typeof item.paperNumber === 'number') segment.textContent = String(item.paperNumber);
          else {
            const index = slides.findIndex(slide => slide.id === (item.notesForSlideId ?? item.id));
            if (index >= 0) segment.textContent = String(index + (number(obj(base.properties).firstSlideNumber) || 1));
          }
        }
        applySlideRunStyle(segment, run, defaults, textFlow.fontSize, slideTypography, resourceUrl);
        line.append(segment);
      }
      if (!runs.length) {
        const value = text(paragraph.text);
        const segment = element('span', '', value || '\u00a0');
        if (editable && value) {
          segment.dataset.slideTextOffset = String(textOffset);
          segment.dataset.slideTextLength = String(value.length);
        }
        line.append(segment);
        textOffset += value.length;
      }
      if (canEditText && runs.every(run => !run.text && !run.math)) {
        line.querySelector('[data-slide-text-offset]')?.append(element('br'));
      }
      matchFixedLineFont(line, paragraph);
      const arrangeTabs = prepareSlideTabs(line, paragraph, pointSize);
      if (arrangeTabs) paragraphTabs.set(line, arrangeTabs);
      lines.push(line);
      textOffset++;
    }
    if (!source.length && shapeText) lines.push(element('div', '', shapeText));
    textBox.replaceChildren(...lines);
    textBox.dispatchEvent(new Event('slide-text-layout'));
  };
  renderShapeText(inlineParagraphs);
  if (canEditText && !shapeText && !protectedText) {
    // An empty text body on a drawing still accepts a caret at offset 0.
    // Only placeholders and explicit text boxes invite text entry on canvas.
    textBox.dataset.slideEmptyText = textPlaceholder ? local(['单击填写占位文字', 'Click to fill the placeholder'])
      : shape.textBox === true ? local(['单击输入文字', 'Click to add text']) : '';
    if (textPlaceholder) node.setAttribute('aria-label', text(shape.name) || local(['文字占位符', 'Text placeholder']));
  }
  if (textBox.childNodes.length || canEditText) node.append(textBox);

  function paintArt() {
    const wordArt = slideWordArt(body, layout, paragraphs, rect, format => {
      const sample = element('span');
      const family = text(format.resolvedFontFamily ?? format.fontFamily ?? format.typeface) || 'Arial';
      paintSlideTypeface(sample, family, slideTypography);
      return sample.style.fontFamily;
    }, color(obj(obj(item.theme).colors).dk1) || '#111111', resourceUrl, () => {
      textBox.style.opacity = '0';
      textBox.style.pointerEvents = 'none';
      textBox.setAttribute('aria-hidden', 'true');
    }, selectable && !placement ? editingSignal : undefined);
    if (wordArt) {
      if (!accessible) wordArt.setAttribute('aria-hidden', 'true');
      node.append(wordArt);
    }
    mountSlideTextScene(node, wordArt ?? textBox, layout, number(rect.height) / 12700, pointSize);
    return wordArt;
  }

  function attachLayout() {
    if (textBox.parentElement === node) {
      let indicator: HTMLElement | undefined;
      const showClipping = documentSurface ? (clipped: boolean) => {
        if (clipped && !indicator) {
          const label = local(['文本被裁切', 'Text clipped']);
          indicator = element('span', 'slide-text-overflow');
          indicator.title = label;
          indicator.setAttribute('role', 'img');
          indicator.setAttribute('aria-label', label);
          indicator.append(icon('scissors'));
          node.append(indicator);
        }
        if (indicator) indicator.hidden = !clipped;
      } : undefined;
      draftFrame = fitSlideTextBox(textBox, node, layout, textFlow, showClipping, lifetime, paragraphTabs,
        measuredFrame,shapeText);
    }
  }
  return { textBox, paragraphs, selectable, placeholderType, canEditText, shapeText, protectedText,
    inlineParagraphs, textCommand, renderShapeText, paintArt, attachLayout };
}

interface CellBinding {
  table: HTMLTableElement;
  td: HTMLTableCellElement;
  cellId: string;
  tableTextStyle: Fields;
  cellParagraphs: Fields[];
  plain: string;
  canEditCell: boolean;
  protectedCell: boolean;
  renderCell(source: Fields[]): void;
  change(edited: Fields[]): SlideCommand | undefined;
}

export function paintSlideTable(page: SlideTextPage, drawing: Shape & { inheritedFill: Fields },
  bind: (cell: CellBinding) => void) {
  const { base, item, resourceUrl, slideRun, slideTypography, lifetime } = page;
  const { shape, node, pointSize, editable, accessible, inheritedFill } = drawing;
  const tableTabs = new Map<HTMLElement, SlideTabLayout[]>();
  const table = element('table', 'office-slide-table');
  const appearance = slideTableAppearance(base, item, shape, inheritedFill, pointSize, resourceUrl);
  table.dir = appearance.rtl ? 'rtl' : 'ltr';
  const columns = list(shape.columns);
  const rows = list(shape.rows);
  const widths = columns.reduce((sum, column) => sum + number(column.width), 0);
  const heights = rows.reduce((sum, row) => sum + number(row.height), 0);
  const structure = element('colgroup');
  for (const column of columns) {
    const col = element('col');
    if (widths) col.style.width = number(column.width) / widths * 100 + '%';
    structure.append(col);
  }
  table.append(structure);
  for (const [rowIndex, row] of rows.entries()) {
    const tr = element('tr');
    if (heights) tr.style.height = number(row.height) / heights * 100 + '%';
    for (const [columnIndex, cell] of list(row.cells).entries()) {
      if (cell.horizontalMerge || cell.verticalMerge) continue;
      const td = element('td');
      const content = element('div', 'slide-table-cell-content');
      td.colSpan = Math.max(1, number(cell.columnSpan));
      td.rowSpan = Math.max(1, number(cell.rowSpan));
      for (const [side, fallback] of [['Left', 7.2], ['Right', 7.2], ['Top', 3.6], ['Bottom', 3.6]] as const) {
        const points = cell['margin' + side];
        td.style.setProperty('padding-' + side.toLowerCase(), pointSize(typeof points === 'number' ? points : fallback));
      }
      const tableTextStyle = appearance.paintCell(td, rowIndex, columnIndex);
      const paragraphs = list(obj(cell.textBody).paragraphs);
      const plain = paragraphText(paragraphs, cell.text);
      const canEditCell = editable && obj(shape.locks).noTextEdit !== true;
      const protectedCell = slideTextNeedsNativeEdit(paragraphs);
      const cellParagraphs = canEditCell ? slideEditableParagraphs(paragraphs, plain) : paragraphs;
      const renderCell = (source: Fields[]) => {
        const tabs: SlideTabLayout[] = [];
        const lines: HTMLDivElement[] = [];
        let offset = 0;
        for (const paragraph of source) {
          const line = element('div', 'slide-table-paragraph');
          applySlideParagraphStyle(line, paragraph, pointSize);
          const defaults = { ...tableTextStyle, ...obj(paragraph.defaultRunProperties) };
          for (const run of list(paragraph.runs)) {
            const segment = slideRun(run, editable, accessible, undefined, pointSize);
            if (run.fieldType) segment.dataset.slideField = text(run.fieldType);
            if (canEditCell) offset = tagEditableText(segment, run, offset, protectedCell);
            applySlideRunStyle(segment, run, defaults, pointSize, slideTypography, resourceUrl);
            line.append(segment);
          }
          if (!line.textContent) (line.firstElementChild ?? line).append(line.firstElementChild ? element('br') : text(paragraph.text) || element('br'));
          line.style.whiteSpace = 'pre-wrap';
          matchFixedLineFont(line, paragraph);
          const arrangeTabs = prepareSlideTabs(line, paragraph, pointSize);
          if (arrangeTabs) tabs.push(arrangeTabs);
          lines.push(line);
          offset++;
        }
        content.replaceChildren(...(source.length ? lines : [plain]));
        tableTabs.set(td, tabs);
        if (td.isConnected) for (const arrangeTabs of tabs) arrangeTabs();
      };
      renderCell(cellParagraphs);
      const direction = text(cell.textDirection);
      if (direction && direction !== 'horizontal') {
        content.style.writingMode = direction === 'vertical270' || direction === 'mongolianVertical' ? 'vertical-lr' : 'vertical-rl';
        if (direction === 'vertical270') content.style.transform = 'rotate(180deg)';
        if (direction.startsWith('wordArt') || direction === 'eastAsianVertical') content.style.textOrientation = 'upright';
      }
      const valign = text(cell.verticalAlignment);
      if (valign) td.style.verticalAlign = valign;
      if (valign === 'top' || valign === 'bottom') content.style.alignContent = valign === 'top' ? 'start' : 'end';
      const cellId = text(cell.id) || `${shape.id}:cell:${rowIndex}:${columnIndex}`;
      td.dataset.slideCell = cellId;
      td.dataset.slideCellRow = String(rowIndex);
      td.dataset.slideCellColumn = String(columnIndex);
      td.append(content);
      const change = (edited: Fields[]) => slideTextChange(
        { slideId: text(item.id), shapeId: text(shape.id), cellId },
        paragraphs, cellParagraphs, edited, protectedCell);
      bind({ table, td, cellId, tableTextStyle, cellParagraphs, plain, canEditCell, protectedCell, renderCell, change });
      tr.append(td);
    }
    table.append(tr);
  }
  const frame = element('div', 'slide-table-frame');
  frame.append(table);
  appearance.paintFrame(frame);
  const reflection = list(shape.tableEffects).find(effect => effect.type === 'reflection');
  if (reflection) {
    const opacity = Math.max(0, Math.min(100, number(reflection.startOpacity))) / 100;
    const extent = Math.max(0, Math.min(100, number(reflection.endPosition)));
    frame.style.setProperty('-webkit-box-reflect', 'below ' + pointSize(number(reflection.distance)) +
      ' linear-gradient(to top,rgba(0,0,0,' + opacity + ') 0%,transparent ' + extent + '%)');
  }
  node.classList.add('office-slide-table-shape');
  node.append(frame, appearance.borders);
  if ([...tableTabs.values()].some(tabs => tabs.length)) observeSlideTextLayout(table, () => {
    for (const tabs of tableTabs.values()) for (const arrangeTabs of tabs) arrangeTabs();
  }, lifetime);

  function resize({ widths: columnWidths, heights: rowHeights }: { widths: number[]; heights: number[] }) {
    const totalWidth = columnWidths.reduce((sum, value) => sum + value, 0);
    const totalHeight = rowHeights.reduce((sum, value) => sum + value, 0);
    for (const [index, col] of [...structure.children].entries())
      if (col instanceof HTMLTableColElement) col.style.width = itemAt(columnWidths, index) / totalWidth * 100 + '%';
    for (const [index, row] of [...table.rows].entries()) row.style.height = itemAt(rowHeights, index) / totalHeight * 100 + '%';
    appearance.setTracks(columnWidths, rowHeights);
  }
  return { table, resize };
}
