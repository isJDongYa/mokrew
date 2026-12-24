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
import { optionalField, itemAt, isList } from '@mokrew/contracts/field-values';
import type { ImageData } from '../../wordCommandInputs.js';
import type { WordPlacement, StoredAnchor } from '../../wordAnchor.js';
import type { WordAstContext, WordAstView, WordCommand, WordDocumentEditCommand, WordNotesPart, WordPartChanges } from '../../wordTypes.js';
import type { OoxmlDraftEntries, OoxmlXmlDocument, OoxmlXmlElement, OoxmlXmlNode, OoxmlXmlParent } from '@mokrew/document/opc/ooxml/index';
import { setNativeParagraphId } from './wordAttributeNames.js';
import { iconColorChange, iconTheme, photoProperties, vectorProperties } from '../../parser/wordPictureSources.js';
import {gvmlRelationship,removeDrawingExtension} from '../../wordDrawingExtensions.js';
import { activeWordElements, openWordSettingsPart } from './wordDocumentEditor.part04.js';
import {writePictureLink} from './wordHyperlinkEditing.js';
import { changeShapeVisibility } from '../../wordHiddenAppearance.js';
import { wordChartReferenceIssue, selectedChartRelationship, chartExNamespace, chartDrawingLink, editChartDrawing } from '../../wordChartDrawing.js';
import { editChartDrawingOptions, editThemeDrawingOptions } from '../../wordDrawingOptions.js';
import { removeOfficeChartExtension, restoreChartPoint } from '../../wordChartExtensions.js';
import { wordBoolean } from '../../parser/wordSchemaValues.js';
import { chartTrackingRefBased } from '../../parser/wordOfficeFeatures.js';
import { moveChartPointOverrides } from '../../wordChartPointExtensions.js';
import { restoreChartFilter } from '../../wordChartFilters.js';
import { setWordChartOptions } from '../../wordChartOptions.js';
import { docxStage } from '../../diagnostics.js';
import { reusableWordPicture, CHART_PLOT_LOCAL_NAMES, requireWordDrawing, patchChartSeriesName,
  patchChartSeriesValues, validateDrawingText, directDrawingChild, ensureDrawingChild, chartElement,
  setElementText, textNode, textContentInEngine, chartLegendPositionValue, patchDrawingPlacementAttributes,
  patchDrawingExtent, reorderDrawingPlacementChildren, addImageRelationship, ensurePartRelationship,
  relationshipTargetById, partRelationshipById, removePartRelationship, nextWordStoryPartPath,
  ensureWordDocumentSetting, removeWordDocumentSetting, ensureContentTypeOverride, ensureImageContentType,
  ensureWordChild, directWordChild, removeDirectWordChild, wordElement, wordValElement, wordAttribute,
  wordName, attribute, unqualifiedAttribute, wordRelationshipNamespace, ensureIgnorableNamespace,
  ensureNamespace, isWord, insertAfter, removeNode, findParent, findAncestor, descendantElementsByLocalName, decodeImage,
  sanitizeImageName, uniquePartPath, relationshipPartPath, randomWordId, pointsToTwips, numberValue,
  positiveDimension } from './wordDocumentEditor.part09.js';
import { wordPicture } from './wordDrawingFrame.js';
import { wordNodes } from '../../ast/wordNodes.js';
import { wordSvgExtension, wordSvgMime, wordVectorIconBytes } from '../../wordVectorIcon.js';
import { nextDocumentIdentifierBytes } from './wordIdentifiers.js';
import { chartWorkbook, readChartWorkbookValues } from '@mokrew/document/drawing/chart-workbook';
import { CHART_WORKBOOK_TYPE, applyOfficeChartSeriesPaint, createOfficeChartParts } from '@mokrew/document/drawing/chart-creation';
import { sheetColumn, sheetRange } from '@mokrew/document/sheet-layout';
import { resolveRelationshipTarget } from '@mokrew/document/opc/projection/xml';
import * as path from 'node:path';
import { OOXML_NAMESPACE, childOoxmlElements, findOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName,
  setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { resolveOoxmlInternalRelationshipTarget } from '@mokrew/document/opc/ooxml/packageModel';
import { createOoxmlPartLookup } from '@mokrew/document/opc/opc/package';
import { wordPicturePart, writeWordPictureCrop, writeWordPictureGeometry, writeWordPictureStyle } from '../../wordPictures.js';
import { patchWordAnchorOptions, reorderWordDrawingLayer } from './wordAnchorEditing.js';
import { checkDrawingLocks } from './wordShapeGrouping.js';
import { isDrawingLinePreset } from '@mokrew/document/drawing/drawing-line';
import { pairedTextBoxLayout } from '../../compatibility/textBoxLayout.js';
import { setWordShapeText } from './wordTextBoxEditing.js';
import { setWordShapeAdjustment, setWordShapePathPoint, setWordShapeOutline, setWordShapeFill } from './wordShapeAdjustment.js';
import { normalizeWordDocumentGrid } from './wordDocumentGrid.js';
import { checkWordStoryRange, writeWordTextSelectionEdit } from './wordTextSelection.js';
import { formatWordRunRange } from './runFormatting.js';
import { wordTableCellSpan, wordTableRowGrid } from '../../wordTableGrid.js';
import { insertWordBookmark, splitWordChildrenAtOffset } from './wordDocumentEditor.part02.js';
import { protectedComplexFieldBoundary, cloneOoxmlNode, wordVisibleTextLength, findRelatedWordPart, validatedTextOffset,
  containsNode } from './wordDocumentEditor.part03.js';
import {
  ensureWordSettingsPart, requireParagraph, tableRows, ensureStableParagraphIdentifiers,
  wordSettingsContext, writeWordSettingsPart,
} from './wordDocumentEditor.part04.js';
import { splitWordCurrentNodesAtOffset, wordCurrentTextLength, isLowSurrogate, isHighSurrogate, wordVisibleTextValue,
  nextNumericId, createParagraph } from './wordDocumentEditor.part05.js';
import { existingNamespacePrefix, stableNamespacePrefix, createRun, insertWordPropertyChild } from './wordDocumentEditor.part06.js';
import { patchChartExSeriesName, ensureChartExSeriesData, patchChartExDimension, insertBeforeDrawingChildren,
  updateWordLegacyDrawing, removePartIfUnreferenced, getRelationshipId } from './wordDocumentEditor.part08.js';

import { wordMeasure } from '../../parser/wordSchemaValues.js';
import { insertWordSetting } from './wordSettingsOrder.js';
import { wordTableWidthLexical } from './wordTableValues.js';

function tableCellsForExactGridRange(row: OoxmlXmlElement, startColumn: number, endColumn: number, columns: number): OoxmlXmlElement[] {
    const shape = wordTableRowGrid(row, columns);
    const selected: OoxmlXmlElement[] = [];
    let cursor = shape.before;
    for (const cell of shape.cells) {
        const end = cursor + tableCellGridSpan(cell) - 1;
        if (end >= startColumn && cursor <= endColumn)
            selected.push(cell);
        cursor = end + 1;
    }
    if (selected.length === 0)
        throw new Error('DOCX table merge range contains no cells');
    const first = tableCellAtGridColumn(row, startColumn, columns);
    const last = tableCellAtGridColumn(row, endColumn, columns);
    if (!first || !last || first.start !== startColumn || last.end !== endColumn) {
        throw new Error('DOCX table merge range must align with existing cell boundaries');
    }
    return selected;
}

function tableCellAtGridColumn(row: OoxmlXmlElement | undefined, column: number, columns: number | undefined): Readonly<{ row: OoxmlXmlElement; cell: OoxmlXmlElement; start: number; end: number }> | undefined {
    if (!row) return undefined;
    const shape = wordTableRowGrid(row, columns);
    let cursor = shape.before;
    for (const cell of shape.cells) {
        const end = cursor + tableCellGridSpan(cell) - 1;
        if (column >= cursor && column <= end)
            return { row, cell, start: cursor, end };
        cursor = end + 1;
    }
    return undefined;
}

function setTableCellVerticalMerge(context: WordAstView, cell: OoxmlXmlElement, value: 'restart' | 'continue' | undefined): void {
    const properties = ensureWordChild(context, cell, 'tcPr', 0);
    const previous = directWordChild(properties, 'vMerge');
    if (!value) removeDirectWordChild(properties, 'vMerge');
    else if (previous) setOoxmlAttribute(previous, wordName(context, 'val'), value === 'restart' ? 'restart' : undefined);
    else insertWordPropertyChild(context, properties, wordElement(context, 'vMerge', value === 'restart' ? [wordAttribute(context, 'val', 'restart')] : []));
}

function tableCellVerticalMerge(cell: OoxmlXmlElement): string {
    const properties = childOoxmlElements(cell).find((element) => isWord(element, 'tcPr'));
    const merge = properties && childOoxmlElements(properties).find((element) => isWord(element, 'vMerge'));
    if (!merge)
        return 'none';
    return getOoxmlAttribute(merge, merge.name.namespaceUri, 'val') ?? 'continue';
}

function ensureWordTableGrid(context: WordAstView, table: OoxmlXmlElement): OoxmlXmlElement {
    const existing = childOoxmlElements(table).find((element) => isWord(element, 'tblGrid'));
    const declared = existing && childOoxmlElements(existing).filter(column => isWord(column, 'gridCol')).length;
    const columns = Math.max(1, ...tableRows(table)
        .map(row => tableRowGridColumnCount(row, declared || undefined)));
    const additions = Array.from({ length: Math.max(0, columns - (declared ?? 0)) },
        () => wordElement(context, 'gridCol', [wordAttribute(context, 'w', '2400')]));
    if (existing) {
        const change = existing.children.findIndex(child => child.kind === 'element' && isWord(child, 'tblGridChange'));
        existing.children.splice(change === -1 ? existing.children.length : change, 0, ...additions);
        return existing;
    }
    const grid = wordElement(context, 'tblGrid', [], additions);
    const propertiesIndex = table.children.findIndex((node) => node.kind === 'element' && isWord(node, 'tblPr'));
    table.children.splice(propertiesIndex >= 0 ? propertiesIndex + 1 : 0, 0, grid);
    return grid;
}

function tableRowGridColumnCount(row: OoxmlXmlElement, columns: number | undefined): number {
    const shape = wordTableRowGrid(row, columns);
    return shape.before + shape.occupied + shape.after;
}

function tableCellGridSpan(cell: OoxmlXmlElement): number {
    return wordTableCellSpan(cell);
}

function setTableCellGridSpan(context: WordAstView, cell: OoxmlXmlElement, span: number): void {
    const properties = ensureWordChild(context, cell, 'tcPr', 0);
    const previous = directWordChild(properties, 'gridSpan');
    if (span <= 1) removeDirectWordChild(properties, 'gridSpan');
    else if (previous) setOoxmlAttribute(previous, wordName(context, 'val'), String(span));
    else insertWordPropertyChild(context, properties, wordValElement(context, 'gridSpan', String(span)));
}

// Insert inside a wrapper only when both neighbours belong to it. At
// either end the new band is a sibling and keeps its own metadata.
export function insertWordTableMember(parent: OoxmlXmlElement, members: readonly OoxmlXmlElement[], index: number, node: OoxmlXmlElement) {
    const path = (member: OoxmlXmlElement) => {
        const chain: OoxmlXmlElement[] = [];
        while (member !== parent) {
            chain.unshift(member);
            const ancestor = findParent(parent, member);
            if (!ancestor) throw new Error('DOCX table member is detached');
            member = ancestor;
        }
        return chain;
    };
    const before = index === 0 ? [] : path(itemAt(members, index - 1));
    const after = index === members.length ? [] : path(itemAt(members, index));
    let owner = parent;
    while (before[0] && before[0] === after[0]) {
        owner = before[0];
        before.shift();
        after.shift();
    }
    const at = after.length ? owner.children.indexOf(itemAt(after, 0))
        : before.length ? owner.children.indexOf(itemAt(before, 0)) + 1 : owner.children.length;
    owner.children.splice(at, 0, node);
}

function insertWordTableCellAtGridColumn(context: WordAstContext, row: OoxmlXmlElement, columnIndex: number, width: string, columns: number): OoxmlXmlElement | undefined {
    const shape = wordTableRowGrid(row, columns);
    if (columnIndex < shape.before || columnIndex > shape.before + shape.occupied && shape.after > 0) {
        const side = columnIndex < shape.before ? 'Before' : 'After';
        changeWordRowGap(context, row, side, (side === 'Before' ? shape.before : shape.after) + 1, Number(width));
        return undefined;
    }
    let gridCursor = shape.before;
    for (const cell of shape.cells) {
        const span = tableCellGridSpan(cell);
        if (columnIndex > gridCursor && columnIndex < gridCursor + span) {
            setTableCellGridSpan(context, cell, span + 1);
            offsetWordCellWidth(context, cell, Number(width));
            return undefined;
        }
        if (columnIndex === gridCursor) {
            const inserted = createTableCell(context, width);
            insertWordTableMember(row, shape.cells, shape.cells.indexOf(cell), inserted);
            return inserted;
        }
        gridCursor += span;
    }
    const inserted = createTableCell(context, width);
    insertWordTableMember(row, shape.cells, shape.cells.length, inserted);
    return inserted;
}

// Only inspect material that is actually leaving the table. A vertical
// merge start can move into its successor and must keep all of its anchors.
export function collectWordTableRemoval(context: WordAstView, node: OoxmlXmlElement, preserved = new Set<OoxmlXmlElement>()) {
    collectWordRemoval(context, node, 'table', preserved);
}

// Repeated items and table members must not strand a field, comment or bookmark.
export function collectWordRemoval(context: WordAstView, node: OoxmlXmlElement | undefined, boundary: string, preserved = new Set<OoxmlXmlElement>()) {
    if (!context.partChanges || !node) return;
    let depth = 0;
    const walk = (current: OoxmlXmlNode) => {
        if (current.kind !== 'element' || preserved.has(current)) return;
        if (current.name.namespaceUri === context.wordNamespace) {
            const key = current.name.localName;
            const attr = (name: string) => getOoxmlAttribute(current, context.wordNamespace, name);
            if (key === 'lock' && ['contentLocked','sdtContentLocked','sdtLocked'].includes(attr('val') ?? '')) {
                throw new Error('DOCX content control is locked');
            }
            if (key === 'fldChar') {
                const type = attr('fldCharType');
                if (type === 'begin') depth++;
                else if (type === 'end') depth--;
                else if (type === 'separate' && !depth) throw new Error(`A field crosses the deleted ${boundary} boundary`);
                if (depth < 0) throw new Error(`A field crosses the deleted ${boundary} boundary`);
            }
            if (key === 'bookmarkStart' || key === 'bookmarkEnd') {
                const id = attr('id');
                if (!id) throw new Error(`Missing DOCX ${boundary} bookmark identifier`);
                const bookmarks = context.removedBookmarks ??= new Map<string,{start:number; end:number}>();
                const markers = bookmarks.get(id) ?? { start: 0, end: 0 };
                markers[key === 'bookmarkStart' ? 'start' : 'end']++;
                bookmarks.set(id, markers);
            }
            if (key === 'commentReference' || key === 'commentRangeStart' || key === 'commentRangeEnd') {
                const id = attr('id');
                if (!id) throw new Error(`Missing DOCX ${boundary} comment identifier`);
                const comments = context.removedComments ??= new Map<string,{start:number; end:number; reference:number}>();
                const markers = comments.get(id) ?? { start: 0, end: 0, reference: 0 };
                markers[key === 'commentReference' ? 'reference' : key === 'commentRangeStart' ? 'start' : 'end']++;
                comments.set(id, markers);
            }
        }
        for (const child of current.children) walk(child);
    };
    walk(node);
    if (depth) throw new Error(`A field crosses the deleted ${boundary} boundary`);
}

function deleteWordTableCellAtGridColumn(context: WordAstView, row: OoxmlXmlElement, columnIndex: number, width: string, columns: number): void {
    const shape = wordTableRowGrid(row, columns);
    if (columnIndex < shape.before || columnIndex >= shape.before + shape.occupied && shape.after > 0) {
        const side = columnIndex < shape.before ? 'Before' : 'After';
        changeWordRowGap(context, row, side, (side === 'Before' ? shape.before : shape.after) - 1, -Number(width));
        return;
    }
    let gridCursor = shape.before;
    for (const cell of shape.cells) {
        const span = tableCellGridSpan(cell);
        if (columnIndex >= gridCursor && columnIndex < gridCursor + span) {
            if (span > 1) {
                setTableCellGridSpan(context, cell, span - 1);
                offsetWordCellWidth(context, cell, -Number(width));
            } else {
                if (shape.cells.length === 1) throw new Error('Deleting this DOCX column would leave a row without cells');
                collectWordTableRemoval(context, cell);
                removeNode(row, cell);
            }
            return;
        }
        gridCursor += span;
    }
}

export function changeWordRowGap(context: WordAstView, row: OoxmlXmlElement, side: string, count: number, delta: number) {
    const property = ensureWordChild(context, row, 'trPr', directWordChild(row, 'tblPrEx') ? 1 : 0);
    const gap = 'grid' + side;
    const width = 'w' + side;
    const existing = directWordChild(property, gap);
    const preferred = directWordChild(property, width);
    if (!count) {
        removeDirectWordChild(property, gap);
        removeDirectWordChild(property, width);
        return;
    }
    if (existing) setOoxmlAttribute(existing, wordName(context, 'val'), String(count));
    else insertWordPropertyChild(context, property, wordValElement(context, gap, String(count)));
    offsetWordGridWidth(context, preferred, delta);
}

function offsetWordCellWidth(context: WordAstView, cell: OoxmlXmlParent, delta: number) {
    offsetWordGridWidth(context, directWordChild(directWordChild(cell, 'tcPr') ?? cell, 'tcW'), delta);
}

function offsetWordGridWidth(context: Pick<WordAstContext,'wordNamespace'|'wordPrefix'>, element: OoxmlXmlElement | undefined, delta: number) {
    if (!element || !Number.isFinite(delta) || getOoxmlAttribute(element, context.wordNamespace, 'type') !== 'dxa') return;
    const points = wordMeasure(getOoxmlAttribute(element, context.wordNamespace, 'w'), 20, { signed: false });
    if (points !== undefined) setOoxmlAttribute(element, wordName(context, 'w'), wordTableWidthLexical(
        context.wordNamespace, 'dxa', Math.max(0, Math.round(points * 20 + delta)),
    ));
}

function createTableCell(context: WordAstContext, width: string, paragraphId?: string, run = {text:''}): OoxmlXmlElement {
    const cell = wordElement(context, 'tc', [], [
        wordElement(context, 'tcPr', [], [
            wordElement(context, 'tcW', [
                wordAttribute(context, 'w', wordTableWidthLexical(context.wordNamespace, 'dxa', width)),
                wordAttribute(context, 'type', 'dxa'),
            ]),
        ]),
        createParagraph(context, [run], undefined, paragraphId),
    ]);
    setOoxmlAttribute(
        cell,
        ooxmlName('mkid', 'id', OOXML_NAMESPACE.mokrewWordIdentifiers),
        nextDocumentIdentifierBytes(16).toString('hex'),
    );
    return cell;
}

function validatedStructureIndex(value: number, length: number, allowEnd: boolean, name: string): number {
    const maximum = allowEnd ? length : length - 1;
    if (!Number.isSafeInteger(value) || value < 0 || value > maximum) {
        throw new TypeError(`DOCX ${name} must be an integer between 0 and ${maximum}`);
    }
    return value;
}

function createPageBreak(context: WordAstContext): OoxmlXmlElement {
    const paragraph = createParagraph(context, []);
    paragraph.children.push(wordElement(context, 'r', [], [
        wordElement(context, 'br', [wordAttribute(context, 'type', 'page')]),
    ]));
    return paragraph;
}

function insertBodyBlock(context: WordAstContext, afterParagraphId: string | undefined, block: OoxmlXmlElement, before = false): void {
    if (afterParagraphId) {
        const paragraph = requireParagraph(context, afterParagraphId);
        if (before) {
            const index = context.body.children.indexOf(paragraph);
            if (index < 0) throw new Error('Select a body paragraph to insert the block before');
            context.body.children.splice(index, 0, block);
        } else insertAfter(context.root, paragraph, block);
        return;
    }
    const sectionIndex = context.body.children.findIndex((node) => node.kind === 'element' && isWord(node, 'sectPr'));
    context.body.children.splice(sectionIndex >= 0 ? sectionIndex : context.body.children.length, 0, block);
}

function bodySectionProperties(context: WordAstContext) {
    return childOoxmlElements(context.body).flatMap(node => {
        if (isWord(node, 'sectPr')) return [node];
        const properties = isWord(node, 'p') && directWordChild(node, 'pPr');
        const section = properties && directWordChild(properties, 'sectPr');
        return section ? [section] : [];
    });
}

function patchSectionLayout(context: WordAstContext, command: Extract<WordDocumentEditCommand, { kind: 'word.setSectionLayout' }>): void {
    const sections = bodySectionProperties(context);
    let section = command.sectionId === undefined
        ? sections.at(-1)
        : sections[validatedWordSectionIndex(command.sectionId, sections.length)];
    if (!section) {
        if (command.sectionId !== undefined && !(sections.length === 0 && command.sectionId === 'word:section:0')) {
            throw new Error(`DOCX section does not exist: ${command.sectionId}`);
        }
        section = wordElement(context, 'sectPr');
        context.body.children.push(section);
    }
    if (command.textDirection !== undefined) {
        if (!['lrTb','tbRl','tbRlV','btLr','tbLrV','lrTbV'].includes(command.textDirection)) throw new Error('Invalid DOCX section text direction');
        let flow = directWordChild(section,'textDirection');
        if (!flow) {
            flow = wordElement(context,'textDirection');
            insertWordPropertyChild(context,section,flow);
        }
        setOoxmlAttribute(flow,wordName(context,'val'),command.textDirection);
    }
    if (command.noteNumbering !== undefined) {
        const {noteType,position,format,start,restart} = command.noteNumbering;
        const foot = noteType === 'footnote';
        if (!foot && noteType !== 'endnote' || !Number.isInteger(start) || start < 1 || start > 32767
            || !(foot ? ['pageBottom','beneathText'] : ['sectEnd','docEnd']).includes(position)
            || !['decimal','lowerRoman','upperRoman','lowerLetter','upperLetter','decimalZero','decimalEnclosedCircle','decimalFullWidth','numberInDash'].includes(format)
            || !['continuous','eachSect'].includes(restart) && !(foot && restart === 'eachPage')) throw new Error('Invalid DOCX note settings');
        const key = noteType + 'Pr';
        let properties = directWordChild(section,key);
        if (!properties) {
            properties = wordElement(context,key);
            insertWordPropertyChild(context, section, properties);
        }
        const values = {pos:position,numFmt:format,numStart:start,numRestart:restart};
        const entries = Object.entries(values).map(([name,val])=>wordElement(context,name,[wordAttribute(context,'val',String(val))]));
        properties.children = [...entries,...properties.children.filter(node=>node.kind !== 'element' ||
            !Object.keys(values).some(name=>isWord(node,name)))];
    }
    if (command.pageWidth !== undefined || command.pageHeight !== undefined || command.orientation !== undefined) {
        let pageSize = directWordChild(section, 'pgSz');
        if (!pageSize) {
            pageSize = wordElement(context, 'pgSz');
            insertWordPropertyChild(context, section, pageSize);
        }
        let width = numberValue(getOoxmlAttribute(pageSize, context.wordNamespace, 'w')) ?? 11906;
        let height = numberValue(getOoxmlAttribute(pageSize, context.wordNamespace, 'h')) ?? 16838;
        if (command.pageWidth !== undefined)
            width = pointsToTwips(validatedPageLength(command.pageWidth, 'width'));
        if (command.pageHeight !== undefined)
            height = pointsToTwips(validatedPageLength(command.pageHeight, 'height'));
        if (command.orientation === 'landscape' && width < height)
            [width, height] = [height, width];
        if (command.orientation === 'portrait' && width > height)
            [width, height] = [height, width];
        setOoxmlAttribute(pageSize, wordName(context, 'w'), String(width));
        setOoxmlAttribute(pageSize, wordName(context, 'h'), String(height));
        if (command.orientation !== undefined)
            setOoxmlAttribute(pageSize, wordName(context, 'orient'), command.orientation);
    }
    if (command.margins) {
        const margins = ensureWordChild(context, section, 'pgMar');
        for (const side of ['top', 'right', 'bottom', 'left'] as const) {
            const value = command.margins[side];
            if (value !== undefined)
                setOoxmlAttribute(margins, wordName(context, side), String(pointsToTwips(validatedPageLength(value, `${side} margin`))));
        }
    }
    if (command.gutter !== undefined || command.headerDistance !== undefined || command.footerDistance !== undefined) {
        const margins = ensureWordChild(context, section, 'pgMar');
        if (command.gutter !== undefined)
            setOoxmlAttribute(margins, wordName(context, 'gutter'), String(pointsToTwips(validatedPageLength(command.gutter, 'gutter'))));
        if (command.headerDistance !== undefined)
            setOoxmlAttribute(margins, wordName(context, 'header'), String(pointsToTwips(validatedPageLength(command.headerDistance, 'headerDistance'))));
        if (command.footerDistance !== undefined)
            setOoxmlAttribute(margins, wordName(context, 'footer'), String(pointsToTwips(validatedPageLength(command.footerDistance, 'footerDistance'))));
    }
    if (command.columns) {
        let columns = directWordChild(section, 'cols');
        if (!columns) {
            columns = wordElement(context, 'cols');
            insertWordPropertyChild(context, section, columns);
        }
        if (!Number.isSafeInteger(command.columns.count) || command.columns.count < 1 || command.columns.count > 45) {
            throw new TypeError('DOCX section column count must be an integer between 1 and 45');
        }
        setOoxmlAttribute(columns, wordName(context, 'num'), String(command.columns.count));
        setOoxmlAttribute(columns, wordName(context, 'space'), String(pointsToTwips(validatedPageLength(command.columns.spacing, 'column spacing'))));
        setOoxmlAttribute(columns, wordName(context, 'sep'), command.columns.separator ? '1' : '0');
        const items = command.columns.items;
        setOoxmlAttribute(columns, wordName(context, 'equalWidth'), items ? '0' : undefined);
        columns.children = columns.children.filter((node) => node.kind !== 'element' || !isWord(node, 'col'));
        if (items) {
            if (!isList(items) || items.length !== command.columns.count) throw new TypeError('DOCX column widths must match the column count');
            for (const { width, spacing } of items) {
                if (width <= 0) throw new TypeError('DOCX column width must be positive');
                columns.children.push(wordElement(context, 'col', [
                    wordAttribute(context, 'w', String(pointsToTwips(validatedPageLength(width, 'column width')))),
                    ...(spacing === undefined ? [] : [wordAttribute(context, 'space', String(pointsToTwips(validatedPageLength(spacing, 'column spacing'))))]),
                ]));
            }
        }
    }
    if (command.grid === null) {
        const grid = directWordChild(section, 'docGrid');
        if (grid) removeNode(section, grid);
    } else if (command.grid !== undefined) {
        const value = normalizeWordDocumentGrid(command.grid);
        const manuscript = value.manuscript;
        if (manuscript) ensureIgnorableNamespace(context.root, 'mkid', OOXML_NAMESPACE.mokrewWordIdentifiers);
        const grid = ensureWordChild(context, section, 'docGrid');
        for (const key of ['rows','columns','color','previousOrientation','previousDirection'] as const) {
            const attr = ooxmlName('mkid', 'manuscript_' + key, OOXML_NAMESPACE.mokrewWordIdentifiers);
            setOoxmlAttribute(grid, attr, manuscript ? String(manuscript[key]) : undefined);
        }
        setOoxmlAttribute(grid, wordName(context, 'type'), value.type);
        setOoxmlAttribute(grid, wordName(context, 'linePitch'), value.linePitch === undefined ? undefined : String(pointsToTwips(value.linePitch)));
        setOoxmlAttribute(grid, wordName(context, 'charSpace'), value.characterSpace === undefined ? undefined : String(value.characterSpace));
    }
    if (command.sectionStart !== undefined) {
        const sectionType = ensureWordChild(context, section, 'type');
        setOoxmlAttribute(sectionType, wordName(context, 'val'), command.sectionStart);
    }
    for (const [key, tag, attr] of [
        ['pageNumberFormat','pgNumType','fmt'],
        ['pageChapterStyle','pgNumType','chapStyle'],
        ['pageChapterSeparator','pgNumType','chapSep'],
        ['verticalAlignment','vAlign','val'],
    ] as const) {
        if (command[key] === undefined) continue;
        let node = directWordChild(section, tag);
        if (!node && command[key] !== null) {
            node = wordElement(context, tag);
            insertWordPropertyChild(context, section, node);
        }
        if (node) {
            setOoxmlAttribute(node, wordName(context, attr), command[key] == null ? undefined : String(command[key]));
            if (!node.attributes.length && !node.children.length) removeNode(section, node);
        }
    }
    if (command.pageNumberStart !== undefined) {
        let numbering = directWordChild(section, 'pgNumType');
        const start = command.pageNumberStart;
        if (start === null) {
            if (numbering) {
                setOoxmlAttribute(numbering, wordName(context, 'start'), undefined);
                if (!numbering.attributes.length) removeNode(section, numbering);
            }
        } else {
            if (!Number.isSafeInteger(start) || start < 0 || start > 2_147_483_647) {
                throw new TypeError('DOCX starting page number must be a non-negative 32-bit integer');
            }
            if (!numbering) {
                numbering = wordElement(context, 'pgNumType');
                insertWordPropertyChild(context, section, numbering);
            }
            setOoxmlAttribute(numbering, wordName(context, 'start'), String(start));
        }
    }
}

function insertWordSectionBreak(context: WordAstContext, command: WordCommand<'word.insertSectionBreak'>): void {
    const paragraphId = command.paragraphId ?? command.afterParagraphId;
    if (paragraphId === undefined) throw new Error('A DOCX section break requires a paragraph');
    let paragraph = requireParagraph(context, paragraphId);
    let bodyIndex = context.body.children.indexOf(paragraph);
    if (bodyIndex < 0)
        throw new Error('DOCX section breaks require a body paragraph');
    if (command.offset !== undefined) {
        paragraph = sectionBreakAtWordCaret(context, paragraph, bodyIndex, command.offset);
        bodyIndex = context.body.children.indexOf(paragraph);
    }
    const properties = ensureWordChild(context, paragraph, 'pPr', 0);
    if (directWordChild(properties, 'sectPr')) {
        throw new Error(`DOCX paragraph already ends a section: ${paragraphId}`);
    }
    const followingSection = context.body.children.slice(bodyIndex + 1).find((node): node is OoxmlXmlElement => {
        if (node.kind !== 'element')
            return false;
        if (isWord(node, 'sectPr'))
            return true;
        return isWord(node, 'p') && Boolean(directWordChild(directWordChild(node, 'pPr') ?? node, 'sectPr'));
    });
    const source = followingSection && isWord(followingSection, 'sectPr')
        ? followingSection
        : followingSection && directWordChild(directWordChild(followingSection, 'pPr') ?? followingSection, 'sectPr');
    const section = source
        ? cloneOoxmlNode(source)
        : wordElement(context, 'sectPr');
    removeDirectWordChild(section, 'sectPrChange');
    const revision = directWordChild(properties, 'pPrChange');
    properties.children.splice(revision ? properties.children.indexOf(revision) : properties.children.length, 0, section);
    const nextSection = source ?? ensureWordChild(context, context.body, 'sectPr');
    const insertBlank = command.blankOrientation !== undefined;
    // The preceding section owns the original references, including when
    // it becomes the first blank sheet. Link the following section and any
    // blank cloned from it by inheritance so unlinking forks the story.
    for (const name of ['headerReference','footerReference']) {
        for (const ref of directWordChildrenInEngine(nextSection,name)) removeNode(nextSection,ref);
    }
    const originalFirst = bodyIndex === context.body.children.findIndex(node=>node.kind==='element' && !isWord(node,'sectPr'));
    const initialBlank = insertBlank && originalFirst && command.offset === 0;
    const followingBlocks = context.body.children.slice(bodyIndex+1).filter(node=>node.kind==='element'&&!isWord(node,'sectPr'));
    const finalBlank = insertBlank && followingBlocks.length===1 && command.atDocumentEnd;
    let type = directWordChild(nextSection, 'type');
    if (!type) {
        type = wordElement(context, 'type');
        insertWordPropertyChild(context, nextSection, type);
    }
    setOoxmlAttribute(type, wordName(context, 'val'), command.sectionStart);
    const numbering = directWordChild(nextSection, 'pgNumType');
    if (numbering) {
        setOoxmlAttribute(numbering, wordName(context, 'start'), undefined);
        if (!numbering.attributes.length) removeNode(nextSection, numbering);
    }
    if (insertBlank) {
        let blank = initialBlank ? section : nextSection;
        if (!initialBlank && !finalBlank) {
            blank = cloneOoxmlNode(nextSection);
            removeDirectWordChild(blank,'sectPrChange');
            const page = createParagraph(context,[]);
            ensureWordChild(context,page,'pPr',0).children.push(blank);
            context.body.children.splice(bodyIndex+1,0,page);
        }
        const index = bodySectionProperties(context).indexOf(blank);
        if (index<0) throw new Error('Blank DOCX section could not be located');
        patchSectionLayout(context,{kind:'word.setSectionLayout',sectionId:'word:section:'+index,orientation:command.blankOrientation});
    }
}

function sectionBreakAtWordCaret(context: WordAstContext, paragraph: OoxmlXmlElement, bodyIndex: number, offset: number) {
    const properties = directWordChild(paragraph, 'pPr');
    const contents = paragraph.children.filter(child => child !== properties);
    const length = contents.reduce((total, child: OoxmlXmlNode) => total + wordCurrentTextLength(child), 0);
    validatedTextOffset(offset, length, 'section break offset');
    const atEnd = offset === length;
    const nextBlock = context.body.children.slice(bodyIndex + 1).some(node => node.kind === 'element' && !isWord(node, 'sectPr'));
    if (atEnd && (nextBlock || properties && directWordChild(properties, 'sectPr'))) return paragraph;

    ensureStableParagraphIdentifiers(context);
    const added = createParagraph(context, []);
    added.attributes.push(...paragraph.attributes.filter(({ name }) =>
        !(name.namespaceUri === OOXML_NAMESPACE.word2010 && ['paraId', 'textId'].includes(name.localName))
        && !(name.namespaceUri === OOXML_NAMESPACE.mokrewWordIdentifiers && name.localName === 'id')).map(({ name, value }) => ({ name, value })));
    const addedProperties = properties ? cloneOoxmlNode(properties) : undefined;
    if (addedProperties) {
        removeDirectWordChild(addedProperties, 'pPrChange');
        added.children.push(addedProperties);
    }
    if (atEnd || offset === 0) {
        if (addedProperties) removeDirectWordChild(addedProperties, 'sectPr');
        context.body.children.splice(bodyIndex + (atEnd ? 1 : 0), 0, added);
        return atEnd ? paragraph : added;
    }
    const fieldBoundary = protectedComplexFieldBoundary(context, contents, offset, wordCurrentTextLength);
    const split = fieldBoundary === undefined ? splitWordCurrentNodesAtOffset(context, contents, offset)
        : { before: contents.slice(0, fieldBoundary), after: contents.slice(fieldBoundary) };
    if (properties) removeDirectWordChild(properties, 'sectPr');
    paragraph.children = properties ? [properties, ...split.before] : split.before;
    added.children.push(...split.after);
    context.body.children.splice(bodyIndex + 1, 0, added);
    return paragraph;
}

// A range can enclose all removed blocks without either marker being inside.
// Check the open ranges at both edges in the main story before touching it.
export function assertWordBlockRemoval(body: Pick<OoxmlXmlElement,'children'>, start: number, end: number, target: string) {
    const anchors = new Set<string>();
    let depth = 0;
    const crosses = () => { throw new Error('A range crosses the ' + target + ' boundary'); };
    const inspect = (node: OoxmlXmlNode | undefined, removing: boolean) => {
        if (node?.kind !== 'element') return;
        const { localName: name, namespaceUri } = node.name;
        if (isWord(node, name)) {
            if (removing && (name === 'lock' || name === 'permStart' || name === 'permEnd')) {
                throw new Error('Cannot remove protected content with a ' + target);
            }
            if (/^(bookmark|commentRange|moveFromRange|moveToRange|perm)(Start|End)$/u.test(name)) {
                const key = name.replace(/(Start|End)$/u, '') + ':' + getOoxmlAttribute(node, namespaceUri, 'id');
                if (name.endsWith('Start')) anchors.add(key);
                else if (!anchors.delete(key) && removing) crosses();
            }
            if (name === 'fldChar') {
                const type = getOoxmlAttribute(node, namespaceUri, 'fldCharType');
                if (type === 'begin') depth++;
                if (type === 'end') {
                    if (depth) depth--;
                    else if (removing) crosses();
                }
            }
            if (!removing && name === 'txbxContent') return;
        }
        for (const child of node.children) inspect(child, removing);
    };
    for (let i = 0; i < start; i++) inspect(body.children[i], false);
    if (anchors.size || depth) crosses();
    for (let i = start; i <= end; i++) inspect(body.children[i], true);
    if (anchors.size || depth) crosses();
}

// Removing a section is distinct from removing its trailing break. Keep
// the previous layout and the following section's own start/numbering.
function deleteSectionContent(context: WordAstContext, sections: OoxmlXmlElement[], index: number) {
    if (index <= 0 || index >= sections.length) throw new Error('Cannot delete the first DOCX section');
    const body = context.body;
    const previous = itemAt(sections, index - 1);
    const boundaryIndex = (section: OoxmlXmlNode) => {
        if (body.children.includes(section)) return body.children.indexOf(section);
        const properties = findParent(context.root, section);
        const paragraph = properties && findParent(context.root, properties);
        if (!paragraph || !isWord(paragraph, 'p')) return -1;
        return body.children.indexOf(paragraph);
    };
    const start = boundaryIndex(previous) + 1;
    const end = boundaryIndex(itemAt(sections, index));
    if (start < 1 || end < start) throw new Error('The section is not a contiguous range of body blocks');
    const removed = body.children.slice(start, end + 1);
    assertWordBlockRemoval(body, start, end, 'section');
    const next = sections[index + 1];
    if (next) {
        // The next section may have inherited a variant from the one being
        // removed. Materialize only that reference, not a fresh story part.
        for (const name of ['headerReference', 'footerReference']) {
            const type = (node: OoxmlXmlElement) => getOoxmlAttribute(node, context.wordNamespace, 'type');
            const existing = new Set(directWordChildrenInEngine(next, name).map(type));
            for (const ref of directWordChildrenInEngine(itemAt(sections, index), name)) {
                if (!existing.has(type(ref))) insertWordPropertyChild(context, next, cloneOoxmlNode(ref));
            }
        }
        body.children.splice(start, removed.length);
    } else {
        const properties = findParent(context.root, previous);
        if (!properties) throw new Error('DOCX section no longer has a parent');
        removeNode(properties, previous);
        if (!properties.attributes.length && !properties.children.length) removeNode(context.root, properties);
        body.children.splice(start, removed.length, previous);
    }
}

function deleteWordSectionBreak(context: WordAstContext, sectionId: string, wholeSection = false): void {
    const sections = context.body.children.flatMap(node => {
        if (node.kind !== 'element') return [];
        if (isWord(node, 'sectPr')) return [node];
        const pPr = isWord(node, 'p') ? directWordChild(node, 'pPr') : undefined;
        const section = pPr && directWordChild(pPr, 'sectPr');
        return section ? [section] : [];
    });
    const last = sections.at(-1);
    if (!last || !context.body.children.includes(last)) {
        sections.push(ensureWordChild(context, context.body, 'sectPr'));
    }
    const index = validatedWordSectionIndex(sectionId, sections.length);
    if (wholeSection) return deleteSectionContent(context, sections, index);
    if (index >= sections.length - 1)
        throw new Error('The final DOCX section properties cannot be deleted');
    const section = sections[index];
    if (!section)
        throw new Error(`DOCX section does not exist: ${sectionId}`);
    const properties = findParent(context.root, section);
    if (!properties || !isWord(properties, 'pPr')) {
        throw new Error(`DOCX section is not terminated by a removable break: ${sectionId}`);
    }
    removeNode(properties, section);
    if (properties.children.length === 0 && properties.attributes.length === 0) {
        removeNode(context.root, properties);
    }
    const followingSection = itemAt(sections, index + 1);
    removeDirectWordChild(followingSection, 'type');
    const previousType = directWordChild(section, 'type');
    if (previousType) insertWordPropertyChild(context, followingSection, cloneOoxmlNode(previousType));
    for (const name of ['headerReference', 'footerReference']) {
        const existing = new Set(directWordChildrenInEngine(followingSection, name).map(node => getOoxmlAttribute(node, context.wordNamespace, 'type')));
        for (const story of directWordChildrenInEngine(section, name)) {
            if (!existing.has(getOoxmlAttribute(story, context.wordNamespace, 'type'))) {
                insertWordPropertyChild(context, followingSection, cloneOoxmlNode(story));
            }
        }
    }
}

function setWordHeaderFooter(documentPartPath: string, context: WordAstContext, command: Extract<WordDocumentEditCommand, { kind: 'word.setHeaderFooter' }>): void {
    if (typeof command.text !== 'string' || command.text.length > 100_000)
        throw new TypeError('DOCX header or footer text must not exceed 100,000 characters');
    const { partChanges } = context;
    let sections = bodySectionProperties(context);
    if (sections.length === 0) {
        ensureWordChild(context, context.body, 'sectPr');
        sections = bodySectionProperties(context);
    }
    const section = sections[validatedWordSectionIndex(command.sectionId, sections.length)];
    if (!section)
        throw new Error(`DOCX section does not exist: ${command.sectionId}`);
    const reference = wordHeaderFooterReference(section, context, command);
    let partPath: string | undefined = wordHeaderFooterTarget(documentPartPath, partChanges, reference, command.story);
    if (!partPath) {
        partPath = nextWordStoryPartPath(partChanges, documentPartPath, command.story);
        const relationshipNamespace = wordRelationshipNamespace(context);
        const relationshipId = ensurePartRelationship(partChanges, documentPartPath, relationshipNamespace + '/' + command.story,
            path.posix.relative(path.posix.dirname(documentPartPath), partPath), undefined);
        const prefix = existingNamespacePrefix(context.root, relationshipNamespace)
            ?? (getOoxmlAttribute(context.root, OOXML_NAMESPACE.xmlns, 'r') ? stableNamespacePrefix(relationshipNamespace) : 'r');
        ensureNamespace(context.root, prefix, relationshipNamespace);
        const name = ooxmlName(prefix, 'id', relationshipNamespace);
        if (reference) {
            setOoxmlAttribute(reference, name, relationshipId);
        } else {
            const node = wordElement(context, command.story + 'Reference', [wordAttribute(context, 'type', command.type), attribute(name, relationshipId)]);
            section.children.splice(wordStoryReferenceInsertionIndex(section, command.story), 0, node);
        }
    }
    const storyRoot = wordElement(context, command.story === 'header' ? 'hdr' : 'ftr');
    ensureNamespace(storyRoot, context.wordPrefix, context.wordNamespace);
    const paragraphChildren: OoxmlXmlNode[] = [];
    if (command.alignment) {
        paragraphChildren.push(wordElement(context, 'pPr', [], [
            wordElement(context, 'jc', [wordAttribute(context, 'val', command.alignment)]),
        ]));
    }
    if (command.text)
        paragraphChildren.push(createRun(context, { text: command.text }));
    if (command.pageNumber) {
        paragraphChildren.push(wordPageNumberField(context, 'PAGE'));
        if (command.pageNumber === 'pageOfPages') {
            paragraphChildren.push(createRun(context, { text: ' / ' }));
            paragraphChildren.push(wordPageNumberField(context, 'NUMPAGES'));
        }
    }
    storyRoot.children.push(wordElement(context, 'p', [], paragraphChildren));
    partChanges.write(partPath, { kind: 'document', children: [storyRoot] });
    ensureContentTypeOverride(partChanges, `/${partPath}`, `application/vnd.openxmlformats-officedocument.wordprocessingml.${command.story}+xml`);
    if (command.type === 'first' && !directWordChild(section, 'titlePg')) {
        insertWordPropertyChild(context, section, wordElement(context, 'titlePg'));
    }
    if (command.type === 'even')
        ensureWordDocumentSetting(documentPartPath, context, 'evenAndOddHeaders');
}

function wordPageNumberField(context: WordAstContext, instruction: 'PAGE' | 'NUMPAGES'): OoxmlXmlElement {
    return wordElement(context, 'fldSimple', [
        wordAttribute(context, 'instr', ` ${instruction} `),
    ], [createRun(context, { text: '1' })]);
}

function deleteWordHeaderFooter(documentPartPath: string, context: WordAstContext, command: Extract<WordDocumentEditCommand, { kind: 'word.deleteHeaderFooter' }>): void {
    const sections = bodySectionProperties(context);
    const section = sections[validatedWordSectionIndex(command.sectionId, sections.length)];
    if (!section)
        throw new Error(`DOCX section does not exist: ${command.sectionId}`);
    const reference = wordHeaderFooterReference(section, context, command);
    if (!reference)
        throw new Error(`DOCX ${command.story} ${command.type} story does not exist in ${command.sectionId}`);
    const relationshipId = getRelationshipId(reference);
    const partPath = wordHeaderFooterTarget(documentPartPath, context.partChanges, reference, command.story);
    removeNode(section, reference);
    const relationshipStillReferenced = relationshipId !== undefined
        && findOoxmlElements(context.document, context.wordNamespace, 'headerReference')
            .concat(findOoxmlElements(context.document, context.wordNamespace, 'footerReference'))
            .some((element) => getRelationshipId(element) === relationshipId);
    if (partPath && relationshipId !== undefined && !relationshipStillReferenced) {
        removePartRelationship(context.partChanges, documentPartPath, relationshipId);
        removePartIfUnreferenced(context.partChanges, partPath);
    }
    if (command.type === 'first' && !childOoxmlElements(section).some((element) => ((isWord(element, 'headerReference') || isWord(element, 'footerReference'))
        && getOoxmlAttribute(element, context.wordNamespace, 'type') === 'first')))
        removeDirectWordChild(section, 'titlePg');
    if (command.type === 'even' && !findOoxmlElements(context.document, context.wordNamespace, 'headerReference')
        .concat(findOoxmlElements(context.document, context.wordNamespace, 'footerReference'))
        .some((element) => getOoxmlAttribute(element, context.wordNamespace, 'type') === 'even')) {
        removeWordDocumentSetting(documentPartPath, context, 'evenAndOddHeaders');
    }
}

function wordHeaderFooterReference(section: OoxmlXmlElement, context: WordAstContext, { story, type }: {story:string; type:string}) {
    if (!['header', 'footer'].includes(story) || !['default', 'first', 'even'].includes(type)) {
        throw new TypeError('Invalid DOCX header or footer variant');
    }
    return childOoxmlElements(section).find(element => isWord(element, story + 'Reference')
        && (getOoxmlAttribute(element, context.wordNamespace, 'type') ?? 'default') === type);
}

function wordHeaderFooterTarget(documentPartPath: string, partChanges: WordPartChanges, reference: OoxmlXmlElement | undefined, story: string) {
    const id = reference && getRelationshipId(reference);
    const relation = id ? partRelationshipById(partChanges, documentPartPath, id, false) : undefined;
    if (!relation?.type.endsWith('/' + story)) return undefined;
    const target = resolveOoxmlInternalRelationshipTarget(documentPartPath, relation.target);
    return createOoxmlPartLookup(partChanges)(target) ?? target;
}

function wordStoryReferenceInsertionIndex(section: OoxmlXmlElement, story: 'header' | 'footer'): number {
    if (story === 'header') {
        const firstFooter = section.children.findIndex((node) => (node.kind === 'element' && isWord(node, 'footerReference')));
        if (firstFooter >= 0)
            return firstFooter;
    }
    const firstNonStoryReference = section.children.findIndex((node) => (node.kind === 'element'
        && !isWord(node, 'headerReference')
        && !isWord(node, 'footerReference')));
    return firstNonStoryReference >= 0 ? firstNonStoryReference : section.children.length;
}

function insertWordNote(documentPartPath: string, context: WordAstContext, command: Extract<WordDocumentEditCommand, { kind: 'word.insertNote' }>): void {
    const text = command.text === '' ? '' : validatedWordNoteText(command.text);
    const paragraph = requireParagraph(context, command.paragraphId);
    const offset = validatedTextOffset(command.offset, wordVisibleTextLength(paragraph), 'offset');
    const notes = ensureWordNotesPart(documentPartPath, context, command.noteType);
    const usedIds = directWordChildrenInEngine(notes.root, command.noteType)
        .map((note) => Number(getOoxmlAttribute(note, context.wordNamespace, 'id')))
        .filter((id) => Number.isSafeInteger(id) && id > 0);
    const noteId = command.noteId ?? String(usedIds.reduce((largest, value) => Math.max(largest, value), 0) + 1);
    if (typeof noteId !== 'string' || !/^[1-9]\d*$/u.test(noteId) || Number(noteId) > 2_147_483_647 || usedIds.includes(Number(noteId))) {
        throw new Error('DOCX note identity is invalid or already in use');
    }
    const story = notePartContext(context, notes.root);
    const mark = command.brackets && command.customMark ? '['+command.customMark+']' : command.customMark ?? '';
    const brackets=command.brackets===true && !mark;
    if (typeof mark !== 'string' || [...mark].length > 10 || /[\s\p{Cc}]/u.test(mark)) throw new Error('Invalid DOCX custom note mark');
    notes.root.children.push(createWordNoteElement(story, command.noteType, noteId, text, mark, brackets));
    const reference = wordElement(context, `${command.noteType}Reference`, [wordAttribute(context, 'id', noteId)]);
    const referenceRun = wordElement(context, 'r', [], [reference]);
    const properties = wordElement(context, 'rPr', [], [
        wordElement(context, 'rStyle', [wordAttribute(context, 'val', command.noteType === 'footnote' ? 'FootnoteReference' : 'EndnoteReference')]),
    ]);
    if (mark) {
        reference.attributes.push(wordAttribute(context,'customMarkFollows','1'));
        referenceRun.children.push(...createRun(context,{text:mark}).children.filter(node=>node.kind==='element' && isWord(node,'t')));
    }
    if (brackets) {
        referenceRun.children.unshift(wordElement(context,'t',[],[textNode('[')]));
        referenceRun.children.push(wordElement(context,'t',[],[textNode(']')]));
    }
    referenceRun.children.unshift(properties);
    const split = splitWordChildrenAtOffset(context, paragraph.children, offset);
    paragraph.children = [...split.before, referenceRun, ...split.after];
    writeWordNotePart(context, notes);
}

function relocateNoteReference(context: WordAstContext, command: WordCommand<'word.updateNote'>) {
    const refs = findOoxmlElements(context.document,context.wordNamespace,command.noteType+'Reference')
        .filter(node=>getOoxmlAttribute(node,context.wordNamespace,'id')===command.noteId);
    if (!command.moveTo || !command.fromParagraphId) throw new Error('Invalid DOCX note reference location');
    const source = requireParagraph(context,command.fromParagraphId);
    const target = requireParagraph(context,command.moveTo.paragraphId);
    const ref = refs[0];
    const run = ref && findParent(context.root,ref);
    if (refs.length !== 1 || !run || !isWord(run,'r') || !source.children.includes(run))
        throw new Error('DOCX note has an ambiguous or compound reference');
    // Keep the native reference and its visible mark together. Do not move
    // other text, fields or drawings which happen to share the reference run.
    const content = childOoxmlElements(run).filter(child=>!isWord(child,'rPr'));
    const marked = getOoxmlAttribute(ref,context.wordNamespace,'customMarkFollows');
    const custom = ['1','true','on'].includes(marked ?? '');
    const visible = custom && content.length === 2 && content[0] === ref && isWord(itemAt(content, 1),'t')
        && wordVisibleTextValue(itemAt(content, 1)).length > 0;
    const bracketed = !marked && content.length === 3 && content[1] === ref
        && isWord(itemAt(content, 0),'t') && wordVisibleTextValue(itemAt(content, 0)) === '['
        && isWord(itemAt(content, 2),'t') && wordVisibleTextValue(itemAt(content, 2)) === ']';
    if (!visible && !bracketed && (custom || content.length !== 1 || content[0] !== ref))
        throw new Error('DOCX note has an ambiguous or compound reference');
    const offset = validatedTextOffset(command.moveTo.offset,wordVisibleTextLength(target),'offset');
    const simple = (node: OoxmlXmlElement) => isWord(node,'r') && childOoxmlElements(node).every(child =>
        ['rPr','t','br','tab','cr','footnoteReference','endnoteReference'].some(name=>isWord(child,name)));
    if (childOoxmlElements(target).some(node=>!isWord(node,'pPr') && !simple(node)))
        throw new Error('Cannot move the note reference across protected inline objects');
    removeNode(source,run);
    const split = splitWordChildrenAtOffset(context,target.children,offset);
    target.children = [...split.before,run,...split.after];
}

function updateWordNote(entries: OoxmlDraftEntries, documentPartPath: string, context: WordAstContext, command: Extract<WordDocumentEditCommand, { kind: 'word.updateNote' | 'word.editNoteRange' }>): void {
    const notes = openWordNotesPart(documentPartPath, context, command.noteType);
    if (!notes)
        throw new Error(`DOCX ${command.noteType} part does not exist`);
    const note = requireWordNote(notes.root, context, command.noteType, command.noteId);
    if (command.kind === 'word.updateNote' && command.moveTo !== undefined) {
        relocateNoteReference(context,command);
        return;
    }
    const story = { ...notePartContext(context, notes.root), document: notes.document, partPath: notes.partPath, body: note };
    if (command.kind === 'word.editNoteRange') {
        const paragraph = Number.isSafeInteger(command.paragraph) && directWordChildrenInEngine(note, 'p')[command.paragraph];
        if (!paragraph) throw new Error('The Word note paragraph no longer exists');
        if (command.format) {
            if (!formatWordRunRange(story, paragraph, command, false)) return;
        } else {
            const kind = command.split ? 'word.splitAtSelection' : 'word.editTextSelection';
            checkWordStoryRange(paragraph, command.startOffset, command.endOffset);
            const previous = wordVisibleTextLength(paragraph);
            writeWordTextSelectionEdit(story, { expectedLength: previous, ...command, kind }, paragraph);
            if (command.attached !== undefined) {
                if (command.split || !isList(command.runs) || !isList(command.attached) || command.attached.length > 1000)
                    throw new TypeError('Invalid DOCX note clipboard objects');
                const end = command.endOffset + wordVisibleTextLength(paragraph) - previous;
                const position = (offset: number) => Number.isSafeInteger(offset) && offset >= command.startOffset && offset <= end;
                const reserved = [context.root];
                const other = openWordNotesPart(documentPartPath, context, command.noteType === 'footnote' ? 'endnote' : 'footnote');
                if (other) reserved.push(other.root);
                let encoded = 0;
                for (const item of command.attached) {
                    if (item.kind === 'word.insertBookmark' && position(item.startOffset) && position(item.endOffset)
                        && item.startOffset <= item.endOffset && item.startParagraphId === command.paragraphId && item.endParagraphId === command.paragraphId) {
                        insertWordBookmark(story, {name: item.name, startOffset: item.startOffset, endOffset: item.endOffset}, paragraph, reserved);
                    } else if (item.kind === 'word.insertImage' && position(item.offset) && item.paragraphId === command.paragraphId
                        && typeof item.base64 === 'string' && (encoded += item.base64.length) <= 14_000_000) {
                        const { fileName, mimeType, base64, width, height, alt } = item;
                        const image = addWordImage(entries, notes.partPath, story, { ...optionalField('fileName', fileName), mimeType, base64, ...optionalField('width', width), ...optionalField('height', height), ...optionalField('alt', alt) });
                        placeInlineImage(story, paragraph, item.offset, image);
                    } else throw new Error('DOCX note clipboard object is outside the pasted text');
                }
            }
        }
    } else {
        const reference=findOoxmlElements(context.document,context.wordNamespace,command.noteType+'Reference')
            .find(node=>getOoxmlAttribute(node,context.wordNamespace,'id')===command.noteId);
        const run=reference && findParent(context.root,reference);
        const custom=run && directWordChild(run,'t');
        const mark=custom && ['1','true','on'].includes(getOoxmlAttribute(reference,context.wordNamespace,'customMarkFollows') ?? '')
            ? textContentInEngine(custom) : '';
        note.children = createWordNoteElement(story, command.noteType, command.noteId, validatedWordNoteText(command.text),
            mark,run && bracketedNoteRun(run,reference)).children;
    }
    writeWordNotePart(context, notes);
}

function updateWordNoteSpecialStory(documentPartPath: string, context: WordAstContext, command: Extract<WordDocumentEditCommand, { kind: 'word.updateNoteSpecialStory' }>): void {
    if (command.noteType !== 'footnote' && command.noteType !== 'endnote') {
        throw new TypeError('DOCX special note story type must be footnote or endnote');
    }
    if (command.storyKind !== 'separator'
        && command.storyKind !== 'continuation-separator'
        && command.storyKind !== 'continuation-notice') {
        throw new TypeError('DOCX special note story kind is invalid');
    }
    if (typeof command.text !== 'string' || command.text.length > 100_000) {
        throw new TypeError('DOCX special note story text must not exceed 100,000 characters');
    }
    const notes = ensureWordNotesPart(documentPartPath, context, command.noteType);
    const storyContext = notePartContext(context, notes.root);
    const ooxmlType = command.storyKind === 'separator'
        ? 'separator'
        : command.storyKind === 'continuation-separator'
            ? 'continuationSeparator'
            : 'continuationNotice';
    let story = directWordChildrenInEngine(notes.root, command.noteType).find((candidate) => (getOoxmlAttribute(candidate, context.wordNamespace, 'type') === ooxmlType));
    if (!story) {
        const usedIds = new Set(directWordChildrenInEngine(notes.root, command.noteType)
            .map((candidate) => getOoxmlAttribute(candidate, context.wordNamespace, 'id'))
            .filter((id) => Boolean(id)));
        const preferredId = command.storyKind === 'separator'
            ? -1
            : command.storyKind === 'continuation-separator' ? 0 : -2;
        const id = nextWordSpecialNoteId(usedIds, preferredId);
        story = createWordSpecialNote(storyContext, command.noteType, id, ooxmlType, command.text);
        notes.root.children.push(story);
    }
    else {
        // Change only authored label text. Keep custom rule runs, paragraph
        // properties, the special note ID, and producer-specific attributes.
        const paragraphs = directWordChildrenInEngine(story,'p');
        const runs = paragraphs.flatMap(p => directWordChildrenInEngine(p,'r'));
        const editable = (node: OoxmlXmlNode): node is OoxmlXmlElement => node.kind==='element' && (isWord(node,'t') || isWord(node,'br') || isWord(node,'tab'));
        const replacement = command.text ? createRun(storyContext,{text:command.text}) : undefined;
        const pieces = replacement?.children.filter(editable) ?? [];
        let replaced = false;
        for (const run of runs) {
            if (!run.children.some(editable)) continue;
            run.children = run.children.flatMap<OoxmlXmlNode>(node => {
                if (!editable(node)) return [node];
                if (replaced) return [];
                replaced = true;
                return pieces;
            });
        }
        if (!replaced && replacement) {
            const target = paragraphs[0] ?? wordElement(storyContext,'p');
            if (!paragraphs.length) story.children.push(target);
            target.children.push(replacement);
        }
    }
    ensureWordSpecialNoteSettings(documentPartPath, context, command.noteType, notes.root);
    writeWordNotePart(context, notes);
}

function nextWordSpecialNoteId(used: ReadonlySet<string | undefined>, preferred: number): string {
    let candidate = preferred;
    while (used.has(String(candidate)))
        candidate -= 1;
    return String(candidate);
}

function bracketedNoteRun(run: OoxmlXmlElement, reference: OoxmlXmlElement) {
    const children=childOoxmlElements(run).filter(node=>!isWord(node,'rPr'));
    return children.length===3 && children[1]===reference && isWord(itemAt(children, 0),'t') && isWord(itemAt(children, 2),'t')
        && textContentInEngine(itemAt(children, 0))==='[' && textContentInEngine(itemAt(children, 2))===']';
}

function deleteWordNote(documentPartPath: string, context: WordAstContext, command: Extract<WordDocumentEditCommand, { kind: 'word.deleteNote' }>): void {
    const notes = openWordNotesPart(documentPartPath, context, command.noteType);
    if (!notes)
        throw new Error(`DOCX ${command.noteType} part does not exist`);
    const note = requireWordNote(notes.root, context, command.noteType, command.noteId);
    removeNode(notes.root, note);
    const referenceName = `${command.noteType}Reference`;
    const references = findOoxmlElements(context.document, context.wordNamespace, referenceName)
        .filter((reference) => getOoxmlAttribute(reference, context.wordNamespace, 'id') === command.noteId);
    if (references.length === 0)
        throw new Error(`DOCX ${command.noteType} reference does not exist: ${command.noteId}`);
    for (const reference of references) {
        const run = findParent(context.root, reference);
        if (run && bracketedNoteRun(run,reference)) {
            removeNode(context.root,run);
            continue;
        }
        if (run && ['1','true','on'].includes(getOoxmlAttribute(reference, context.wordNamespace,'customMarkFollows') ?? '')) {
            const next = run.children.slice(run.children.indexOf(reference)+1).find(node=>node.kind==='element');
            if (next && isWord(next,'t')) removeNode(run,next);
        }
        removeNode(context.root, reference);
        if (run && isWord(run, 'r') && run.children.every(child => child.kind === 'element' && isWord(child, 'rPr')))
            removeNode(context.root, run);
    }
    writeWordNotePart(context, notes);
}

function openWordNotesPart(documentPartPath: string, context: WordAstContext, noteType: 'footnote' | 'endnote'): WordNotesPart | undefined {
    const plural = `${noteType}s`;
    const suffix = new RegExp(`/${plural}$`, 'u');
    const standardPath = path.posix.join(path.posix.dirname(documentPartPath), `${plural}.xml`);
    const partPath = findRelatedWordPart(context.partChanges, documentPartPath, suffix)
        ?? (context.partChanges.has(standardPath) ? standardPath : undefined);
    if (!partPath)
        return undefined;
    const document = context.partChanges.read(partPath);
    const root = document.children.find((node): node is OoxmlXmlElement => node.kind === 'element'
        && node.name.namespaceUri === context.wordNamespace
        && node.name.localName === plural);
    if (!root)
        throw new Error(`DOCX ${plural} root is missing: ${partPath}`);
    return { partPath, document, root };
}

export function writeWordNotePart(context: WordAstContext, { partPath, document }: Pick<WordNotesPart,'partPath'|'document'>) {
    context.partChanges.write(partPath, document);
}

function notePartContext(context: WordAstContext, root: OoxmlXmlElement) {
    const prefix = root.name.prefix || existingNamespacePrefix(root, context.wordNamespace) || stableNamespacePrefix(context.wordNamespace);
    ensureNamespace(root, prefix, context.wordNamespace);
    return { ...context, root, wordPrefix: prefix };
}

function ensureWordNotesPart(documentPartPath: string, context: WordAstContext, noteType: 'footnote' | 'endnote'): WordNotesPart {
    const existing = openWordNotesPart(documentPartPath, context, noteType);
    if (existing) {
        ensureWordSpecialNoteSettings(documentPartPath, context, noteType, existing.root);
        return existing;
    }
    const plural = `${noteType}s`;
    const partPath = path.posix.join(path.posix.dirname(documentPartPath), `${plural}.xml`);
    const root = wordElement(context, plural);
    ensureNamespace(root, context.wordPrefix, context.wordNamespace);
    const document: OoxmlXmlDocument = { kind: 'document', children: [root] };
    root.children.push(createWordSpecialNote(context, noteType, '-1', 'separator'), createWordSpecialNote(context, noteType, '0', 'continuationSeparator'));
    const relationshipBase = context.wordNamespace === OOXML_NAMESPACE.strictWordprocessingml
        ? 'http://purl.oclc.org/ooxml/officeDocument/relationships'
        : 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    ensurePartRelationship(context.partChanges, documentPartPath, `${relationshipBase}/${plural}`, path.posix.relative(path.posix.dirname(documentPartPath), partPath), undefined);
    ensureContentTypeOverride(context.partChanges, `/${partPath}`, `application/vnd.openxmlformats-officedocument.wordprocessingml.${plural}+xml`);
    ensureWordSpecialNoteSettings(documentPartPath, context, noteType, root);
    return { partPath, document, root };
}

function ensureWordSpecialNoteSettings(documentPartPath: string, context: WordAstContext, noteType: 'footnote' | 'endnote', notesRoot: OoxmlXmlElement): void {
    const specialIds = directWordChildrenInEngine(notesRoot, noteType).flatMap((note) => {
        const type = getOoxmlAttribute(note, context.wordNamespace, 'type') ?? 'normal';
        const id = getOoxmlAttribute(note, context.wordNamespace, 'id');
        return id && (type === 'separator' || type === 'continuationSeparator' || type === 'continuationNotice')
            ? [id]
            : [];
    });
    if (specialIds.length === 0)
        return;
    const settings = ensureWordSettingsPart(documentPartPath, context);
    let properties = directWordChild(settings.root, `${noteType}Pr`);
    const settingsContext = wordSettingsContext(context, settings.root);
    if (!properties) {
        properties = wordElement(settingsContext, `${noteType}Pr`);
        insertWordSetting(settings.root, properties);
    }
    const referencedIds = new Set(directWordChildrenInEngine(properties, noteType)
        .map((reference) => getOoxmlAttribute(reference, context.wordNamespace, 'id'))
        .filter((id) => Boolean(id)));
    for (const id of specialIds) {
        if (referencedIds.has(id))
            continue;
        properties.children.push(wordElement(settingsContext, noteType, [wordAttribute(settingsContext, 'id', id)]));
        referencedIds.add(id);
    }
    writeWordSettingsPart(context, settings);
}

function createWordNoteElement(context: WordAstContext, noteType: 'footnote' | 'endnote', id: string, text: string, mark = '', brackets = false): OoxmlXmlElement {
    const referenceStyle = noteType === 'footnote' ? 'FootnoteReference' : 'EndnoteReference';
    const textStyle = noteType === 'footnote' ? 'FootnoteText' : 'EndnoteText';
    return wordElement(context, noteType, [wordAttribute(context, 'id', id)], [
        wordElement(context, 'p', [], [
            wordElement(context, 'pPr', [], [wordElement(context, 'pStyle', [wordAttribute(context, 'val', textStyle)])]),
            wordElement(context, 'r', [], [
                wordElement(context, 'rPr', [], [wordElement(context, 'rStyle', [wordAttribute(context, 'val', referenceStyle)])]),
                ...(brackets?[wordElement(context,'t',[],[textNode('[')])]:[]),
                ...(mark ? createRun(context,{text:mark}).children.filter(node=>node.kind==='element' && isWord(node,'t')) : [wordElement(context, `${noteType}Ref`)]),
                ...(brackets?[wordElement(context,'t',[],[textNode(']')])]:[]),
            ]),
            wordElement(context, 'r', [], [wordElement(context, 'tab')]),
            createRun(context, { text }),
        ]),
    ]);
}

function createWordSpecialNote(context: WordAstContext, noteType: 'footnote' | 'endnote', id: string, specialType: 'separator' | 'continuationSeparator' | 'continuationNotice', text = ''): OoxmlXmlElement {
    return wordElement(context, noteType, [
        wordAttribute(context, 'id', id),
        wordAttribute(context, 'type', specialType),
    ], [
        wordElement(context, 'p', [], [
            ...(specialType === 'continuationNotice' ? [] : [
                wordElement(context, 'r', [], [wordElement(context, specialType)]),
            ]),
            ...(text ? [createRun(context, { text })] : []),
        ]),
    ]);
}

function requireWordNote(root: OoxmlXmlElement, context: WordAstContext, noteType: 'footnote' | 'endnote', noteId: string): OoxmlXmlElement {
    if (typeof noteId !== 'string' || !/^(?:0|[1-9]\d*)$/u.test(noteId))
        throw new TypeError(`Invalid DOCX ${noteType} id: ${noteId}`);
    const note = directWordChildrenInEngine(root, noteType).find((candidate) => (getOoxmlAttribute(candidate, context.wordNamespace, 'id') === noteId
        && !['separator', 'continuationSeparator', 'continuationNotice'].includes(getOoxmlAttribute(candidate, context.wordNamespace, 'type') ?? 'normal')));
    if (!note)
        throw new Error(`DOCX ${noteType} does not exist: ${noteId}`);
    return note;
}

function directWordChildrenInEngine(parent: OoxmlXmlElement, localName: string): OoxmlXmlElement[] {
    return childOoxmlElements(parent).filter((child) => isWord(child, localName));
}

function validatedWordNoteText(text: string | undefined): string {
    if (!text?.trim() || text.length > 100_000) {
        throw new TypeError('DOCX note text must contain between 1 and 100,000 characters');
    }
    return text;
}

function validatedWordSectionIndex(sectionId: string, length: number): number {
    const match = /^word:section:(\d+)$/u.exec(sectionId);
    if (!match)
        throw new TypeError(`Invalid DOCX section id: ${sectionId}`);
    if (length === 0 && match[1] === '0')
        return 0;
    return validatedStructureIndex(Number(match[1]), length, false, 'sectionId');
}

function validatedPageLength(value: number, name: string): number {
    if (!Number.isFinite(value) || value < 0 || value > 2_000) {
        throw new TypeError(`DOCX page ${name} must be between 0 and 2000 points`);
    }
    return value;
}

function installVectorSource(entries: OoxmlDraftEntries, documentPartPath: string, context: WordAstContext, command: ImageData, blip: OoxmlXmlElement | undefined, prefix: string) {
    const relationshipNamespace=wordRelationshipNamespace(context);
    if (!blip) throw new Error('Expected DOCX picture source for SVG replacement');
    const drawingNamespace=blip.name.namespaceUri;
    const svg = wordVectorIconBytes(command.svgBase64);
    const raster = Buffer.from(command.base64, 'base64');
    if (command.mimeType !== 'image/png' || raster.length < 33
        || !raster.subarray(0, 8).equals(Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]))
        || raster.toString('ascii', 12, 16) !== 'IHDR' || !raster.readUInt32BE(16) || !raster.readUInt32BE(20)) {
        throw new TypeError('A DOCX vector icon requires a PNG compatibility picture');
    }
    const directory = path.posix.dirname(documentPartPath);
    const mediaDirectory = path.posix.join(directory, 'media');
    let svgPart = reusableWordPicture(entries, mediaDirectory, wordSvgMime, svg, context.partChanges);
    if (!svgPart) {
        svgPart = uniquePartPath(entries, mediaDirectory, sanitizeImageName(command.fileName, 'svg'));
        entries.set(svgPart, svg);
        ensureContentTypeOverride(context.partChanges, '/' + svgPart, wordSvgMime);
    }
    const id = addImageRelationship(context.partChanges, documentPartPath, path.posix.relative(directory, svgPart), context.wordNamespace);
    const svgBlip = ooxmlElement(ooxmlName('asvg', 'svgBlip', OOXML_NAMESPACE.drawingSvg), [
        { name: ooxmlName('xmlns', 'asvg', OOXML_NAMESPACE.xmlns), value: OOXML_NAMESPACE.drawingSvg },
        { name: ooxmlName(prefix, 'embed', relationshipNamespace), value: id },
    ]);
    let list=childOoxmlElements(blip).find(child=>child.name.namespaceUri===drawingNamespace&&child.name.localName==='extLst');
    if(!list) {
        list=ooxmlElement(ooxmlName(blip.name.prefix,'extLst',drawingNamespace),[],[]);
        blip.children.push(list);
    }
    if(command.vectorTheme!==undefined) {
        const theme=iconTheme(command.vectorTheme?.name,command.vectorTheme?.color);
        if(!theme||childOoxmlElements(blip,drawingNamespace,'clrChange').length)
            throw new TypeError('Cannot apply a DOCX icon theme color');
        const name=(tag: string)=>ooxmlName(blip.name.prefix,tag,drawingNamespace);
        const endpoint=(tag: string,kind: string,value: string)=>ooxmlElement(name(tag),[],[
            ooxmlElement(name(kind),[{name:ooxmlName('','val',''),value}],[]),
        ]);
        blip.children.splice(blip.children.indexOf(list),0,ooxmlElement(name('clrChange'),[],[
            endpoint('clrFrom','srgbClr',theme.color.slice(1)),endpoint('clrTo','schemeClr',theme.name),
        ]));
    }
    list.children.push(ooxmlElement(ooxmlName(blip.name.prefix,'ext',drawingNamespace),[
        {name:ooxmlName('','uri',''),value:wordSvgExtension},
    ],[svgBlip]));
}

export function addWordImagePart(entries: OoxmlDraftEntries, documentPartPath: string, context: WordAstContext, command: ImageData) {
    const bytes = decodeImage(command.base64);
    if (!['image/png', 'image/jpeg', 'image/gif'].includes(command.mimeType)) {
        throw new TypeError('DOCX picture must be PNG, JPEG or GIF');
    }
    const extension = command.mimeType === 'image/png' ? 'png' : command.mimeType === 'image/jpeg' ? 'jpg' : 'gif';
    const requestedName = sanitizeImageName(command.fileName, extension);
    const mediaDirectory = path.posix.join(path.posix.dirname(documentPartPath), 'media');
    let partPath = reusableWordPicture(entries, mediaDirectory, command.mimeType, bytes, context.partChanges);
    if (!partPath) {
        partPath = uniquePartPath(entries, mediaDirectory, requestedName);
        entries.set(partPath, bytes);
        ensureImageContentType(context.partChanges, extension, command.mimeType, partPath);
    }
    const relationshipId = addImageRelationship(context.partChanges, documentPartPath, path.posix.relative(path.posix.dirname(documentPartPath), partPath),
        context.wordNamespace);
    return { relationshipId, requestedName };
}

export function placeInlineImage(context: WordAstContext, paragraph: OoxmlXmlElement, position: number, image: OoxmlXmlElement) {
    const offset = validatedTextOffset(position, wordVisibleTextLength(paragraph), 'offset');
    const text = wordVisibleTextValue(paragraph);
    if (isHighSurrogate(text.charCodeAt(offset - 1)) && isLowSurrogate(text.charCodeAt(offset)))
        throw new RangeError('DOCX image insertion offset must be between complete characters');
    const { before, after } = splitWordChildrenAtOffset(context, paragraph.children, offset);
    const run = directWordChild(image, 'r');
    if (!run) throw new Error('Missing DOCX image run');
    if (context.wordPrefix !== 'w') ensureNamespace(run, 'w', context.wordNamespace);
    paragraph.children = [...before, run, ...after];
}

function addWordImage(entries: OoxmlDraftEntries, documentPartPath: string, context: WordAstContext, command: Omit<Extract<WordDocumentEditCommand, { kind: 'word.insertImage' }>, 'kind'>): OoxmlXmlElement {
    const { relationshipId, requestedName } = addWordImagePart(entries, documentPartPath, context, command);
    const strict = context.wordNamespace === OOXML_NAMESPACE.strictWordprocessingml;
    const relationshipNamespace = wordRelationshipNamespace(context);
    const wordDrawingNamespace = strict
        ? OOXML_NAMESPACE.strictWordprocessingDrawing
        : OOXML_NAMESPACE.wordprocessingDrawing;
    const drawingNamespace = strict
        ? OOXML_NAMESPACE.strictDrawingml
        : OOXML_NAMESPACE.drawingml;
    const pictureNamespace = strict
        ? OOXML_NAMESPACE.strictPicture
        : OOXML_NAMESPACE.picture;
    ensureNamespace(context.root, 'r', relationshipNamespace);
    ensureNamespace(context.root, 'wp', wordDrawingNamespace);
    ensureNamespace(context.root, 'a', drawingNamespace);
    ensureNamespace(context.root, 'pic', pictureNamespace);
    const width = positiveDimension(command.width, 320);
    const height = positiveDimension(command.height, 180);
    const cx = Math.round(width * 12_700);
    const cy = Math.round(height * 12_700);
    const occupied = new Set(descendantElementsByLocalName(context.root, 'docPr')
        .map(node => getOoxmlAttribute(node, undefined, 'id')));
    let docPrId = Number.parseInt(nextDocumentIdentifierBytes(3).toString('hex'), 16) || 1;
    while (occupied.has(String(docPrId))) docPrId++;
    docxStage('object-allocated','image');
    const drawingName = command.svgBase64 === undefined ? requestedName : sanitizeImageName(command.fileName, 'svg');
    const { node, declarations } = wordNodes({ w:context.wordNamespace, r:relationshipNamespace,
        wp:wordDrawingNamespace, a:drawingNamespace, pic:pictureNamespace });
    const drawing = wordPicture(node, command, pictureNamespace, relationshipId, docPrId, drawingName, cx, cy, command.alt ?? drawingName);
    if (command.crop || command.pictureStyle || command.lockAspect!==undefined || command.flipH!==undefined || command.flipV!==undefined || command.cropShape || command.rotation!==undefined) {
        const target=wordPicturePart(childOoxmlElements(drawing)[0]);
        if (!target) throw new Error('The inserted image is missing its DrawingML picture');
        if (command.crop) writeWordPictureCrop(target,command.crop);
        if (command.pictureStyle) writeWordPictureStyle(target,command.pictureStyle);
        writeWordPictureGeometry(target,command);
        if (command.rotation!==undefined) {
            if (!Number.isFinite(command.rotation)||Math.abs(command.rotation)>360) throw new RangeError('Invalid DOCX picture rotation');
            const transform=itemAt(descendantElementsByLocalName(target.picture,'xfrm'), 0);
            setOoxmlAttribute(transform,ooxmlName('','rot',''),String(Math.round(command.rotation*60000)));
        }
    }
    const paragraph = node('w:p', declarations, [node('w:r',{},[drawing])]);
    if(command.svgBase64!==undefined)
        installVectorSource(entries,documentPartPath,context,command,descendantElementsByLocalName(paragraph,'blip')[0],'r');
    setNativeParagraphId(paragraph, randomWordId(), [context.root,context.body]);
    return paragraph;
}

// An rId is local to its source part. Preserve it if any other picture,
// fallback branch or unrecognized extension still uses it. The existing OPC
// graph check then handles other rIds and references from other parts.
export function retireWordPictureReference(documentPartPath: string, context: WordAstContext, id: string) {
    if (!id || !context.partChanges) return;
    const nodes = [context.root];
    while (nodes.length) {
        const node = nodes.pop();
        if (!node) break;
        if (node.attributes.some(attribute => attribute.value === id)) return;
        for (const child of childOoxmlElements(node)) nodes.push(child);
    }
    const relation = partRelationshipById(context.partChanges, documentPartPath, id, true);
    if (!relation?.type.endsWith('/image')) return;
    const path = relation.targetMode === 'External' ? undefined
        : resolveOoxmlInternalRelationshipTarget(documentPartPath, relation.target);
    removePartRelationship(context.partChanges, documentPartPath, id);
    if (path) removePartIfUnreferenced(context.partChanges, path);
}

export function replaceWordImage(entries: OoxmlDraftEntries, documentPartPath: string, context: WordAstContext, command: WordCommand<'word.replaceImage'>) {
    const placement = requireWordDrawing(context, command.drawingId, 'blip');
    const target = wordPicturePart(placement);
    if (!target) throw new Error(`DOCX DrawingML picture was not found: ${command.drawingId}`);
    const namespace = wordRelationshipNamespace(context);
    const existing = target.blip.attributes.find(item => item.name.namespaceUri === namespace && ['embed', 'link'].includes(item.name.localName));
    const prefix = existing?.name.prefix || 'r';
    // Retire only the source payloads that belong to this picture. Other
    // extensions and relationships may be shared with independent drawings.
    // Compression may refresh only the displayed raster. A normal replacement
    // owns new image data and must retire the old editable source as well.
    if (command.preservePhotoSource!==undefined && typeof command.preservePhotoSource!=='boolean')
        throw new TypeError('Invalid image editing data option');
    const vector=vectorProperties(target.blip),photo=command.preservePhotoSource?undefined:photoProperties(target.blip);
    const original=photo?childOoxmlElements(photo,OOXML_NAMESPACE.drawing2010,'imgLayer'):[];
    const replaced = new Set([target.blip, ...original, ...(vector?[vector]:[])]
        .flatMap(node => node.attributes.filter(a => a.name.namespaceUri === namespace && ['embed', 'link'].includes(a.name.localName))
            .map(a => a.value)));
    const { relationshipId, requestedName } = addWordImagePart(entries, documentPartPath, context, command);
    ensureNamespace(target.blip, prefix, namespace);
    setOoxmlAttribute(target.blip, ooxmlName(prefix, 'embed', namespace), relationshipId);
    setOoxmlAttribute(target.blip, ooxmlName(prefix, 'link', namespace), undefined);
    const drawing=target.blip.name.namespaceUri;
    const mapping=vector&&iconColorChange(target.blip);
    if(mapping)removeNode(target.blip,mapping.change);
    for (const list of childOoxmlElements(target.blip,drawing,'extLst')) {
        for (const extension of childOoxmlElements(list,drawing,'ext')) {
            for (const source of [photo,vector]) if (source&&extension.children.includes(source)) {
                removeNode(extension,source);
                if (!childOoxmlElements(extension).length) removeNode(list,extension);
            }
        }
        if (!childOoxmlElements(list).length) removeNode(target.blip,list);
    }
    if(command.svgBase64!==undefined)installVectorSource(entries,documentPartPath,context,command,target.blip,prefix);
    if (command.crop!==undefined) writeWordPictureCrop(target,command.crop);
    // A picture control retains its ID, tag and frame. Filling it replaces
    // just the one DrawingML image and retires its placeholder state.
    for (const control of findOoxmlElements(context.root,context.wordNamespace,'sdt')) {
        const props=directWordChild(control,'sdtPr');
        const marker=props && directWordChild(props,'showingPlcHdr');
        if (!marker || !directWordChild(props,'picture') ||
            !wordBoolean(getOoxmlAttribute(marker,context.wordNamespace,'val')??'1',context.wordNamespace) ||
            !containsNode(control,placement)) continue;
        removeNode(props,marker);
        const docPr=descendantElementsByLocalName(placement,'docPr')[0];
        if (docPr && command.fileName) {
            setOoxmlAttribute(docPr,ooxmlName('','name',''),requestedName);
            setOoxmlAttribute(docPr,ooxmlName('','descr',''),requestedName);
        }
    }
    for (const id of replaced) retireWordPictureReference(documentPartPath, context, id);
}

// Inline DrawingML cannot contain anchor children. Keep only the layout on
// this AST node while inline. An undo, a deleted picture or another document
// cannot reuse it via a colliding drawing ID. It is not part of serialized XML.
const anchorAttributes = new Set(['simplePos','relativeHeight','behindDoc','locked','layoutInCell','allowOverlap',
    'distT','distB','distL','distR']);
const anchorNodes = new Set(['simplePos','positionH','positionV','wrapNone','wrapSquare','wrapTight','wrapThrough','wrapTopAndBottom']);
function rememberAnchor(placement: OoxmlXmlElement) {
    const children = childOoxmlElements(placement, placement.name.namespaceUri)
        .filter(child => anchorNodes.has(child.name.localName));
    if (!['simplePos','positionH','positionV'].every(name=>children.some(child=>child.name.localName===name))
        || !children.some(child=>child.name.localName.startsWith('wrap'))) return;
    return {
        attributes: placement.attributes.filter(a=>!a.name.namespaceUri && anchorAttributes.has(a.name.localName))
            .map(({name,value})=>({name,value})),
        children,
    };
}
function restoreAnchor(placement: OoxmlXmlElement, previous: StoredAnchor) {
    for (const {name,value} of previous.attributes) setOoxmlAttribute(placement,name,value);
    for (const child of previous.children) {
        const index = placement.children.findIndex(node=>node.kind==='element' && node.name.namespaceUri===placement.name.namespaceUri &&
            (node.name.localName===child.name.localName ||
             (node.name.localName.startsWith('wrap') && child.name.localName.startsWith('wrap'))));
        if (index>=0) placement.children[index]=child;
    }
}

function patchWordImageProperties(entries: OoxmlDraftEntries, documentPartPath: string, context: WordAstContext, command: Omit<Extract<WordDocumentEditCommand, { kind: 'word.setImageProperties' }>, 'kind'>): void {
    if (!command.drawingId || command.drawingId.length > 512) {
        throw new TypeError('DOCX image drawingId is invalid');
    }
    const cellPlacement = command.allowOverlap !== undefined || command.layoutInCell !== undefined;
    const activeModel=command.removeDrawingExtension?.kind==='animPr' && activeWordElements(context);
    const matches = descendantElementsByLocalName(context.root, 'docPr').filter((element) => {
        const parent = findParent(context.root, element);
        const owner = activeModel && parent && findParent(context.root, parent);
        return (parent?.name.localName === 'inline' || parent?.name.localName === 'anchor')
            && ([OOXML_NAMESPACE.wordprocessingDrawing, OOXML_NAMESPACE.strictWordprocessingDrawing]).some(uri => uri === parent.name.namespaceUri)
            && parent.name.namespaceUri === element.name.namespaceUri
            && getOoxmlAttribute(element, '', 'id') === command.drawingId
            && (!activeModel || owner && activeModel.has(owner));
    });
    if (matches.length === 0) {
        const legacy = descendantElementsByLocalName(context.root, 'shape')
            .concat(...['arc', 'curve', 'group', 'line', 'oval', 'polyline', 'rect', 'roundrect']
            .map((name) => descendantElementsByLocalName(context.root, name)))
            .filter((element) => element.name.namespaceUri === OOXML_NAMESPACE.vml)
            .filter((element) => getOoxmlAttribute(element, undefined, 'id') === command.drawingId)
            .filter((element) => descendantElementsByLocalName(element, 'imagedata').length > 0);
        if (legacy.length === 1 && cellPlacement) throw new TypeError('DOCX anchor options require a DrawingML object');
        if (legacy.length === 1 && command.removeDrawingExtension===undefined && command.pictureLink===undefined && command.cropShape===undefined && command.flipH===undefined && command.flipV===undefined
            && command.pictureStyle === undefined && command.crop === undefined && command.hidden === undefined
            && command.layerTarget === undefined && command.shapeAdjustment === undefined && command.shapePathPoint === undefined
            && command.shapeVisibility === undefined && command.shapeFill===undefined && command.shapeOutline===undefined && command.shapeText===undefined) {
            updateWordLegacyDrawing(entries, documentPartPath, context, {
                kind: 'word.updateDrawing',
                drawingId: command.drawingId,
                ...(command.alt !== undefined ? { name: command.alt } : {}),
                ...(command.width !== undefined ? { width: command.width } : {}),
                ...(command.height !== undefined ? { height: command.height } : {}),
                ...(command.placement !== undefined ? { placement: command.placement } : {}),
                ...(command.wrap !== undefined ? { wrap: command.wrap } : {}),
                ...(command.horizontalOffset !== undefined ? { horizontalOffset: command.horizontalOffset } : {}),
                ...(command.verticalOffset !== undefined ? { verticalOffset: command.verticalOffset } : {}),
                ...(command.rotation !== undefined ? { rotation: command.rotation } : {}),
            });
            return;
        }
    }
    if (matches.length !== 1) {
        throw new Error(matches.length === 0
            ? `DOCX image was not found: ${command.drawingId}`
            : `DOCX image drawingId is not unique: ${command.drawingId}`);
    }
    const docPr = itemAt(matches, 0);
    let placement: WordPlacement|undefined = findParent(context.root, docPr);
    if (!placement || (placement.name.localName !== 'inline' && placement.name.localName !== 'anchor')) {
        throw new Error(`DOCX image placement is invalid: ${command.drawingId}`);
    }
    if (command.removeDrawingExtension!==undefined) {
        const drawing=findParent(context.root,placement);
        if (Object.keys(command).some(key=>!['kind','drawingId','removeDrawingExtension'].includes(key))
           || !drawing || !activeWordElements(context).has(drawing)
           || ['1','true','on'].includes(getOoxmlAttribute(placement,'','locked') ?? '')) throw new Error('请单独选择可编辑的图形扩展');
        checkDrawingLocks(placement,['noSelect']);
        removeDrawingExtension(placement,command.removeDrawingExtension,id=>{
            const rel=partRelationshipById(context.partChanges,documentPartPath,id);
            return !!rel && gvmlRelationship(rel) && entries.has(resolveRelationshipTarget(documentPartPath,rel.target));
        });
        return;
    }
    const data = descendantElementsByLocalName(placement, 'graphicData')[0];
    if (data && childOoxmlElements(data,OOXML_NAMESPACE.wordprocessingCanvas,'wpc').length) {
        if (['1','true','on'].includes(getOoxmlAttribute(placement,undefined,'locked') ?? '')) throw new Error('画布已锁定');
        if ((['rotation','flipH','flipV','crop','cropShape','pictureStyle','shapeAdjustment','shapePathPoint','shapeVisibility',
             'shapeFill','shapeText','shapeOutline'] as const).some(key => command[key]!==undefined)) throw new Error('请先选择画布中的单个图形');
    }
    const standalone = data?.children
        .find((node): node is OoxmlXmlElement => node.kind === 'element' && ['wsp', 'sp'].includes(node.name.localName));
    const operations: string[]=[];
    if(command.width!==undefined||command.height!==undefined)operations.push('noResize');
    if(command.rotation!==undefined)operations.push('noRot');
    const axisEdit = (['horizontalOffset','verticalOffset','horizontalRelativeFrom','verticalRelativeFrom',
        'horizontalAlignment','verticalAlignment'] as const).some(key => command[key] !== undefined);
    if(axisEdit || cellPlacement || command.placement!==undefined)operations.push('noMove');
    if(!standalone && operations.length)checkDrawingLocks(placement,operations);
    if (command.shapeVisibility!==undefined) {
        if (Object.keys(command).some(k=>!['kind','drawingId','shapeVisibility'].includes(k)))
            throw new TypeError('Toggle one DOCX shape appearance separately');
        changeShapeVisibility(standalone,command.shapeVisibility);
        return;
    }
    if(command.shapeOutline!==undefined)setWordShapeOutline(standalone,command.shapeOutline);
    if(command.shapeFill!==undefined)setWordShapeFill(standalone,command.shapeFill);
    const locks = standalone ? descendantElementsByLocalName(standalone, 'spLocks') : [];
    const locked = (name: string) => locks.some(node => ['1', 'true'].includes(getOoxmlAttribute(node, undefined, name) ?? ''));
    if ((command.width !== undefined || command.height !== undefined) && locked('noResize')) throw new Error('This Word shape cannot be resized');
    if (command.shapeText!==undefined && locked('noTextEdit')) throw new Error('This Word shape cannot be relabeled');
    if (operations.includes('noMove') && locked('noMove')) throw new Error('This Word shape cannot be moved');
    if (command.rotation !== undefined && locked('noRot')) throw new Error('This Word shape cannot be rotated');
    const floating = axisEdit || cellPlacement || command.wrap !== undefined || command.behindText !== undefined
        || command.wrapSide !== undefined || command.wrapPolygon !== undefined;
    if (command.placement === 'inline' && floating) throw new TypeError('Inline DOCX drawings cannot specify an anchor');
    const requestedPlacement = command.placement ?? (floating || placement.name.localName === 'anchor' ? 'floating' : 'inline');
    if (!['inline', 'floating'].includes(requestedPlacement)) throw new TypeError('Invalid DOCX drawing placement');
    const changesPlacement = (requestedPlacement === 'floating') !== (placement.name.localName === 'anchor');
    if (changesPlacement) {
        const parent = findParent(context.root, placement);
        if (!parent)
            throw new Error(`DOCX image placement parent is missing: ${command.drawingId}`);
        const replacement: WordPlacement = {
            ...placement,
            name: ooxmlName(placement.name.prefix || 'wp', requestedPlacement === 'floating' ? 'anchor' : 'inline', placement.name.namespaceUri),
            attributes: [...placement.attributes],
            children: [...placement.children],
        };
        if (requestedPlacement === 'inline') {
            const saved = rememberAnchor(placement);
            if (saved) replacement.formerAnchor = saved;
            else delete replacement.formerAnchor;
        }
        parent.children.splice(parent.children.indexOf(placement), 1, replacement);
        placement = replacement;
        patchDrawingPlacementAttributes(placement, requestedPlacement);
    }
    const updatePeer = standalone && (command.width!==undefined || command.height!==undefined)
        && Object.keys(command).every(k=>['kind','drawingId','width','height'].includes(k))
        ? pairedTextBoxLayout(context,standalone,{findAncestor,activeWordElements}) : undefined;
    patchDrawingExtent(placement, command.width, command.height);
    updatePeer?.();
    if (command.hidden !== undefined) {
        if (typeof command.hidden !== 'boolean') throw new TypeError('Invalid DOCX drawing visibility');
        setOoxmlAttribute(docPr, ooxmlName('', 'hidden', ''), command.hidden ? '1' : undefined);
    }
    if (command.layerTarget !== undefined) reorderWordDrawingLayer(context, placement, command);
    if (command.shapeAdjustment !== undefined) setWordShapeAdjustment(placement, command.shapeAdjustment);
    if (command.shapePathPoint !== undefined) setWordShapePathPoint(context, placement, command.shapePathPoint);
    if (command.shapeText!==undefined) setWordShapeText(context,standalone,command.shapeText,placement);
    if(command.lockAspect !== undefined || command.cropShape !== undefined || command.flipH !== undefined || command.flipV !== undefined) {
        const target=wordPicturePart(placement);
        if (target) writeWordPictureGeometry(target,command);
        else {
            const props=standalone && childOoxmlElements(standalone,undefined,'spPr')[0];
            const geometry=props && childOoxmlElements(props,undefined,'prstGeom')[0];
            const transform=props && childOoxmlElements(props,undefined,'xfrm')[0];
            if (!transform || !isDrawingLinePreset(getOoxmlAttribute(geometry,undefined,'prst'))
                || command.lockAspect!==undefined || command.cropShape!==undefined || locked('noResize')
                || locked('noMove') || locked('noEditPoints')) throw new Error('Select an editable DrawingML line or picture');
            for (const key of ['flipH','flipV'] as const) {
                if (command[key]===undefined) continue;
                if (typeof command[key]!=='boolean') throw new TypeError('Invalid line direction');
                setOoxmlAttribute(transform,ooxmlName('',key,''),command[key]?'1':undefined);
            }
        }
    }
    if (command.pictureStyle !== undefined) {
        const target=wordPicturePart(placement);
        if (!target) throw new Error('Select a DrawingML picture');
        writeWordPictureStyle(target,command.pictureStyle);
    }
    if (command.crop !== undefined) {
        const target = wordPicturePart(placement);
        if (!target) throw new Error(`DOCX DrawingML picture was not found: ${command.drawingId}`);
        writeWordPictureCrop(target, command.crop);
    }
    if (command.pictureLink!==undefined) {
        const target=wordPicturePart(placement);
        if(!target)throw new Error('Select one picture to edit the hyperlink');
        writePictureLink(context,docPr,target.blip.name.namespaceUri,command.pictureLink);
    }
    if (command.alt !== undefined) {
        if (typeof command.alt !== 'string' || command.alt.length > 32_767)
            throw new TypeError('DOCX image alternative text is too large');
        setOoxmlAttribute(docPr, ooxmlName('', 'descr', ''), command.alt);
        for (const pictureProperties of descendantElementsByLocalName(placement, 'cNvPr')) {
            setOoxmlAttribute(pictureProperties, ooxmlName('', 'descr', ''), command.alt);
        }
    }
    if (command.rotation !== undefined) {
        if (!Number.isFinite(command.rotation) || command.rotation < -360 || command.rotation > 360) {
            throw new TypeError('DOCX image rotation must be between -360 and 360 degrees');
        }
        const transforms = descendantElementsByLocalName(placement, 'xfrm');
        if (transforms.length === 0)
            throw new Error(`DOCX image transform is missing: ${command.drawingId}`);
        setOoxmlAttribute(itemAt(transforms, 0), ooxmlName('', 'rot', ''), String(Math.round(command.rotation * 60_000)));
    }
    if (changesPlacement) {
        reorderDrawingPlacementChildren(placement, { placement: requestedPlacement });
        if (requestedPlacement === 'floating' && placement.formerAnchor) {
            restoreAnchor(placement, placement.formerAnchor);
            delete placement.formerAnchor;
        }
    }
    patchWordAnchorOptions(placement, command);
}

export function insertWordChart(documentPartPath: string, context: WordAstContext, command: WordCommand<'word.insertChart'>) {
    const { partChanges } = context;
    const strict = context.wordNamespace === OOXML_NAMESPACE.strictWordprocessingml;
    const c = strict ? OOXML_NAMESPACE.strictChart : OOXML_NAMESPACE.chart;
    const a = strict ? OOXML_NAMESPACE.strictDrawingml : OOXML_NAMESPACE.drawingml;
    const wp = strict ? OOXML_NAMESPACE.strictWordprocessingDrawing : OOXML_NAMESPACE.wordprocessingDrawing;
    const r = wordRelationshipNamespace(context);
    const title = command.title ?? '';
    if (typeof title !== 'string' || title.length > 512 || /[\u0000-\u0008\u000b\u000c\u000e-\u001f]/u.test(title)) {
        throw new TypeError('The chart title must be valid text with no more than 512 characters');
    }
    const series = command.series;
    if (!isList(series) || series.length > 32
        || series.some(item => !item || !isList(item.categories) || item.categories.length > 10_000
            || typeof item.name !== 'string' || item.name.length > 512)) {
        throw new TypeError('The chart must have at most 32 series and 10,000 categories per series');
    }
    const parent = path.posix.dirname(documentPartPath);
    const chartPath = uniquePartPath(partChanges, path.posix.join(parent, 'charts'), 'chart.xml');
    const workbookPath = uniquePartPath(partChanges, path.posix.join(parent, 'embeddings'), 'chart-data.xlsx');
    const id = ensurePartRelationship(partChanges, documentPartPath, r + '/chart', path.posix.relative(parent, chartPath), undefined);
    const workbookTarget = path.posix.relative(path.posix.dirname(chartPath), workbookPath);
    const workbookRelationshipId = ensurePartRelationship(partChanges, chartPath, r + '/package', workbookTarget, undefined);
    const created = createOfficeChartParts({
        profile: { conformance: strict ? 'strict' : 'transitional', chart: c, drawingml: a, relationshipAttributes: r },
        workbookRelationshipId, chartType: command.chartType, title, series, explicitPaint: true,
    }, (values, strict) => partChanges.createWorkbook(workbookPath, values, strict));
    ensureContentTypeOverride(partChanges, '/' + chartPath, 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml');
    ensureContentTypeOverride(partChanges, '/' + workbookPath, CHART_WORKBOOK_TYPE);
    partChanges.write(chartPath, created.chart);
    const occupied = new Set(descendantElementsByLocalName(context.root, 'docPr')
        .map(node => getOoxmlAttribute(node, undefined, 'id')));
    const drawingId = nextNumericId(occupied, 1);
    const namespaces = { r, wp, a, c };
    const inline = ooxmlElement(ooxmlName('wp', 'inline', wp), [], [
        ooxmlElement(ooxmlName('wp', 'extent', wp), [unqualifiedAttribute('cx', '4572000'), unqualifiedAttribute('cy', '2286000')]),
        ooxmlElement(ooxmlName('wp', 'docPr', wp), [unqualifiedAttribute('id', drawingId), unqualifiedAttribute('name', title || 'Chart ' + drawingId)]),
        ooxmlElement(ooxmlName('a', 'graphic', a), [], [
            ooxmlElement(ooxmlName('a', 'graphicData', a), [unqualifiedAttribute('uri', c)], [
                ooxmlElement(ooxmlName('c', 'chart', c), [{ name: ooxmlName('r', 'id', r), value: id }]),
            ]),
        ]),
    ]);
    const declarations = Object.entries(namespaces).map(([prefix, value]) => ({
        name: ooxmlName('xmlns', prefix, 'http://www.w3.org/2000/xmlns/'), value,
    }));
    const paragraph = createParagraph(context, []);
    const drawing = wordElement(context, 'drawing', declarations, [inline]);
    paragraph.children.push(wordElement(context, 'r', [], [drawing]));
    insertBodyBlock(context, command.afterParagraphId, paragraph);
}

// Some legacy writers serialized unsigned axis IDs as signed 32-bit
// integers. Only an explicit repair may rewrite those IDs. Validate the
// complete local graph first so ambiguous or dangling links are never merged.
function repairWordChartAxisIds(chart: OoxmlXmlElement, namespace: string) {
    if (namespace !== OOXML_NAMESPACE.chart && namespace !== OOXML_NAMESPACE.strictChart)
        throw new Error('Axis repair requires a classic DOCX chart');
    const children = (node: OoxmlXmlElement, name?: string) => childOoxmlElements(node)
        .filter(part => part.name.namespaceUri === namespace && (!name || part.name.localName === name));
    const area = children(chart, 'plotArea')[0];
    if (!area) throw new Error('Missing chart plot area');
    const edits: [OoxmlXmlElement,string][] = [];
    function read(node: OoxmlXmlElement | undefined) {
        const raw = getOoxmlAttribute(node, undefined, 'val')?.trim();
        const id = Number(raw);
        if (!/^[+-]?\d+$/u.test(raw ?? '') || !Number.isInteger(id) || id < -2147483648 || id > 4294967295)
            throw new Error('Chart axis ID is outside the recoverable 32-bit range');
        if (node && id < 0) edits.push([node, String(id >>> 0)]);
        return id;
    }
    const axes = new Map<number,number>();
    const references: number[] = [];
    for (const part of children(area)) {
        const ids = children(part, 'axId');
        if (['catAx', 'valAx', 'dateAx', 'serAx'].includes(part.name.localName)) {
            const cross = children(part, 'crossAx');
            if (ids.length !== 1 || cross.length !== 1) throw new Error('Incomplete chart axis definition');
            const id = read(ids[0]), target = read(cross[0]);
            if (axes.has(id >>> 0)) throw new Error('Chart axis IDs collide after unsigned conversion');
            if (target === id) throw new Error('Chart axis cannot cross itself');
            axes.set(id >>> 0, id);
            references.push(target);
        } else if (CHART_PLOT_LOCAL_NAMES.has(part.name.localName)) {
            const plot = ids.map(read);
            if (new Set(plot).size !== plot.length) throw new Error('Duplicate chart axis reference');
            references.push(...plot);
        }
    }
    if (references.some(id => axes.get(id >>> 0) !== id)) throw new Error('Dangling chart axis reference');
    for (const [node, value] of edits) setOoxmlAttribute(node, ooxmlName('', 'val', ''), value);
}

// Chart spacing commands use integral, whole percentages in both families.
// The % spelling is legal in both Strict and Transitional chart parts.
function setWordChartSpacing(area: OoxmlXmlElement | undefined, plots: OoxmlXmlElement[], command: WordCommand<'word.updateChart'>, prefix: string, namespace: string) {
    if (!area || namespace !== OOXML_NAMESPACE.chart && namespace !== OOXML_NAMESPACE.strictChart)
        throw new Error('Spacing edits require a classic DOCX plot area');
    const set = (node: OoxmlXmlElement | undefined, name: string, amount: number | string, low: number, high: number, before: string[]) => {
        if (!node || typeof amount !== 'number' || !Number.isInteger(amount) || amount < low || amount > high)
            throw new TypeError(name + ' must be a whole percentage between ' + low + ' and ' + high);
        const element = ensureDrawingChild(node, prefix, namespace, name, before);
        setOoxmlAttribute(element, ooxmlName('', 'val', ''), amount + '%');
    };
    if (command.plotSpacing !== undefined) {
        const { plotIndex, gapWidth, gapDepth, overlap } = command.plotSpacing ?? {};
        const plot = itemAt(plots, validatedStructureIndex(plotIndex, plots.length, false, 'chart plot index'));
        const depth = plot.name.localName === 'bar3DChart';
        if (plot.name.namespaceUri !== namespace || (!depth && plot.name.localName !== 'barChart')
            || (depth ? overlap !== undefined : gapDepth !== undefined))
            throw new TypeError('Incompatible bar chart spacing');
        if (gapWidth === undefined && gapDepth === undefined && overlap === undefined)
            throw new TypeError('Missing bar chart spacing');
        if (gapWidth !== undefined) set(plot, 'gapWidth', gapWidth, 0, 500,
            ['overlap','gapDepth','shape','serLines','axId','extLst']);
        if (gapDepth !== undefined) set(plot, 'gapDepth', gapDepth, 0, 500, ['shape','axId','extLst']);
        if (overlap !== undefined) set(plot, 'overlap', overlap, -100, 100, ['serLines','axId','extLst']);
    }
    if (command.axisLabelOffset !== undefined) {
        const { axisId, percent } = command.axisLabelOffset ?? {};
        const axes = childOoxmlElements(area).filter(axis => axis.name.namespaceUri === namespace
            && ['catAx','dateAx','valAx','serAx'].includes(axis.name.localName)
            && getOoxmlAttribute(directDrawingChild(axis, 'axId'), undefined, 'val') === axisId);
        if (!axisId || axes.length !== 1 || !['catAx', 'dateAx'].includes(itemAt(axes, 0).name.localName))
            throw new TypeError('Label offset requires a unique category or date axis');
        set(axes[0], 'lblOffset', percent, 0, 1000, ['tickLblSkip','tickMarkSkip','noMultiLvlLbl',
            'baseTimeUnit','majorUnit','majorTimeUnit','minorUnit','minorTimeUnit','extLst']);
    }
}

function linkedChartBook(part: string,partChanges: WordPartChanges,root: OoxmlXmlElement){
    const id = getOoxmlAttribute(directDrawingChild(root, 'externalData'), undefined, 'id');
    const relationship = id && partRelationshipById(partChanges, part, id, true);
    const resolvedTarget = relationship && relationship.targetMode !== 'External'
        ? createOoxmlPartLookup(partChanges)(resolveRelationshipTarget(part, relationship.target)) : undefined;
    const relationships = relationship && resolvedTarget ? [{ id, ...relationship, targetMode:relationship.targetMode ?? 'Internal', resolvedTarget }] : [];
    const workbook = chartWorkbook(root, relationships);
    const staged = workbook?.kind === 'embedded' && partChanges.workbook(workbook.partPath);
    if (!staged) throw new Error('Editing series data requires a local embedded XLSX workbook');
    return staged;
}

function chartRelationships(partChanges: WordPartChanges, chartPartPath: string) {
    const part = createOoxmlPartLookup(partChanges)(relationshipPartPath(chartPartPath));
    const root = part && partChanges.inspect(part).children.find(n => n.kind === 'element'
        && n.name.namespaceUri === OOXML_NAMESPACE.relationships && n.name.localName === 'Relationships');
    return root ? childOoxmlElements(root, OOXML_NAMESPACE.relationships, 'Relationship') : [];
}

function updateWordChart(documentPartPath: string, context: WordAstContext, command: Extract<WordDocumentEditCommand, { kind: 'word.updateChart' }>): void {
    const { partChanges } = context;
    const selected = command[selectedChartRelationship];
    const drawing = requireWordDrawing(context, command.drawingId, 'chart', selected);
    const chartReference = descendantElementsByLocalName(drawing, 'chart').find(node=>
        !wordChartReferenceIssue(drawing,node) && (!selected || getOoxmlAttribute(node,undefined,'id')===selected));
    if (!chartReference) throw new Error('DOCX chart requires a valid drawing host and relationship attribute');
    const relationshipId = getOoxmlAttribute(chartReference, undefined, 'id');
    if (chartReference.name.namespaceUri===chartExNamespace && (!selected || selected!==relationshipId))
        throw new Error('DOCX chart extension is not the active chart for this drawing');
    const chartTarget = relationshipId
        ? relationshipTargetById(partChanges, documentPartPath, relationshipId)
        : undefined;
    const chartPartPath = chartTarget && createOoxmlPartLookup(partChanges)(chartTarget);
    if (!chartPartPath || !relationshipId) {
        throw new Error(`DOCX chart part does not exist: ${command.drawingId}`);
    }
    const document = partChanges.read(chartPartPath);
    const root = document.children.find((node) => node.kind === 'element');
    const chart = root && (root.name.localName === 'chart' ? root : descendantElementsByLocalName(root, 'chart')[0]);
    if (!root || !chart)
        throw new Error(`DOCX chart XML is invalid: ${chartPartPath}`);
    const chartNamespace = chart.name.namespaceUri;
    const chartPrefix = chart.name.prefix;
    const relation = partRelationshipById(partChanges,documentPartPath,relationshipId,false);
    if (wordChartReferenceIssue(drawing,chartReference,relation?.type) || chartNamespace!==chartReference.name.namespaceUri)
        throw new Error('DOCX chart reference has the wrong target type');
    if (command.removeExtension !== undefined) {
        if (Object.keys(command).some(key => !['kind', 'drawingId', 'removeExtension'].includes(key)))
            throw new Error('Remove one classic DOCX chart extension separately');
        removeOfficeChartExtension(root, command.removeExtension);
        partChanges.write(chartPartPath, document);
        return;
    }
    if (command.restoreFilter !== undefined) {
        if (Object.keys(command).some(key => !['kind', 'drawingId', 'restoreFilter'].includes(key))
            || root.name.localName !== 'chartSpace' || root.name.namespaceUri !== chartNamespace)
            throw new Error('Restore a single classic DOCX chart filter separately');
        if(command.restoreFilter?.kind==='point'){
            const staged=linkedChartBook(chartPartPath,partChanges,root);
            restoreChartPoint(root,command.restoreFilter,(sheet,row,column)=>{
                const cell=sheetColumn(column)+row;
                return staged.sheet(sheet)(row,column,staged.pending[sheet.toLowerCase()+'!'+cell])?.value;
            });
        } else restoreChartFilter(chart, command.restoreFilter);
        partChanges.write(chartPartPath, document);
        return;
    }
    if (command.userShape !== undefined) {
        if (!([OOXML_NAMESPACE.chart,OOXML_NAMESPACE.strictChart]).some(uri => uri === chartNamespace)
            || root.name.localName!=='chartSpace' || root.name.namespaceUri!==chartNamespace
            || Object.keys(command).some(k=>!['kind','drawingId','userShape'].includes(k)))
            throw new Error('Edit one classic chart drawing separately');
        const link=chartDrawingLink(root);
        const rel=link?.id && partRelationshipById(partChanges,chartPartPath,link.id,false);
        const part=rel && rel.type===link.type && createOoxmlPartLookup(partChanges)(resolveRelationshipTarget(chartPartPath,rel.target));
        if (!part) throw new Error('Missing DOCX chart drawing relationship');
        const scene=partChanges.read(part);
        const sceneRoot = scene.children.find(node=>node.kind==='element');
        if (!sceneRoot) throw new Error('Missing DOCX chart drawing');
        editChartDrawing(sceneRoot,chartNamespace,command.userShape);
        partChanges.write(part,scene);
        return;
    }
    const drawingNamespace = chartNamespace.includes('purl.oclc.org')
        ? OOXML_NAMESPACE.strictDrawingml
        : OOXML_NAMESPACE.drawingml;
    const drawingPrefix = descendantElementsByLocalName(root, 't')
        .find(({ name }) => name.namespaceUri === drawingNamespace)?.name.prefix || 'a';
    if ((command.legend?.overlay !== undefined && typeof command.legend.overlay !== 'boolean')
        || (command.plotVisibleOnly !== undefined && typeof command.plotVisibleOnly !== 'boolean'))
        throw new TypeError('Chart overlay and plot visibility require boolean values');
    if (command.formatOptions !== undefined || command.drawingOptions !== undefined) {
        const strict = chartNamespace === OOXML_NAMESPACE.strictChart;
        const attrs = strict ? OOXML_NAMESPACE.strictRelationshipAttributes : OOXML_NAMESPACE.relationshipAttributes;
        if ((!strict && chartNamespace !== OOXML_NAMESPACE.chart) || chartReference.name.namespaceUri !== chartNamespace
            || !getOoxmlAttribute(chartReference,attrs,'id') || getOoxmlAttribute(chartReference,attrs,'id') !== relationshipId
            || root.name.namespaceUri !== chartNamespace || root.name.localName !== 'chartSpace'
            || childOoxmlElements(root, chartNamespace,'chart').length !== 1 || command.chartType !== undefined)
            throw new TypeError('Chart formatting requires a unique classic DOCX chart in the same family');
        if (isList(command.formatOptions) && command.formatOptions.some(option=>option?.key==='externalData.autoUpdate')) {
            const data = childOoxmlElements(root,chartNamespace,'externalData');
            const id = data.length===1 && getOoxmlAttribute(data[0],attrs,'id');
            const rel = id && partRelationshipById(partChanges,chartPartPath,id,true);
            const linked = rel && rel.type.endsWith('/package') && rel.targetMode !== 'External'
                && createOoxmlPartLookup(partChanges)(resolveRelationshipTarget(chartPartPath,rel.target));
            if (!linked || !partChanges.workbook(linked)) throw new Error('A local embedded workbook is required');
        }
        if (command.drawingOptions!==undefined) {
            if (Object.keys(command).some(k=>!['kind','drawingId','drawingOptions'].includes(k)))
                throw new Error('Edit DOCX chart drawing properties separately');
            if (isList(command.drawingOptions) && command.drawingOptions.some(item=>
                typeof item?.key==='string' && item.key.startsWith('themeOverride.'))) {
                const resolve=createOoxmlPartLookup(partChanges);
                const refs=chartRelationships(partChanges,chartPartPath)
                    .filter(n=>getOoxmlAttribute(n,'','Type')?.endsWith('/themeOverride'));
                const ref=refs.length===1 && refs[0];
                const target=ref && getOoxmlAttribute(ref,'','Type')===attrs+'/themeOverride'
                    && getOoxmlAttribute(ref,'','TargetMode')!=='External' && getOoxmlAttribute(ref,'','Target');
                const path=target && resolve(resolveRelationshipTarget(chartPartPath,target));
                if(!path)throw new Error('The DOCX chart must reference a single local theme override');
                const theme=partChanges.read(path);
                const host=theme.children.find(n=>n.kind==='element');
                if(host?.name.localName!=='themeOverride' || host.name.namespaceUri!==drawingNamespace)
                    throw new Error('The DOCX chart has an invalid theme override');
                editThemeDrawingOptions(host,command.drawingOptions);
                partChanges.write(path,theme);
                return;
            }
            editChartDrawingOptions(root,command.drawingOptions);
            partChanges.write(chartPartPath,document);
            return;
        }
        setWordChartOptions(root,command.formatOptions);
    }
    if (command.repairAxisIds === true) repairWordChartAxisIds(chart, chartNamespace);
    if (chartNamespace === 'http://schemas.microsoft.com/office/drawing/2014/chartex') {
        if (command.plotSpacing !== undefined || command.axisLabelOffset !== undefined) throw new Error('Spacing edits require a classic DOCX plot area');
        if (command.embeddedSeries || command.chartType) throw new Error('The ChartEx series source or chart type cannot be changed here');
        updateWordChartEx(root, chart, command, chartPrefix, chartNamespace);
        partChanges.write(chartPartPath, document);
        return;
    }
    if (command.title !== undefined) {
        validateDrawingText(command.title, 'chart title');
        let title = directDrawingChild(chart, 'title');
        if (!title) {
            title = chartElement(chartPrefix, chartNamespace, 'title');
            chart.children.unshift(title);
        }
        const existingText = descendantElementsByLocalName(title, 't').filter(node => node.name.namespaceUri === drawingNamespace);
        if (existingText.length) {
            const text = command.title;
            existingText.forEach((node, index) => setElementText(node, index ? '' : text));
        }
        else {
            const previous = directDrawingChild(title, 'tx');
            if (previous) removeNode(title, previous);
            title.children.unshift(
                chartElement(chartPrefix, chartNamespace, 'tx', [], [
                    chartElement(chartPrefix, chartNamespace, 'rich', [], [
                        ooxmlElement(ooxmlName(drawingPrefix, 'bodyPr', drawingNamespace)),
                        ooxmlElement(ooxmlName(drawingPrefix, 'lstStyle', drawingNamespace)),
                        ooxmlElement(ooxmlName(drawingPrefix, 'p', drawingNamespace), [], [
                            ooxmlElement(ooxmlName(drawingPrefix, 'r', drawingNamespace), [], [
                                ooxmlElement(ooxmlName(drawingPrefix, 't', drawingNamespace), [], [textNode(command.title)]),
                            ]),
                        ]),
                    ]),
                ]),
            );
        }
    }
    if (command.legend !== undefined) {
        const legend = ensureDrawingChild(chart, chartPrefix, chartNamespace, 'legend',
            ['plotVisOnly', 'dispBlanksAs', 'showDLblsOverMax', 'extLst']);
        if (command.legend.position !== undefined) {
            const position = ensureDrawingChild(legend, chartPrefix, chartNamespace, 'legendPos',
                ['legendEntry', 'layout', 'overlay', 'spPr', 'txPr', 'extLst']);
            setOoxmlAttribute(position, ooxmlName('', 'val', ''), chartLegendPositionValue(command.legend.position));
        }
        if (command.legend.overlay !== undefined) {
            const overlay = ensureDrawingChild(legend, chartPrefix, chartNamespace, 'overlay', ['spPr', 'txPr', 'extLst']);
            setOoxmlAttribute(overlay, ooxmlName('', 'val', ''), command.legend.overlay ? '1' : '0');
        }
    }
    if (command.plotVisibleOnly !== undefined) {
        const visible = ensureDrawingChild(chart, chartPrefix, chartNamespace, 'plotVisOnly',
            ['dispBlanksAs', 'showDLblsOverMax', 'extLst']);
        setOoxmlAttribute(visible, ooxmlName('', 'val', ''), command.plotVisibleOnly ? '1' : '0');
    }
    if (command.displayBlanksAs !== undefined) {
        if (!['span', 'gap', 'zero'].includes(command.displayBlanksAs)) throw new TypeError('Unknown chart displayBlanksAs mode');
        const blanks = ensureDrawingChild(chart, chartPrefix, chartNamespace, 'dispBlanksAs', ['showDLblsOverMax', 'extLst']);
        setOoxmlAttribute(blanks, ooxmlName('', 'val', ''), command.displayBlanksAs);
    }
    const plotArea = directDrawingChild(chart, 'plotArea');
    const plots = (plotArea ? childOoxmlElements(plotArea) : [])
        .filter(({ name }) => CHART_PLOT_LOCAL_NAMES.has(name.localName));
    if (command.chartType) {
        const linkedStyle = chartRelationships(partChanges, chartPartPath).some(ref =>
            getOoxmlAttribute(ref, '', 'TargetMode') !== 'External' &&
            ['chartStyle', 'chartColorStyle'].some(type => getOoxmlAttribute(ref, '', 'Type') ===
                'http://schemas.microsoft.com/office/2012/relationships/' + type));
        changeWordChartType(plots, command.chartType, chartPrefix, chartNamespace, drawingNamespace, linkedStyle);
    }
    if (command.plotSpacing !== undefined || command.axisLabelOffset !== undefined)
        setWordChartSpacing(plotArea, plots, command, chartPrefix, chartNamespace);
    if (command.embeddedSeries) {
        const track = command.embeddedSeries.valueFormula !== undefined
            && chartTrackingRefBased(openWordSettingsPart(documentPartPath, context)?.root);
        patchWordEmbeddedChartSeries(partChanges, chartPartPath, root, plots, command.embeddedSeries, chartPrefix, chartNamespace, track);
    }
    for (const edit of command.series ?? []) {
        const plot = plots[validatedStructureIndex(edit.plotIndex, plots.length, false, 'chart plot index')];
        if (!plot)
            throw new Error(`DOCX chart plot does not exist: ${edit.plotIndex}`);
        const series = childOoxmlElements(plot).filter(({ name }) => name.localName === 'ser');
        const target = series[validatedStructureIndex(edit.seriesIndex, series.length, false, 'chart series index')];
        if (!target)
            throw new Error(`DOCX chart series does not exist: ${edit.seriesIndex}`);
        const index = { plotIndex:edit.plotIndex, seriesIndex:edit.seriesIndex };
        for (const [field, tag] of [['name','tx'], ['categories','cat'], ['values','val'],
            ['xValues','xVal'], ['yValues','yVal'], ['bubbleSizes','bubbleSize']] as const) {
            if (edit[field] === undefined) continue;
            const source = directDrawingChild(target, tag);
            if (source && descendantElementsByLocalName(source, 'f').length) {
                // A generic series edit cannot overwrite a linked cache after
                // the workbook was staged. Route it through the same writer.
                if (!['values','categories','name'].includes(field))
                    throw new Error('This linked chart dimension requires editing the source workbook');
                const other = command.embeddedSeries;
                if (other?.plotIndex === index.plotIndex && other.seriesIndex === index.seriesIndex
                    && (other[field] !== undefined || field === 'values' && other.valueFormula !== undefined))
                    throw new Error('Conflicting writes to the same chart series');
                patchWordEmbeddedChartSeries(partChanges, chartPartPath, root, plots,
                    { ...index, [field]:edit[field] }, chartPrefix, chartNamespace);
            } else if (field === 'name') {
                if (edit.name !== undefined) patchChartSeriesName(target, edit.name, chartPrefix, chartNamespace);
            }
            else patchChartSeriesValues(target, tag, edit[field], field !== 'categories', chartPrefix, chartNamespace);
        }
    }
    partChanges.write(chartPartPath, document);
}

function changeWordChartType(plots: OoxmlXmlElement[], type: string, prefix: string, namespace: string, drawingNamespace: string, linkedStyle: boolean) {
    const plot = plots.length === 1 && plots[0];
    if (!['column', 'line'].includes(type) || !plot || !['barChart', 'lineChart'].includes(plot.name.localName)) {
        throw new Error('Changing the chart type requires a single two-dimensional column or line plot');
    }
    const expected = type === 'column' ? 'barChart' : 'lineChart';
    const barDirection = getOoxmlAttribute(directDrawingChild(plot, 'barDir'), undefined, 'val');
    if (plot.name.localName === 'barChart' && barDirection !== 'col') throw new Error('Changing horizontal bar charts is unavailable');
    if (expected === plot.name.localName) return;
    const sharedPlot = new Set(['grouping', 'varyColors', 'ser', 'dLbls', 'axId', 'extLst']);
    const specificPlot = new Set(['barDir', 'gapWidth', 'overlap', 'marker', 'smooth']);
    const sharedSeries = new Set(['idx', 'order', 'tx', 'spPr', 'dPt', 'dLbls', 'trendline', 'errBars', 'cat', 'val', 'extLst']);
    const specificSeries = new Set(['invertIfNegative', 'pictureOptions', 'shape', 'marker', 'smooth']);
    const grouping = directDrawingChild(plot, 'grouping');
    const groupingValue = getOoxmlAttribute(grouping, undefined, 'val');
    if (groupingValue && !['standard', 'clustered'].includes(groupingValue)) {
        throw new Error('Change stacked charts from their source application');
    }
    function keep(element: OoxmlXmlElement, shared: Set<string>, specific: Set<string>) {
        if (childOoxmlElements(element).some(child => child.name.namespaceUri !== namespace
            || !shared.has(child.name.localName) && !specific.has(child.name.localName))) {
            throw new Error('The source plot has settings that cannot be converted');
        }
        element.children = element.children.filter(node => node.kind !== 'element' || shared.has(node.name.localName));
    }
    keep(plot, sharedPlot, specificPlot);
    for (const [index, series] of childOoxmlElements(plot).filter(({ name }) => name.localName === 'ser').entries()) {
        keep(series, sharedSeries, specificSeries);
        if (!linkedStyle) applyOfficeChartSeriesPaint(series, drawingNamespace, type === 'column' ? 'bar' : 'line', index);
    }
    plot.name = ooxmlName(plot.name.prefix, expected, namespace);
    const groupingType = type === 'column' ? 'clustered' : 'standard';
    if (grouping) setOoxmlAttribute(grouping, ooxmlName('', 'val', ''), groupingType);
    else plot.children.unshift(chartElement(prefix, namespace, 'grouping', [unqualifiedAttribute('val', groupingType)]));
    if (type === 'column') plot.children.unshift(chartElement(prefix, namespace, 'barDir', [unqualifiedAttribute('val', 'col')]));
}

// Levels are stored from leaves outward. The leaf values are in the
// rightmost column (or lowest row) of the local category rectangle.
type EmbeddedSeries = NonNullable<WordCommand<'word.updateChart'>['embeddedSeries']>;
function editWordChartLevel(staged: ReturnType<typeof linkedChartBook>, root: OoxmlXmlElement, plots: OoxmlXmlElement[], target: OoxmlXmlElement, count: number, edit: EmbeddedSeries, namespace: string) {
    if (Object.keys(edit).some(key=>!['plotIndex','seriesIndex','categoryLevel'].includes(key)))
        throw new TypeError('Edit one point in one category level at a time');
    if (!edit.categoryLevel) throw new TypeError('Missing DOCX chart category level');
    const { levelIndex, pointIndex, expected, value } = edit.categoryLevel;
    if (typeof value !== 'string' || typeof expected !== 'string' || value.length>32767
        || /[\u0000-\u0008\u000b\u000c\u000e-\u001f]/u.test(value))
        throw new TypeError('Use a valid category label');
    const children = (node: OoxmlXmlElement | undefined,tag: string) => node ? childOoxmlElements(node,namespace,tag) : [];
    const one = (node: OoxmlXmlElement | undefined,tag: string) => {
        const items=children(node,tag);
        if (items.length!==1) throw new Error('Missing or ambiguous multi-level chart '+tag);
        return itemAt(items, 0);
    };
    const source = (ser: OoxmlXmlElement) => {
        const cat=one(ser,'cat');
        const ref=one(cat,'multiLvlStrRef');
        if (childOoxmlElements(cat).length!==1) throw new Error('Ambiguous chart category source');
        const f=one(ref,'f'),range=sheetRange(textContentInEngine(f));
        const cache=one(ref,'multiLvlStrCache');
        if (!range?.sheet || children(cache,'ptCount').length &&
            Number(getOoxmlAttribute(one(cache,'ptCount'),'','val'))!==count)
            throw new Error('Multi-level category count does not match the linked series');
        return {f,range:{...range,sheet:range.sheet},levels:children(cache,'lvl')};
    };
    const {range,levels}=source(target);
    const rows=range.end.row-range.start.row+1, cols=range.end.column-range.start.column+1;
    const vertical=rows===count && cols===levels.length;
    const horizontal=cols===count && rows===levels.length;
    if (vertical===horizontal) throw new Error('Ambiguous or unmatched category range dimensions');
    validatedStructureIndex(levelIndex,levels.length,false,'chart category level');
    validatedStructureIndex(pointIndex,count,false,'chart category point');
    const row=vertical ? range.start.row+pointIndex : range.end.row-levelIndex;
    const column=vertical ? range.end.column-levelIndex : range.start.column+pointIndex;
    const cell=sheetColumn(column)+row;
    const prior=staged.sheet(range.sheet)(row,column,staged.pending[range.sheet.toLowerCase()+'!'+cell])?.value;
    if (prior!==expected) throw new Error('Stale or non-text category cell '+cell);
    const aliases=new Set<OoxmlXmlElement | undefined>(), nodes: OoxmlXmlElement[]=[];
    for (const plot of plots) for (const ser of children(plot,'ser')) {
        const ref=children(children(ser,'cat')[0],'multiLvlStrRef')[0];
        if (!ref) continue;
        const f=children(ref,'f')[0], r=f && sheetRange(textContentInEngine(f));
        if (r?.sheet?.toLowerCase()!==range.sheet.toLowerCase() || r.start.row!==range.start.row ||
            r.end.row!==range.end.row || r.start.column!==range.start.column || r.end.column!==range.end.column) continue;
        const peer=source(ser);
        if (peer.levels.length!==levels.length) throw new Error('Shared category ranges have different level counts');
        const points=children(peer.levels[levelIndex],'pt').filter(p=>Number(getOoxmlAttribute(p,'','idx'))===pointIndex);
        if (points.length!==1) throw new Error('A unique existing category point is required for each linked series');
        const v=one(points[0],'v');
        if (textContentInEngine(v)!==expected) throw new Error('Stale chart category cache');
        nodes.push(v);
        aliases.add(f);
    }
    if (!nodes.length) throw new Error('Missing category target');
    for (const f of descendantElementsByLocalName(root,'f')) {
        if (aliases.has(f)) continue;
        const r=sheetRange(textContentInEngine(f));
        if (r?.sheet?.toLowerCase()===range.sheet.toLowerCase() && r.start.column<=column && column<=r.end.column &&
            r.start.row<=row && row<=r.end.row) throw new Error('Category cell overlaps another chart source');
    }
    if (value!==expected) {
        staged.update([{sheet:range.sheet,cell,value}]);
        for (const v of nodes) setElementText(v,value);
    }
}

function patchWordEmbeddedChartSeries(partChanges: WordPartChanges, part: string, root: OoxmlXmlElement, plots: OoxmlXmlElement[], edit: EmbeddedSeries, prefix: string, namespace: string, track = false) {
    const plot = itemAt(plots, validatedStructureIndex(edit.plotIndex, plots.length, false, 'chart plot index'));
    const series = childOoxmlElements(plot).filter(({ name }) => name.localName === 'ser');
    const target = itemAt(series, validatedStructureIndex(edit.seriesIndex, series.length, false, 'chart series index'));
    const numberReference = directDrawingChild(directDrawingChild(target, 'val'), 'numRef');
    const formula = directDrawingChild(numberReference, 'f');
    const previous = formula ? textContentInEngine(formula) : '';
    // Both numCache and ptCount are optional. If a producer left them out,
    // only a bounded one-dimensional local range determines the point count.
    const cache = directDrawingChild(numberReference, 'numCache');
    const declared = directDrawingChild(cache, 'ptCount');
    const raw = declared && getOoxmlAttribute(declared, undefined, 'val')?.trim();
    let count = raw && /^\+?\d+$/u.test(raw) ? Number(raw) : undefined;
    if (!declared) {
        const range = sheetRange(previous);
        if (range?.sheet && (range.start.column === range.end.column || range.start.row === range.end.row)) {
            count = range.end.row - range.start.row + range.end.column - range.start.column + 1;
            for (const point of cache ? childOoxmlElements(cache, namespace, 'pt') : []) {
                const idx = getOoxmlAttribute(point, undefined, 'idx');
                if (!/^\+?\d+$/u.test(idx?.trim() ?? '') || Number(idx) >= count)
                    throw new Error('Chart cache index falls outside its numeric cell reference');
            }
        }
    }
    if (!formula || !previous || count===undefined || !Number.isSafeInteger(count) || count < 1 || count > 100_000)
        throw new Error('The series requires a bounded numeric cell reference and a valid cache count');
    const staged=linkedChartBook(part,partChanges,root);
    if (edit.categoryLevel !== undefined)
        return editWordChartLevel(staged,root,plots,target,count,edit,namespace);
    if (edit.name !== undefined) {
        const ref = directDrawingChild(directDrawingChild(target, 'tx'), 'strRef');
        const f = ref && directDrawingChild(ref, 'f');
        const range = f && sheetRange(textContentInEngine(f));
        if (!range?.sheet || range.start.row !== range.end.row || range.start.column !== range.end.column)
            throw new Error('A linked series name requires one local cell');
        if (edit.values !== undefined || edit.categories !== undefined || edit.valueFormula !== undefined)
            throw new Error('Edit the series name separately from the data');
        const {row,column} = range.start;
        for (const node of descendantElementsByLocalName(root,'f')) {
            if (node === f) continue;
            const other = sheetRange(textContentInEngine(node));
            if (other?.sheet?.toLowerCase() === range.sheet.toLowerCase() && other.start.row <= row && row <= other.end.row
                && other.start.column <= column && column <= other.end.column)
                throw new Error('The series name overlaps another chart source');
        }
        const cell = sheetColumn(column)+row;
        const previous = staged.sheet(range.sheet)(row, column, staged.pending[range.sheet.toLowerCase()+'!'+cell])?.value;
        if (typeof previous !== 'string') throw new Error('The source series label must be text');
        patchChartSeriesName(target,edit.name,prefix,namespace);
        if (edit.name !== previous) staged.update([{sheet:range.sheet,cell,value:edit.name}]);
        return;
    }
    if (edit.categories !== undefined) {
        const labels=edit.categories;
        if (edit.values!==undefined || edit.valueFormula!==undefined || !isList(labels) || labels.length!==count ||
            labels.some(label=>typeof label!=='string' || label.length>32767 || /[\u0000-\u0008\u000b\u000c\u000e-\u001f]/u.test(label))) {
            throw new TypeError('Enter one text label for each existing chart category');
        }
        const category=directDrawingChild(directDrawingChild(target,'cat'),'strRef');
        const source=category && directDrawingChild(category,'f');
        const range=source && sheetRange(textContentInEngine(source));
        if(!range?.sheet || (range.end.column!==range.start.column && range.end.row!==range.start.row) ||
            range.end.column-range.start.column+range.end.row-range.start.row+1!==count)
            throw new Error('Editing categories requires a local one-dimensional text range');
        const matching=new Set<OoxmlXmlElement | undefined>();
        for(const group of plots)for(const ser of childOoxmlElements(group).filter(n=>n.name.localName==='ser')){
            const cat=directDrawingChild(ser,'cat');
            const ref=cat && directDrawingChild(cat,'strRef');
            const f=ref && directDrawingChild(ref,'f');
            const other=f && sheetRange(textContentInEngine(f));
            if(other?.sheet?.toLowerCase()===range.sheet.toLowerCase() &&
                other.start.row===range.start.row && other.start.column===range.start.column &&
                other.end.row===range.end.row && other.end.column===range.end.column)matching.add(f);
        }
        for(const f of descendantElementsByLocalName(root,'f')){
            if(matching.has(f))continue;
            const r=sheetRange(textContentInEngine(f));
            if(r?.sheet?.toLowerCase()===range.sheet.toLowerCase() && r.start.column<=range.end.column &&
                range.start.column<=r.end.column && r.start.row<=range.end.row && range.start.row<=r.end.row)
                throw new Error('The category range overlaps another chart data source');
        }
        const vertical=range.start.column===range.end.column;
        const {sheet}=range;
        const lookup=staged.sheet(sheet);
        const changes=labels.flatMap((value,i)=>{
            const row=range.start.row+(vertical?i:0),column=range.start.column+(vertical?0:i);
            const cell=sheetColumn(column)+row;
            const prior=lookup(row,column,staged.pending[sheet.toLowerCase()+'!'+cell])?.value;
            if(typeof prior!=='string')throw new Error('Chart category source is not a text cell: '+cell);
            return prior===value?[]:[{sheet,cell,value}];
        });
        if(changes.length)staged.update(changes);
        for(const group of plots)for(const ser of childOoxmlElements(group).filter(n=>n.name.localName==='ser')){
            const cat=directDrawingChild(ser,'cat');
            const ref=cat && directDrawingChild(cat,'strRef');
            if(ref && matching.has(directDrawingChild(ref,'f')))patchChartSeriesValues(ser,'cat',labels,false,prefix,namespace);
        }
        return;
    }
    if (edit.valueFormula !== undefined && edit.values !== undefined) throw new TypeError('Change the source range or enter data in a single operation');
    const next = edit.valueFormula === undefined ? previous : edit.valueFormula.trim();
    const sparse = edit.values?.includes(null) ?? false;
    const currentValues = sparse ? readSparseChartValues(staged, next, count, numberReference)
        : readChartWorkbookValues(staged.sheet, next, count, staged.pending);
    const values = edit.values ?? currentValues;
    const valueList:boolean = isList(values);
    if (!valueList || values.length !== count || currentValues.some((v, i) =>
        v === null ? values[i] !== null : !Number.isFinite(values[i]))) {
        throw new TypeError('Enter one finite number for each existing category');
    }
    if (edit.values !== undefined && values.some((value, index) => value !== currentValues[index])) {
        const range = sheetRange(previous);
        if (!range?.sheet) throw new Error('Editing chart values requires a local source range');
        const {sheet} = range;
        const originalFormula = formula;
        const overlap = descendantElementsByLocalName(root, 'f').find(node => {
            if (node === originalFormula) return false;
            const other = sheetRange(textContentInEngine(node));
            return other?.sheet?.toLowerCase() === sheet.toLowerCase()
                && other.start.column <= range.end.column && range.start.column <= other.end.column
                && other.start.row <= range.end.row && range.start.row <= other.end.row;
        });
        if (overlap) throw new Error('Multiple chart sources share these cells. Change the values in the source workbook.');
        const columnSeries = range.start.column === range.end.column;
        const changes = values.flatMap((value, index) => value === null || value === currentValues[index] ? [] : [{
            sheet,
            cell: sheetColumn(range.start.column + (columnSeries ? 0 : index)) + (range.start.row + (columnSeries ? index : 0)),
            value,
        }]);
        staged.update(changes);
    }
    if (track && next !== previous) moveChartPointOverrides(target, previous, next);
    patchChartSeriesValues(target, 'val', values, true, prefix, namespace, sparse);
    setElementText(formula, next);
}

// A null input retains a missing point only when both the source worksheet
// and the chart omit it. Never convert an error or a nonnumeric cell to zero.
function readSparseChartValues(staged: ReturnType<typeof linkedChartBook>, formula: string, count: number, numberReference: OoxmlXmlElement | undefined) {
    const range = sheetRange(formula);
    if (!range?.sheet || range.start.row !== range.end.row && range.start.column !== range.end.column
        || range.end.row-range.start.row+range.end.column-range.start.column+1 !== count)
        throw new Error('The chart source must be a local cell range matching the category count');
    const sheet = range.sheet;
    const lookup = staged.sheet(sheet);
    const cache = directDrawingChild(numberReference,'numCache');
    const points = new Set((cache ? childOoxmlElements(cache) : []).filter(n => n.name.localName === 'pt')
        .map(n => Number(getOoxmlAttribute(n, undefined, 'idx'))));
    const vertical = range.start.column === range.end.column;
    return Array.from({length:count}, (_,i) => {
        const row = range.start.row + (vertical ? i : 0), column = range.start.column + (vertical ? 0 : i);
        const cell = sheetColumn(column)+row;
        const item = lookup(row, column, staged.pending[sheet.toLowerCase()+'!'+cell]);
        if (item === undefined && !points.has(i)) return null;
        if (typeof item?.value !== 'number' || !Number.isFinite(item.value)) throw new Error('The chart source requires a saved numeric value at '+cell);
        return item.value;
    });
}

function updateWordChartEx(root: OoxmlXmlElement, chart: OoxmlXmlElement, command: Extract<WordDocumentEditCommand, { kind: 'word.updateChart' }>, prefix: string, namespaceUri: string): void {
    if (command.plotVisibleOnly !== undefined || command.displayBlanksAs !== undefined) {
        throw new TypeError('ChartEx does not define plotVisibleOnly or displayBlanksAs');
    }
    if (command.title !== undefined) {
        validateDrawingText(command.title, 'chart title');
        let title = directDrawingChild(chart, 'title');
        if (!title) {
            title = chartElement(prefix, namespaceUri, 'title');
            insertBeforeDrawingChildren(chart, title, new Set(['plotArea', 'legend', 'extLst']));
        }
        const text = descendantElementsByLocalName(title, 't')[0]
            ?? descendantElementsByLocalName(title, 'v')[0];
        if (text) {
            setElementText(text, command.title);
        }
        else {
            title.children.unshift(chartElement(prefix, namespaceUri, 'tx', [], [
                chartElement(prefix, namespaceUri, 'txData', [], [
                    chartElement(prefix, namespaceUri, 'v', [], [textNode(command.title)]),
                ]),
            ]));
        }
    }
    if (command.legend !== undefined) {
        let legend = directDrawingChild(chart, 'legend');
        if (!legend) {
            legend = chartElement(prefix, namespaceUri, 'legend');
            insertBeforeDrawingChildren(chart, legend, new Set(['extLst']));
        }
        if (command.legend.position !== undefined) {
            setOoxmlAttribute(legend, ooxmlName('', 'pos', ''), chartLegendPositionValue(command.legend.position));
        }
        if (command.legend.overlay !== undefined) {
            setOoxmlAttribute(legend, ooxmlName('', 'overlay', ''), command.legend.overlay ? '1' : '0');
        }
    }
    const chartData = directDrawingChild(root, 'chartData');
    const plotArea = directDrawingChild(chart, 'plotArea');
    const region = directDrawingChild(plotArea, 'plotAreaRegion');
    if (!chartData || !region)
        throw new Error('ChartEx chartData or plotAreaRegion is missing');
    const plotGroups = new Map<string, OoxmlXmlElement[]>();
    for (const series of childOoxmlElements(region).filter(({ name }) => name.localName === 'series')) {
        const layoutId = getOoxmlAttribute(series, undefined, 'layoutId') ?? 'unknown';
        const group = plotGroups.get(layoutId);
        if (group)
            group.push(series);
        else
            plotGroups.set(layoutId, [series]);
    }
    for (const edit of command.series ?? []) {
        const plots = [...plotGroups.values()];
        const plot = plots[validatedStructureIndex(edit.plotIndex, plots.length, false, 'chart plot index')];
        if (!plot)
            throw new Error(`ChartEx plot does not exist: ${edit.plotIndex}`);
        const series = plot[validatedStructureIndex(edit.seriesIndex, plot.length, false, 'chart series index')];
        if (!series)
            throw new Error(`ChartEx series does not exist: ${edit.seriesIndex}`);
        if (edit.name !== undefined)
            patchChartExSeriesName(series, edit.name, prefix, namespaceUri);
        const data = ensureChartExSeriesData(chartData, series, prefix, namespaceUri);
        if (edit.categories !== undefined) {
            patchChartExDimension(data, 'strDim', 'cat', edit.categories, false, prefix, namespaceUri);
        }
        if (edit.values !== undefined) {
            patchChartExDimension(data, 'numDim', 'val', edit.values, true, prefix, namespaceUri);
        }
        if (edit.xValues !== undefined) {
            patchChartExDimension(data, 'numDim', 'x', edit.xValues, true, prefix, namespaceUri);
        }
        if (edit.yValues !== undefined) {
            patchChartExDimension(data, 'numDim', 'y', edit.yValues, true, prefix, namespaceUri);
        }
        if (edit.bubbleSizes !== undefined) {
            patchChartExDimension(data, 'numDim', 'size', edit.bubbleSizes, true, prefix, namespaceUri);
        }
    }
}
export { tableCellsForExactGridRange, tableCellAtGridColumn, setTableCellVerticalMerge, tableCellVerticalMerge, ensureWordTableGrid, tableRowGridColumnCount, tableCellGridSpan, setTableCellGridSpan, insertWordTableCellAtGridColumn, deleteWordTableCellAtGridColumn, createTableCell, validatedStructureIndex, createPageBreak, insertBodyBlock, patchSectionLayout, insertWordSectionBreak, deleteWordSectionBreak, setWordHeaderFooter, wordPageNumberField, deleteWordHeaderFooter, wordStoryReferenceInsertionIndex, insertWordNote, updateWordNote, updateWordNoteSpecialStory, nextWordSpecialNoteId, deleteWordNote, openWordNotesPart, ensureWordNotesPart, ensureWordSpecialNoteSettings, createWordNoteElement, createWordSpecialNote, requireWordNote, directWordChildrenInEngine, validatedWordNoteText, validatedWordSectionIndex, validatedPageLength, addWordImage, patchWordImageProperties, updateWordChart, updateWordChartEx };
