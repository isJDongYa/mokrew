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
import type { OoxmlQualifiedName } from '@mokrew/document/opc/ooxml/index';
import { itemAt, isList } from '@mokrew/contracts/field-values';
import type { PresentationEdit, PresentationNamespaces } from '../presentationTypes.js';
import type { OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { picturePlacementElement } from './pictureFillMarkup.js';
import { reconcilePptxTextRelationships } from './editorTextTransition.js';
import { preparePptxPictureFill } from '../compiler/shapePictureFill.js';
import { pptxCropPercentage } from './coordinates.js';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import {
  replaceTextBodyCharacters, referencedPptxRelationshipIds, textPaintElement, slideEditContext,
  requiredShape, shapeLockEnabled, assertShapeUnlocked, explicitShapeTransform, replaceTextBodyParagraphs,
  ensureTransform, setSolidFill, solidFillElement, removeFillChildren, distributeText, setElementText,
  validateParagraphs, insertBeforeNamedChildren, removeNode, elementChildren, firstChildInNamespace,
  firstChild, allDescendants, firstDescendant, attribute, elementText, validatedId, nonemptyString,
  requiredBoolean, paragraphElement,
} from './editorXmlSupport.js';
import {
  cloneOoxmlNode, ooxmlElement, ooxmlName, serializeOoxmlXml, setOoxmlAttribute,
} from '@mokrew/document/opc/ooxml/xmlAst';
import { cropDrawingFrame, localDrawingBounds, validatedDrawingCrop } from '../editor/drawingFrame.js';
import { replaceEditableCharacters, writePptxCellTextRange } from '../editor/textRange.js';
import { pptxTableMarginInEmu } from './tableTracks.js';
import { PPTX_TABLE_CELL_LINES, PPTX_TABLE_FILLS } from './tablePaint.js';

export function applyPptxImageCropEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  const context = slideEditContext(entries, command.slideId);
  const picture = requiredShape(context.slideRoot, command.shapeId);
  if (picture.name.localName !== 'pic') throw new TypeError(`PPTX shape is not an image: ${command.shapeId}`);
  assertShapeUnlocked(picture, 'noCrop', 'cropping');
  const crop = validatedDrawingCrop(command.crop);
  const blipFill = firstChild(picture, 'blipFill');
  if (!blipFill) throw new Error(`PPTX image has no blipFill: ${command.shapeId}`);
  const existing = firstChild(blipFill, 'srcRect');
  if (command.frame !== undefined) {
    assertShapeUnlocked(picture, 'noMove', 'moving a crop frame');
    assertShapeUnlocked(picture, 'noResize', 'resizing a crop frame');
  }
  if (command.frame !== undefined || command.resizeFrame === true && !shapeLockEnabled(picture, 'noMove') && !shapeLockEnabled(picture, 'noResize')) {
    function percent(side: string) {
      const value = attribute(existing, side) ?? '0';
      return value.endsWith('%') ? Number(value.slice(0, -1)) : Number(value) / 1000;
    }
    const previous = { left: percent('l'), top: percent('t'), right: percent('r'), bottom: percent('b') };
    const source = explicitShapeTransform(picture);
    const transform = ensureTransform(picture, context.inspection.profile);
    const truthy = (key: string) => ['1', 'true', 'on'].includes(attribute(transform, key) ?? '');
    const shape = { bounds: source, rotation: source.rotation, flipHorizontal: truthy('flipH'), flipVertical: truthy('flipV') };
    const frame = command.frame === undefined ? cropDrawingFrame(shape, previous, crop) : localDrawingBounds(shape, command.frame);
    const offset = firstChild(transform, 'off'), extent = firstChild(transform, 'ext');
    if (!offset || !extent) throw new Error('PPTX crop needs a complete picture transform');
    for (const [element, fields] of [[offset, { x: frame.x, y: frame.y }], [extent, { cx: frame.width, cy: frame.height }]] as const) {
      for (const [name, value] of Object.entries(fields)) setOoxmlAttribute(element, ooxmlName('', name, ''), String(value));
    }
  }
  if (Object.values(crop).every((value) => value === 0)) {
    if (existing) removeNode(blipFill, existing);
  }
  else {
    const attributes = Object.entries({ l: crop.left, t: crop.top, r: crop.right, b: crop.bottom })
      .filter(([, value]) => value !== 0)
      .map(([localName, value]) => ({ name: ooxmlName('', localName, ''), value: pptxCropPercentage(value, context.inspection.profile.drawingml) }));
    const drawing = context.inspection.profile.drawingml;
    const sourceRectangle = ooxmlElement(ooxmlName('a', 'srcRect', drawing), [
      { name: ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), value: drawing }, ...attributes,
    ]);
    if (existing) blipFill.children.splice(blipFill.children.indexOf(existing), 1, sourceRectangle);
    else insertBeforeNamedChildren(blipFill, sourceRectangle, ['tile', 'stretch']);
  }
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

export function applyPptxImageFillModeEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  const context = slideEditContext(entries, command.slideId);
  const picture = requiredShape(context.slideRoot, command.shapeId);
  if (picture.name.localName !== 'pic') throw new TypeError(`PPTX shape is not an image: ${command.shapeId}`);
  assertShapeUnlocked(picture, 'noCrop', 'picture fill editing');
  if (command.fillMode !== 'tile' && command.fillMode !== 'stretch') {
    throw new TypeError('PPTX image fill mode must be tile or stretch');
  }
  const blipFill = firstChild(picture, 'blipFill');
  if (!blipFill) throw new Error(`PPTX image has no blipFill: ${command.shapeId}`);
  const existingModes = elementChildren(blipFill).filter(({ name }) => name.localName === 'tile' || name.localName === 'stretch');
  const firstExistingIndex = existingModes.length > 0 ? blipFill.children.indexOf(itemAt(existingModes, 0)) : -1;
  for (const existing of existingModes) removeNode(blipFill, existing);
  const fillMode = picturePlacementElement(context.inspection.profile,command.fillMode==='tile' ? command.tile : undefined);
  if (firstExistingIndex >= 0) blipFill.children.splice(Math.min(firstExistingIndex, blipFill.children.length), 0, fillMode);
  else insertBeforeNamedChildren(blipFill, fillMode, ['extLst']);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

// A cell may have properties and extensions without a text body.
function ensureCellTextBody(cell: OoxmlXmlElement, profile: PresentationNamespaces) {
  const body = firstChildInNamespace(cell, 'txBody', profile.drawingml);
  if (body) return body;
  const name = (local: string) => ooxmlName(cell.name.prefix, local, profile.drawingml);
  const created = ooxmlElement(name('txBody'), [], [
    ooxmlElement(name('bodyPr')), ooxmlElement(name('lstStyle')),
  ]);
  insertBeforeNamedChildren(cell, created, ['tcPr', 'extLst']);
  return created;
}

export function applyPptxTableCellTextEdit(entries: Map<string, Uint8Array>, command: PresentationEdit, writeLinks: typeof import('../compiler/textBody.js').writeTextRelationships) {
  const context = slideEditContext(entries, command.slideId);
  const frame = requiredShape(context.slideRoot, command.shapeId);
  if (frame.name.localName !== 'graphicFrame') throw new TypeError(`PPTX shape is not a table: ${command.shapeId}`);
  const table = firstDescendant(frame, 'tbl');
  if (!table) throw new TypeError(`PPTX graphic frame is not a table: ${command.shapeId}`);
  const cellId = validatedId(command.cellId, 'cellId');
  const cells = elementChildren(table, 'tr').flatMap((row, rowIndex: number) => elementChildren(row, 'tc')
    .map((cell, columnIndex: number) => ({ cell, id: `${command.shapeId}:cell:${rowIndex}:${columnIndex}` })));
  const target = cells.find(({ id }) => id === cellId)?.cell;
  if (!target) throw new Error(`PPTX table cell was not found: ${cellId}`);
  const textBody = command.kind === 'presentation.setTableCellText'
    ? ensureCellTextBody(target, context.inspection.profile)
    : firstChildInNamespace(target, 'txBody', context.inspection.profile.drawingml);
  if (!textBody) throw new Error(`PPTX table cell has no text body: ${cellId}`);
  const oldLinks = referencedPptxRelationshipIds(textBody);
  if (command.kind === 'presentation.setTableCellCharacters' && command.replacements !== undefined) {
    assertShapeUnlocked(frame, 'noSelect', 'table text editing');
    assertShapeUnlocked(frame, 'noTextEdit', 'table text editing');
    replaceEditableCharacters(textBody, { rootName: context.slideRoot.name, scope: context.slideRoot.attributes },
      context.inspection.profile, command.replacements);
  } else if (command.kind === 'writeTableCellTextRange') {
    if (!command.commandKind) throw new TypeError('PPTX table text edit has no command kind');
    writePptxCellTextRange(textBody, { ...command, kind: command.commandKind }, context.inspection.profile);
  }
  else if (command.kind === 'presentation.setTableCellCharacters') replaceTextBodyCharacters(textBody, command.paragraphs);
  else replaceTextBodyParagraphs(textBody, validateParagraphs(command.paragraphs), context.inspection.profile);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  writeLinks?.(context, textBody, oldLinks, command.textPictureAssets, command.textLinks);
}

export function applyPptxTableCellStyleEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  const context = slideEditContext(entries, command.slideId);
  const frame = requiredShape(context.slideRoot, command.shapeId);
  if (frame.name.localName !== 'graphicFrame') throw new TypeError(`PPTX shape is not a table: ${command.shapeId}`);
  const table = firstDescendant(frame, 'tbl');
  if (!table) throw new TypeError(`PPTX graphic frame is not a table: ${command.shapeId}`);
  const matrix = tableCellMatrix(table);
  const position = tableCellPosition(command.cellId, command.shapeId, matrix);
  const cell = itemAt(itemAt(matrix, position.row), position.column);
  const fields = ['marginLeft', 'marginRight', 'marginTop', 'marginBottom', 'verticalAlignment', 'textDirection', 'fill'] as const;
  if (!fields.some((field) => command[field] !== undefined)) {
    throw new TypeError('PPTX table-cell style edit must contain at least one property');
  }
  let properties = firstChild(cell, 'tcPr');
  if (!properties) {
    properties = ooxmlElement(ooxmlName('a', 'tcPr', context.inspection.profile.drawingml));
    insertBeforeNamedChildren(cell, properties, ['extLst']);
  }
  for (const [field, attributeName] of [
    ['marginLeft', 'marL'], ['marginRight', 'marR'], ['marginTop', 'marT'], ['marginBottom', 'marB'],
  ] as const) {
    if (command[field] === undefined) continue;
    const value = command[field] === null ? undefined : String(pptxTableMarginInEmu(command[field], field));
    setOoxmlAttribute(properties, ooxmlName('', attributeName, ''), value);
  }
  if (command.verticalAlignment !== undefined) {
    const values: Record<string, string> = { top: 't', middle: 'ctr', bottom: 'b', justified: 'just', distributed: 'dist' };
    const value = command.verticalAlignment === null ? undefined : values[command.verticalAlignment];
    if (command.verticalAlignment !== null && !value) throw new TypeError(`Unsupported PPTX table-cell vertical alignment: ${command.verticalAlignment}`);
    setOoxmlAttribute(properties, ooxmlName('', 'anchor', ''), value);
  }
  if (command.textDirection !== undefined) {
    const values: Record<string, string> = {
      horizontal: 'horz', vertical: 'vert', vertical270: 'vert270', eastAsianVertical: 'eaVert',
      mongolianVertical: 'mongolianVert', wordArtVertical: 'wordArtVert', wordArtVerticalRtl: 'wordArtVertRtl',
    };
    const value = command.textDirection === null ? undefined : values[command.textDirection];
    if (command.textDirection !== null && !value) throw new TypeError(`Unsupported PPTX table-cell text direction: ${command.textDirection}`);
    setOoxmlAttribute(properties, ooxmlName('', 'vert', ''), value);
  }
  if (command.fill !== undefined) {
    if (command.fill === null) removeFillChildren(properties);
    else setSolidFill(properties, command.fill, context.inspection.profile);
  }
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

export function applyPptxTableRangeEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  const context = slideEditContext(entries, command.slideId);
  const frame = requiredShape(context.slideRoot, command.shapeId);
  if (frame.name.localName !== 'graphicFrame') throw new TypeError(`PPTX shape is not a table: ${command.shapeId}`);
  const table = firstDescendant(frame, 'tbl');
  if (!table) throw new TypeError(`PPTX graphic frame is not a table: ${command.shapeId}`);
  const matrix = tableCellMatrix(table);
  const start = tableCellPosition(command.startCellId, command.shapeId, matrix);
  const values = validateTablePasteValues(command.values);
  if (start.row + values.length > matrix.length || start.column + itemAt(values, 0).length > itemAt(matrix, 0).length) {
    throw new RangeError('PPTX pasted table range is outside the table');
  }
  const targets = values.flatMap((rowValues, rowOffset) => rowValues.map((value, columnOffset) => ({
    value, cell: itemAt(matrix, start.row + rowOffset)[start.column + columnOffset],
  })));
  if (targets.some(({ cell }) => tableCellIsMerged(cell))) throw new Error('PPTX pasted table range overlaps a merged cell');
  for (const { cell, value } of targets) setTableCellPlainText(cell, value, context.inspection.profile);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

export function writePptxTableCellPaint(entries: Map<string, Uint8Array>, edit: PresentationEdit) {
  const { slideId, shapeId, cellPatches: cells, imageAsset: asset } = edit;
  const context = slideEditContext(entries, slideId);
  const frame = requiredShape(context.slideRoot, shapeId);
  const { profile } = context.inspection;
  const drawing = profile.drawingml;
  const graphics = firstChildInNamespace(frame, 'graphic', drawing);
  const data = firstChildInNamespace(graphics, 'graphicData', drawing);
  const table = firstChildInNamespace(data, 'tbl', drawing);
  if (frame.name.localName !== 'graphicFrame' || !table) throw new TypeError(`PPTX shape is not a table: ${shapeId}`);
  const matrix = tableCellMatrix(table);
  if (!cells) throw new TypeError('Missing PPTX table paint cells');
  const previousIds = new Set<string>(), relationships: Parameters<typeof preparePptxPictureFill>[4] = [];
  let picture: OoxmlXmlElement | undefined;
  const borderNames = Object.values(PPTX_TABLE_CELL_LINES);
  const name = (local: string) => ooxmlName('a', local, drawing);
  const prop = (key: string, value: string) => ({ name: ooxmlName('', key, ''), value });
  const declareDrawing = (node: OoxmlXmlElement) => {
    setOoxmlAttribute(node, ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), drawing);
    return node;
  };
  const remove = (node: OoxmlXmlElement, localNames: readonly string[]) => {
    for (const child of elementChildren(node)) {
      if (child.name.namespaceUri === drawing && localNames.includes(child.name.localName)) removeNode(node, child);
    }
  };
  type CellPatch = import('./tablePaint.js').TableCellPatch;
  const fillElement = (fill: Exclude<NonNullable<CellPatch['fill']>,{kind:'image'}> | NonNullable<CellPatch['borders'][string]>) => {
    if (fill.kind === 'gradient' || fill.kind === 'pattern') {
      const element = textPaintElement(fill, profile);
      if (element?.kind !== 'element') throw new Error('Missing table paint');
      return element;
    }
    if (fill.kind === 'none') return ooxmlElement(name('noFill'));
    const transparency = 'transparency' in fill ? fill.transparency : undefined;
    if (!('scheme' in fill) || !fill.scheme) {
      if (!fill.color) throw new Error('Missing table paint color');
      return solidFillElement(fill.color, transparency, profile);
    }
    const transforms = transparency === undefined ? [] : [
      ooxmlElement(name('alpha'), [prop('val', String(Math.round((100 - transparency) * 1000)))]),
    ];
    return ooxmlElement(name('solidFill'), [], [ooxmlElement(name('schemeClr'), [prop('val', fill.scheme)], transforms)]);
  };
  for (const { row, column, fill, borders } of cells) {
    const cell = itemAt(itemAt(matrix, row), column);
    const lines = Object.entries(borders);
    let properties = firstChildInNamespace(cell, 'tcPr', drawing);
    if (!properties) {
      if (!fill && !lines.some(([, line]) => line)) continue;
      properties = declareDrawing(ooxmlElement(name('tcPr')));
      insertBeforeNamedChildren(cell, properties, ['extLst']);
    }
    if (fill !== undefined) {
      const previous = firstChildInNamespace(properties, 'blipFill', drawing);
      // Imported pictures can also be referenced by opaque compatibility data.
      // Retire only relationships allocated by our table editor.
      if (previous) for (const id of referencedPptxRelationshipIds(previous)) {
        if (id.startsWith('rIdMokrewTable')) previousIds.add(id);
      }
      if (fill?.kind === 'image') {
        if (!picture) {
          picture = preparePptxPictureFill(context, previous, fill, asset, relationships);
          setOoxmlAttribute(picture, ooxmlName('xmlns', 'r', OOXML_NAMESPACE.xmlns), profile.relationshipAttributes);
        }
        remove(properties, PPTX_TABLE_FILLS);
        insertBeforeNamedChildren(properties, declareDrawing(cloneOoxmlNode(picture)), ['extLst']);
      } else {
        remove(properties, PPTX_TABLE_FILLS);
        if (fill) insertBeforeNamedChildren(properties, declareDrawing(fillElement(fill)), ['extLst']);
      }
    }
    for (const [side, line] of lines) {
      const local = Object.entries(PPTX_TABLE_CELL_LINES).find(([key]) => key === side)?.[1];
      if (!local) throw new TypeError('Invalid PPTX table border ' + side);
      remove(properties, [local]);
      if (!line) continue;
      const children = [fillElement(line)];
      const attributes: { name: OoxmlQualifiedName; value: string }[] = [];
      if (typeof line === 'object' && 'kind' in line && line.kind === 'solid') {
        if (!('width' in line) || typeof line.width !== 'number' || !('dash' in line) || typeof line.dash !== 'string') {
          throw new Error('Invalid PPTX table border');
        }
        attributes.push(prop('w', String(Math.round(line.width * 12700))));
        children.push(ooxmlElement(name('prstDash'), [prop('val', line.dash)]));
      }
      insertBeforeNamedChildren(properties, declareDrawing(ooxmlElement(name(local), attributes, children)),
        [...borderNames.slice(borderNames.indexOf(local) + 1), 'cell3D', ...PPTX_TABLE_FILLS, 'extLst']);
    }
  }
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  if (previousIds.size || relationships.length) reconcilePptxTextRelationships(context, previousIds, relationships);
}

export function applyPptxTableStyleEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  const context = slideEditContext(entries, command.slideId);
  const frame = requiredShape(context.slideRoot, command.shapeId);
  if (frame.name.localName !== 'graphicFrame') throw new TypeError(`PPTX shape is not a table: ${command.shapeId}`);
  const table = firstDescendant(frame, 'tbl');
  if (!table) throw new TypeError(`PPTX graphic frame is not a table: ${command.shapeId}`);
  const options = [
    ['firstRow', 'firstRow'],
    ['firstColumn', 'firstCol'],
    ['lastRow', 'lastRow'],
    ['lastColumn', 'lastCol'],
    ['bandedRows', 'bandRow'],
    ['bandedColumns', 'bandCol'],
    ['rightToLeft', 'rtl'],
  ] as const;
  if (command.styleId === undefined && !options.some(([field]) => command[field] !== undefined)) {
    throw new TypeError('PPTX table style edit must contain at least one property');
  }
  let properties = firstChild(table, 'tblPr');
  if (!properties) {
    properties = ooxmlElement(ooxmlName('a', 'tblPr', context.inspection.profile.drawingml));
    insertBeforeNamedChildren(table, properties, ['tblGrid', 'tr']);
  }
  if (command.styleId !== undefined) {
    const existing = firstChild(properties, 'tableStyleId');
    if (command.styleId === null) {
      if (existing) removeNode(properties, existing);
    } else {
      const styleId = nonemptyString(command.styleId, 'table style GUID');
      if (!/^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/iu.test(styleId)) {
        throw new TypeError('PPTX table style GUID must use the canonical braced GUID form');
      }
      const inline = firstChild(properties, 'tableStyle');
      if (inline) removeNode(properties, inline);
      const style = existing ?? ooxmlElement(ooxmlName('a', 'tableStyleId', context.inspection.profile.drawingml));
      setElementText(style, styleId);
      if (!existing) insertBeforeNamedChildren(properties, style, ['extLst']);
    }
  }
  for (const [field, attributeName] of options) {
    if (command[field] === undefined) continue;
    setOoxmlAttribute(properties, ooxmlName('', attributeName, ''), requiredBoolean(command[field], field) ? '1' : '0');
  }
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

export function writePptxMergedCellParagraphs(table: OoxmlXmlElement, matrix: OoxmlXmlElement[][], change: NonNullable<PresentationEdit['mergedText']>, profile: PresentationNamespaces) {
  const tableRows = elementChildren(table, 'tr');
  const paragraphs = change.donors.flatMap(({ row, column }) => {
    const cell = itemAt(matrix, row)[column];
    const body = firstChild(cell, 'txBody');
    return elementChildren(body, 'p').map(paragraph => {
      const copy = cloneOoxmlNode(paragraph);
      const namespaces = new Set<string>(copy.attributes.filter(item => item.name.namespaceUri === OOXML_NAMESPACE.xmlns).map(item => item.name.qualifiedName));
      for (const node of [body, cell, tableRows[row]]) for (const item of node?.attributes ?? []) {
        if (item.name.namespaceUri !== OOXML_NAMESPACE.xmlns || namespaces.has(item.name.qualifiedName)) continue;
        namespaces.add(item.name.qualifiedName);
        setOoxmlAttribute(copy, item.name, item.value);
      }
      return copy;
    });
  });
  const body = ensureCellTextBody(itemAt(itemAt(matrix, change.row), change.column), profile);
  const firstParagraph = elementChildren(body, 'p')[0];
  const insertion = firstParagraph ? body.children.indexOf(firstParagraph) : body.children.length;
  body.children = body.children.filter(node => !originalParagraph(node));
  body.children.splice(insertion, 0, ...paragraphs);
}

function originalParagraph(node: OoxmlXmlNode) {
  return node.kind === 'element' && node.name.localName === 'p';
}

export function tableCellMatrix(table: OoxmlXmlElement) {
  const rows = elementChildren(table, 'tr').map((row) => elementChildren(row, 'tc'));
  const width = elementChildren(firstChild(table, 'tblGrid'), 'gridCol').length;
  if (rows.length === 0 || width === 0 || rows.some((row) => row.length !== width)) throw new Error('PPTX table grid and row cell counts are inconsistent');
  return rows;
}

function tableCellPosition(value: string | undefined, shapeId: string | undefined, matrix: OoxmlXmlElement[][]) {
  const id = validatedId(value, 'cellId');
  const prefix = `${shapeId}:cell:`;
  const parts = id.startsWith(prefix) ? id.slice(prefix.length).split(':') : [];
  const row = Number(parts.length === 2 ? parts[0] : Number.NaN), column = Number(parts.length === 2 ? parts[1] : Number.NaN);
  if (!Number.isSafeInteger(row) || !Number.isSafeInteger(column) || !matrix[row]?.[column]) throw new Error(`PPTX table cell was not found: ${id}`);
  return { row, column };
}

function tableCellIsMerged(cell: OoxmlXmlElement | undefined) {
  return Number(attribute(cell, 'rowSpan') ?? 1) !== 1 || Number(attribute(cell, 'gridSpan') ?? 1) !== 1
    || ['1', 'true'].includes(attribute(cell, 'hMerge') ?? '') || ['1', 'true'].includes(attribute(cell, 'vMerge') ?? '');
}

function validateTablePasteValues(value: PresentationEdit['values']) {
  if (!isList(value) || value.length === 0 || value.length > 1_000) {
    throw new TypeError('PPTX pasted table values must be a non-empty matrix with at most 1000 rows');
  }
  let width: number | undefined;
  let characters = 0;
  return value.map((row: readonly string[], rowIndex) => {
    if (!isList(row) || row.length === 0 || row.length > 1_000) throw new TypeError(`PPTX pasted table row ${rowIndex} is invalid`);
    if (width === undefined) width = row.length;
    else if (row.length !== width) throw new TypeError('PPTX pasted table values must be rectangular');
    return row.map((cell: string, columnIndex) => {
      if (typeof cell !== 'string') throw new TypeError(`PPTX pasted table value ${rowIndex}:${columnIndex} must be text`);
      characters += cell.length;
      if (characters > 1_000_000) throw new RangeError('PPTX pasted table values exceed 1000000 characters');
      return cell;
    });
  });
}

function setTableCellPlainText(cell: OoxmlXmlElement | undefined, value: string, profile: PresentationNamespaces) {
  if (!cell) throw new Error('PPTX table text target is missing');
  const textBody = ensureCellTextBody(cell, profile);
  const textElements = allDescendants(textBody).filter(({ name }) => name.localName === 't');
  if (textElements.length === 0) {
    const first = firstChildInNamespace(textBody, 'p', profile.drawingml);
    const paragraph = { runs: [{ text: value }] };
    if (!first) return replaceTextBodyParagraphs(textBody, [paragraph], profile);
    // Retain the empty paragraph's own defaults, language and ending run properties.
    const run = firstChild(paragraphElement(paragraph, profile), 'r');
    if (!run) return replaceTextBodyParagraphs(textBody, [paragraph], profile);
    setOoxmlAttribute(run, ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), profile.drawingml);
    insertBeforeNamedChildren(first, run, ['endParaRPr']);
    return;
  }
  distributeText(textElements, value, textElements.map(elementText));
}

export function clearTableCell(cell: OoxmlXmlElement | undefined, profile: PresentationNamespaces) {
  const textBody = firstChildInNamespace(cell, 'txBody', profile.drawingml);
  if (textBody) replaceTextBodyParagraphs(textBody, [{ runs: [{ text: '' }] }], profile);
}
