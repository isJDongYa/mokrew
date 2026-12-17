// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pptx/src/pptxRuntime/presentation/editorImagesTables.mjs
import * as path from 'node:path';
import { picturePlacementElement } from './pictureFillMarkup.js';
import { reconcilePptxTextRelationships } from './editorTextTransition.js';
import { preparePptxPictureFill } from '../compiler/shapePictureFill.js';
import { pptxCropPercentage } from './coordinates.js';
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { replaceTextBodyCharacters, referencedPptxRelationshipIds, textPaintElement } from './editorXmlSupport.js';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import {
  cloneOoxmlNode,
  ooxmlElement,
  ooxmlName,
  parseOoxmlXml,
  serializeOoxmlXml,
  setOoxmlAttribute,
} from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectPptxPackage, pptxRelationshipsFor } from './package.js';
import { groupTopLevelPptxShapes, ungroupTopLevelPptxShape } from './shapeGrouping.js';
import { createPptxTableGraphicFrame } from './tableCreation.js';
import { createPptxChart } from './chartCreation.js';
import { cropDrawingFrame, localDrawingBounds, validatedDrawingCrop } from '../editor/drawingFrame.js';
import { replaceEditableCharacters, writePptxCellTextRange } from '../editor/textRange.js';
import { arrangeTopLevelPptxShapes } from './shapeArrangement.js';
import { validatePptxTransitionEffect } from './transitionValidation.js';
import { distributePptxTableTracks, pptxTableMarginInEmu, preparePptxTableTrackClone, resizedPptxTableHeight, validatePptxTableTrackSizes } from './tableTracks.js';
import { normalizePptxTablePaint, PPTX_TABLE_CELL_LINES, PPTX_TABLE_FILLS, pptxTablePaintRegion } from './tablePaint.js';
import { SLIDE_CONTENT_TYPE, NOTES_CONTENT_TYPE, COMMENTS_CONTENT_TYPE, COMMENT_AUTHORS_CONTENT_TYPE, LEGACY_COMMENT_PRESENCE_EXTENSION_URI, CHART_CONTENT_TYPE, IMAGE_FORMATS, VIDEO_FORMATS, AUDIO_FORMATS, SLIDE_SIZE_TYPES, CATEGORY_VALUE_CHARTS, INSERTABLE_PRESET_SHAPES, INSERTABLE_CONNECTOR_PRESETS, BASIC_ENTRANCE_ANIMATIONS, ANIMATION_TRIGGER_NODE_TYPES, SAFE_PPTX_TEXT_ACTIONS, PPTX_RELATIVE_SHAPE_ACTIONS, SECTION_EXTENSION_URI, MEDIA_EXTENSION_URI, MEDIA_RELATIONSHIP_TYPE } from './editorConstants.js';
import { slideEditContext, requiredSlide, requiredShape, drawingLockContext, setShapeLocks, directShapeIdentity, shapeLockEnabled, assertShapeUnlocked, explicitShapeTransform, assertShapeTransformUnlocked, selectedTopLevelShapes, assertShapeArrangementUnlocked, projectedArrangementBounds, allShapeNodes, shapeIdentity, placeholderType, ensureTextBody, createTextBody, replaceTextBodyParagraphs, paragraphElement, textCharacterPropertiesElement, tabStopListElement, highlightElement, runHyperlinkElement, textSpacingElement, bulletElement, textElement, ensureTransform, transformElement, ensureShapeProperties, setSolidFill, solidFillElement, setLine, removeFillChildren, replaceOrderedChildren, replaceString, distributeText, setElementText, validateParagraphs, validateBounds, allocateSlideId, allocateShapeId, allocateRelationshipId, allocateSiblingPart, allocatePart, relationshipPart, relativeTarget, deletePart, insertionPosition, existingPosition, insertElementAt, insertBeforeNamedChildren, ensureChild, findParent, removeNode, root, elementChildren, elementChildrenInNamespace, firstChildInNamespace, firstChild, allDescendants, descendants, firstDescendant, attribute, elementText, paragraphAlignment, validateColor, validatedId, nonemptyString, string, safeInteger, positiveSafeInteger, nonnegativeInteger, finite, textCoordinate32, positiveFinite, nonnegativeFinite, requiredBoolean, xmlToken } from './editorXmlSupport.js';
export function applyPptxImageCropEdit(entries, command) {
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
    function percent(side) {
      const value = attribute(existing, side) ?? '0';
      return value.endsWith('%') ? Number(value.slice(0, -1)) : Number(value) / 1000;
    }
    const previous = { left: percent('l'), top: percent('t'), right: percent('r'), bottom: percent('b') };
    const source = explicitShapeTransform(picture);
    const transform = ensureTransform(picture, context.inspection.profile);
    const truthy = key => ['1', 'true', 'on'].includes(attribute(transform, key));
    const shape = { bounds: source, rotation: source.rotation, flipHorizontal: truthy('flipH'), flipVertical: truthy('flipV') };
    const frame = command.frame === undefined ? cropDrawingFrame(shape, previous, crop) : localDrawingBounds(shape, command.frame);
    const offset = firstChild(transform, 'off'), extent = firstChild(transform, 'ext');
    for (const [element, fields] of [[offset, { x: frame.x, y: frame.y }], [extent, { cx: frame.width, cy: frame.height }]]) {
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

export function applyPptxImageFillModeEdit(entries, command) {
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
  const firstExistingIndex = existingModes.length > 0 ? blipFill.children.indexOf(existingModes[0]) : -1;
  for (const existing of existingModes) removeNode(blipFill, existing);
  const fillMode = picturePlacementElement(context.inspection.profile,command.fillMode==='tile' ? command.tile : undefined);
  if (firstExistingIndex >= 0) blipFill.children.splice(Math.min(firstExistingIndex, blipFill.children.length), 0, fillMode);
  else insertBeforeNamedChildren(blipFill, fillMode, ['extLst']);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}


export function applyPptxTableCellTextEdit(entries, command, writeLinks) {
  const context = slideEditContext(entries, command.slideId);
  const frame = requiredShape(context.slideRoot, command.shapeId);
  if (frame.name.localName !== 'graphicFrame') throw new TypeError(`PPTX shape is not a table: ${command.shapeId}`);
  const table = firstDescendant(frame, 'tbl');
  if (!table) throw new TypeError(`PPTX graphic frame is not a table: ${command.shapeId}`);
  const cellId = validatedId(command.cellId, 'cellId');
  const cells = elementChildren(table, 'tr').flatMap((row, rowIndex) => elementChildren(row, 'tc')
    .map((cell, columnIndex) => ({ cell, id: `${command.shapeId}:cell:${rowIndex}:${columnIndex}` })));
  const target = cells.find(({ id }) => id === cellId)?.cell;
  if (!target) throw new Error(`PPTX table cell was not found: ${cellId}`);
  const textBody = firstChild(target, 'txBody');
  if (!textBody) throw new Error(`PPTX table cell has no text body: ${cellId}`);
  const oldLinks = referencedPptxRelationshipIds(textBody);
  if (command.kind === 'presentation.setTableCellCharacters' && command.replacements !== undefined) {
    assertShapeUnlocked(frame, 'noSelect', 'table text editing');
    assertShapeUnlocked(frame, 'noTextEdit', 'table text editing');
    replaceEditableCharacters(textBody, { rootName: context.slideRoot.name, scope: context.slideRoot.attributes },
      context.inspection.profile, command.replacements);
  } else if (command.kind === 'writeTableCellTextRange') writePptxCellTextRange(textBody, { ...command, kind: command.commandKind }, context.inspection.profile);
  else if (command.kind === 'presentation.setTableCellCharacters') replaceTextBodyCharacters(textBody, command.paragraphs);
  else replaceTextBodyParagraphs(textBody, validateParagraphs(command.paragraphs), context.inspection.profile);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  writeLinks?.(context, textBody, oldLinks, command.textPictureAssets, command.textLinks);
}

export function applyPptxTableCellStyleEdit(entries, command) {
  const context = slideEditContext(entries, command.slideId);
  const frame = requiredShape(context.slideRoot, command.shapeId);
  if (frame.name.localName !== 'graphicFrame') throw new TypeError(`PPTX shape is not a table: ${command.shapeId}`);
  const table = firstDescendant(frame, 'tbl');
  if (!table) throw new TypeError(`PPTX graphic frame is not a table: ${command.shapeId}`);
  const matrix = tableCellMatrix(table);
  const position = tableCellPosition(command.cellId, command.shapeId, matrix);
  const cell = matrix[position.row][position.column];
  const fields = ['marginLeft', 'marginRight', 'marginTop', 'marginBottom', 'verticalAlignment', 'textDirection', 'fill'];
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
  ]) {
    if (command[field] === undefined) continue;
    const value = command[field] === null ? undefined : String(pptxTableMarginInEmu(command[field], field));
    setOoxmlAttribute(properties, ooxmlName('', attributeName, ''), value);
  }
  if (command.verticalAlignment !== undefined) {
    const values = { top: 't', middle: 'ctr', bottom: 'b', justified: 'just', distributed: 'dist' };
    const value = command.verticalAlignment === null ? undefined : values[command.verticalAlignment];
    if (command.verticalAlignment !== null && !value) throw new TypeError(`Unsupported PPTX table-cell vertical alignment: ${command.verticalAlignment}`);
    setOoxmlAttribute(properties, ooxmlName('', 'anchor', ''), value);
  }
  if (command.textDirection !== undefined) {
    const values = {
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

export function applyPptxTableRangeEdit(entries, command) {
  const context = slideEditContext(entries, command.slideId);
  const frame = requiredShape(context.slideRoot, command.shapeId);
  if (frame.name.localName !== 'graphicFrame') throw new TypeError(`PPTX shape is not a table: ${command.shapeId}`);
  const table = firstDescendant(frame, 'tbl');
  if (!table) throw new TypeError(`PPTX graphic frame is not a table: ${command.shapeId}`);
  const matrix = tableCellMatrix(table);
  const start = tableCellPosition(command.startCellId, command.shapeId, matrix);
  const values = validateTablePasteValues(command.values);
  if (start.row + values.length > matrix.length || start.column + values[0].length > matrix[0].length) {
    throw new RangeError('PPTX pasted table range is outside the table');
  }
  const targets = values.flatMap((rowValues, rowOffset) => rowValues.map((value, columnOffset) => ({
    value, cell: matrix[start.row + rowOffset][start.column + columnOffset],
  })));
  if (targets.some(({ cell }) => tableCellIsMerged(cell))) throw new Error('PPTX pasted table range overlaps a merged cell');
  for (const { cell, value } of targets) setTableCellPlainText(cell, value, context.inspection.profile);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

export function applyPptxTablePaintEdit(entries, command) {
  const { context, matrix, table } = tablePaintContext(entries, command.slideId, command.shapeId);
  if (command.kind === 'presentation.clearTableDirectStyle') {
    const cells = matrix.flatMap((row, rowIndex) => row.map((_, column) => ({
      row: rowIndex, column, fill: null,
      borders: Object.fromEntries(Object.keys(PPTX_TABLE_CELL_LINES).map(side => [side, null])),
    })));
    if (command.cellId === undefined) return writeTablePaintCells(context, matrix, cells);
    const { row, column } = tableCellPosition(command.cellId, command.shapeId, matrix);
    const cell = matrix[row][column];
    if (['hMerge','vMerge'].some(k => ['1','true'].includes(attribute(cell,k)))) throw new Error('PPTX table paint needs a visible cell');
    const rows = Number(attribute(cell,'rowSpan') ?? 1), columns = Number(attribute(cell,'gridSpan') ?? 1);
    return writeTablePaintCells(context, matrix, cells.filter(c => c.row >= row && c.row < row + rows &&
      c.column >= column && c.column < column + columns));
  }
  const paint = normalizePptxTablePaint(command);
  const { row, column } = tableCellPosition(command.cellId, command.shapeId, matrix);
  const structure = matrix.map(row => row.map(cell => ({
    rowSpan: Number(attribute(cell, 'rowSpan') ?? 1),
    columnSpan: Number(attribute(cell, 'gridSpan') ?? 1),
    horizontalMerge: ['1', 'true'].includes(attribute(cell, 'hMerge')),
    verticalMerge: ['1', 'true'].includes(attribute(cell, 'vMerge')),
  })));
  const rtl = ['1', 'true'].includes(attribute(firstChild(table, 'tblPr'), 'rtl'));
  const cells = pptxTablePaintRegion(structure, row, column, paint.border?.target, command.borderSegment === true, rtl, paint.border?.range).map(slot => ({
    row: slot.row, column: slot.column, fill: paint.fill,
    borders: Object.fromEntries(slot.sides.map(side => [side, paint.border.line])),
  }));
  return writeTablePaintCells(context, matrix, cells);
}

export function writePptxTableCellPaint(entries, edit) {
  const { context, matrix } = tablePaintContext(entries, edit.slideId, edit.shapeId);
  writeTablePaintCells(context, matrix, edit.cellPatches, edit.imageAsset);
}

function tablePaintContext(entries, slideId, shapeId) {
  const context = slideEditContext(entries, slideId);
  const frame = requiredShape(context.slideRoot, shapeId);
  const drawing = context.inspection.profile.drawingml;
  const graphics = firstChildInNamespace(frame, 'graphic', drawing);
  const data = firstChildInNamespace(graphics, 'graphicData', drawing);
  const table = firstChildInNamespace(data, 'tbl', drawing);
  if (frame.name.localName !== 'graphicFrame' || !table) throw new TypeError(`PPTX shape is not a table: ${shapeId}`);
  return { context, matrix: tableCellMatrix(table), table };
}

function writeTablePaintCells(context, matrix, cells, asset) {
  const previousIds = new Set(), relationships = [];
  let picture;
  const { profile } = context.inspection;
  const drawing = profile.drawingml;
  const borderNames = Object.values(PPTX_TABLE_CELL_LINES);
  const name = local => ooxmlName('a', local, drawing);
  const prop = (key, value) => ({ name: ooxmlName('', key, ''), value });
  const declareDrawing = node => {
    setOoxmlAttribute(node, ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), drawing);
    return node;
  };
  const remove = (node, localNames) => {
    for (const child of elementChildren(node)) {
      if (child.name.namespaceUri === drawing && localNames.includes(child.name.localName)) removeNode(node, child);
    }
  };
  const fillElement = fill => {
    if (fill.kind === 'gradient' || fill.kind === 'pattern') return textPaintElement(fill, profile);
    if (fill.kind === 'none') return ooxmlElement(name('noFill'));
    if (!fill.scheme) return solidFillElement(fill.color, fill.transparency, profile);
    const transforms = fill.transparency === undefined ? [] : [
      ooxmlElement(name('alpha'), [prop('val', String(Math.round((100 - fill.transparency) * 1000)))]),
    ];
    return ooxmlElement(name('solidFill'), [], [ooxmlElement(name('schemeClr'), [prop('val', fill.scheme)], transforms)]);
  };
  for (const { row, column, fill, borders } of cells) {
    const cell = matrix[row][column];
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
      if (fill?.kind === 'image' && !picture) {
        picture = preparePptxPictureFill(context, previous, fill, asset, relationships);
        setOoxmlAttribute(picture, ooxmlName('xmlns', 'r', OOXML_NAMESPACE.xmlns), profile.relationshipAttributes);
      }
      remove(properties, PPTX_TABLE_FILLS);
      if (fill) insertBeforeNamedChildren(properties, declareDrawing(
        fill.kind === 'image' ? cloneOoxmlNode(picture) : fillElement(fill)), ['extLst']);
    }
    for (const [side, line] of lines) {
      const local = PPTX_TABLE_CELL_LINES[side];
      remove(properties, [local]);
      if (!line) continue;
      const children = [fillElement(line)];
      const attributes = [];
      if (line.kind === 'solid') {
        attributes.push(prop('w', String(Math.round(line.width * 12700))));
        children.push(ooxmlElement(name('prstDash'), [prop('val', line.dash)]));
      }
      insertBeforeNamedChildren(properties, declareDrawing(ooxmlElement(name(local), attributes, children)),
        [...borderNames.slice(borderNames.indexOf(local) + 1), 'cell3D', ...PPTX_TABLE_FILLS, 'extLst']);
    }
  }
  writeArchiveText(context.entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  if (previousIds.size || relationships.length) reconcilePptxTextRelationships(context, previousIds, relationships);
}

export function applyPptxTableStyleEdit(entries, command) {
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
  ];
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

export function applyPptxTableStructureEdit(entries, command) {
  const context = slideEditContext(entries, command.slideId);
  const frame = requiredShape(context.slideRoot, command.shapeId);
  if (frame.name.localName !== 'graphicFrame') throw new TypeError(`PPTX shape is not a table: ${command.shapeId}`);
  const table = firstDescendant(frame, 'tbl');
  if (!table) throw new TypeError(`PPTX graphic frame is not a table: ${command.shapeId}`);
  const rowChange = command.kind === 'presentation.insertTableRow' || command.kind === 'presentation.deleteTableRow';
  const priorHeight = rowChange ? tableRowsHeight(table) : undefined;
  if (command.kind === 'presentation.mergeTableCells') mergeTableCells(table, command, context.inspection.profile);
  else if (command.kind === 'presentation.distributeTableRows' || command.kind === 'presentation.distributeTableColumns') distributeTableTracks(table, command);
  else if (command.kind === 'presentation.splitTableCell') splitTableCell(table, command);
  else if (command.kind === 'presentation.insertTableRow') insertTableRow(table, command, context.inspection.profile);
  else if (command.kind === 'presentation.deleteTableRow') deleteTableRow(table, command, context.inspection.profile);
  else if (command.kind === 'presentation.insertTableColumn') insertTableColumn(table, command, context.inspection.profile);
  else if (command.kind === 'presentation.deleteTableColumn') deleteTableColumn(table, command, context.inspection.profile);
  else if (command.kind === 'presentation.setTableRowHeight') setTableRowHeight(table, command);
  else if (command.kind === 'presentation.setTableColumnWidth') setTableColumnWidth(table, command);
  else if (command.kind === 'presentation.setTableTrackSizes') setTableTrackSizes(frame, table, command);
  else throw new Error(`Unsupported PPTX table structure command: ${command.kind}`);
  if (priorHeight !== undefined) {
    const extent = firstChild(firstChild(frame, 'xfrm'), 'ext');
    if (!extent) throw new Error('PPTX table has no frame extent');
    const height = resizedPptxTableHeight(Number(attribute(extent, 'cy')), priorHeight, tableRowsHeight(table));
    setOoxmlAttribute(extent, ooxmlName('', 'cy', ''), String(height));
  }
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

function setTableTrackSizes(frame, table, command) {
  assertShapeUnlocked(frame, 'noResize', 'resizing table tracks');
  const tracks = [
    [elementChildren(firstChild(table, 'tblGrid'), 'gridCol'), command.widths, 'w'],
    [elementChildren(table, 'tr'), command.heights, 'h'],
  ].filter(([, sizes]) => sizes !== undefined);
  for (const [members, sizes] of tracks) validatePptxTableTrackSizes(sizes, members.length);
  for (const [members, sizes, property] of tracks) {
    for (const [index, member] of members.entries()) {
      setOoxmlAttribute(member, ooxmlName('', property, ''), String(sizes[index]));
    }
  }
}

function tableRowsHeight(table) {
  return elementChildren(table, 'tr').reduce((sum, row) => sum + Number(attribute(row, 'h') ?? 0), 0);
}

function distributeTableTracks(table, command) {
  const isRow = command.kind === 'presentation.distributeTableRows';
  const axis = isRow ? 'row' : 'column';
  const field = isRow ? 'h' : 'w';
  const tracks = isRow ? elementChildren(table, 'tr') : elementChildren(firstChild(table, 'tblGrid'), 'gridCol');
  const first = tableMemberIndex(command.startId, command.shapeId, axis, tracks.length);
  const last = tableMemberIndex(command.endId, command.shapeId, axis, tracks.length);
  const selected = tracks.slice(Math.min(first, last), Math.max(first, last) + 1);
  const sizes = selected.map(track => Number(attribute(track, field)));
  const distributed = distributePptxTableTracks(sizes);
  for (const [index, track] of selected.entries()) {
    if (sizes[index] !== distributed[index]) setOoxmlAttribute(track, ooxmlName('', field, ''), String(distributed[index]));
  }
}

function setTableRowHeight(table, command) {
  const rows = elementChildren(table, 'tr');
  const index = tableMemberIndex(command.rowId, command.shapeId, 'row', rows.length);
  const height = positiveSafeInteger(command.height, 'height');
  setOoxmlAttribute(rows[index], ooxmlName('', 'h', ''), String(height));
}

function setTableColumnWidth(table, command) {
  const grid = firstChild(table, 'tblGrid');
  if (!grid) throw new Error('PPTX table has no table grid');
  const columns = elementChildren(grid, 'gridCol');
  const index = tableMemberIndex(command.columnId, command.shapeId, 'column', columns.length);
  const width = positiveSafeInteger(command.width, 'width');
  setOoxmlAttribute(columns[index], ooxmlName('', 'w', ''), String(width));
}

function insertTableRow(table, command, profile) {
  const rows = elementChildren(table, 'tr');
  const index = tableMemberIndex(command.referenceRowId, command.shapeId, 'row', rows.length);
  const insertionPosition = tableInsertionPosition(command.position);
  const insertionIndex = index + (insertionPosition === 'after' ? 1 : 0);
  const mergeRanges = tableMergeRanges(table).map((range) => ({
    ...range,
    top: insertionIndex <= range.top ? range.top + 1 : range.top,
    height: insertionIndex > range.top && insertionIndex < range.top + range.height ? range.height + 1 : range.height,
  }));
  const reference = rows[index];
  const inserted = cloneOoxmlNode(reference);
  for (const cell of elementChildren(inserted, 'tc')) clearTableCell(cell, profile);
  preparePptxTableTrackClone(inserted, rows, 'row', command.nativeTrackId);
  insertSibling(table, reference, inserted, insertionPosition);
  rewriteTableMergeRanges(table, mergeRanges, profile);
}

function deleteTableRow(table, command, profile) {
  const rows = elementChildren(table, 'tr');
  if (rows.length <= 1) throw new Error('PPTX table must retain at least one row');
  const index = tableMemberIndex(command.rowId, command.shapeId, 'row', rows.length);
  const mergeRanges = tableMergeRanges(table).flatMap((range) => {
    if (index < range.top) return [{ ...range, top: range.top - 1 }];
    if (index >= range.top + range.height) return [range];
    if (range.height === 1) return [];
    return [{ ...range, height: range.height - 1, promote: index === range.top }];
  });
  removeNode(table, rows[index]);
  promoteTableMergeOrigins(table, mergeRanges);
  rewriteTableMergeRanges(table, mergeRanges, profile);
}

function insertTableColumn(table, command, profile) {
  const grid = firstChild(table, 'tblGrid');
  const columns = elementChildren(grid, 'gridCol');
  const index = tableMemberIndex(command.referenceColumnId, command.shapeId, 'column', columns.length);
  const insertionPosition = tableInsertionPosition(command.position);
  const insertionIndex = index + (insertionPosition === 'after' ? 1 : 0);
  const mergeRanges = tableMergeRanges(table).map((range) => ({
    ...range,
    left: insertionIndex <= range.left ? range.left + 1 : range.left,
    width: insertionIndex > range.left && insertionIndex < range.left + range.width ? range.width + 1 : range.width,
  }));
  const reference = columns[index];
  const width = positiveSafeInteger(Number(attribute(reference, 'w')), 'table column width');
  if (width < 2) throw new RangeError('PPTX table column is too narrow to split');
  const firstWidth = Math.floor(width / 2);
  const secondWidth = width - firstWidth;
  setOoxmlAttribute(reference, ooxmlName('', 'w', ''), String(command.position === 'before' ? secondWidth : firstWidth));
  const insertedColumn = cloneOoxmlNode(reference);
  preparePptxTableTrackClone(insertedColumn, columns, 'column', command.nativeTrackId);
  setOoxmlAttribute(insertedColumn, ooxmlName('', 'w', ''), String(command.position === 'before' ? firstWidth : secondWidth));
  insertSibling(grid, reference, insertedColumn, insertionPosition);
  for (const row of elementChildren(table, 'tr')) {
    const cells = elementChildren(row, 'tc');
    if (cells.length !== columns.length) throw new Error('PPTX table grid and row cell counts are inconsistent');
    const insertedCell = cloneOoxmlNode(cells[index]);
    clearTableCell(insertedCell, profile);
    insertSibling(row, cells[index], insertedCell, insertionPosition);
  }
  rewriteTableMergeRanges(table, mergeRanges, profile);
}

function deleteTableColumn(table, command, profile) {
  const grid = firstChild(table, 'tblGrid');
  const columns = elementChildren(grid, 'gridCol');
  if (columns.length <= 1) throw new Error('PPTX table must retain at least one column');
  const index = tableMemberIndex(command.columnId, command.shapeId, 'column', columns.length);
  const mergeRanges = tableMergeRanges(table).flatMap((range) => {
    if (index < range.left) return [{ ...range, left: range.left - 1 }];
    if (index >= range.left + range.width) return [range];
    if (range.width === 1) return [];
    return [{ ...range, width: range.width - 1, promote: index === range.left }];
  });
  const removedWidth = positiveSafeInteger(Number(attribute(columns[index], 'w')), 'table column width');
  const recipientIndex = index > 0 ? index - 1 : 1;
  const recipientWidth = positiveSafeInteger(Number(attribute(columns[recipientIndex], 'w')), 'table column width');
  setOoxmlAttribute(columns[recipientIndex], ooxmlName('', 'w', ''), String(recipientWidth + removedWidth));
  removeNode(grid, columns[index]);
  for (const row of elementChildren(table, 'tr')) {
    const cells = elementChildren(row, 'tc');
    if (cells.length !== columns.length) throw new Error('PPTX table grid and row cell counts are inconsistent');
    removeNode(row, cells[index]);
  }
  promoteTableMergeOrigins(table, mergeRanges);
  rewriteTableMergeRanges(table, mergeRanges, profile);
}

function mergeTableCells(table, command, profile) {
  const matrix = tableCellMatrix(table);
  const start = tableCellPosition(command.startCellId, command.shapeId, matrix);
  const end = tableCellPosition(command.endCellId, command.shapeId, matrix);
  const top = Math.min(start.row, end.row), bottom = Math.max(start.row, end.row);
  const left = Math.min(start.column, end.column), right = Math.max(start.column, end.column);
  if (top === bottom && left === right) throw new Error('PPTX table merge must include at least two cells');
  const height = bottom - top + 1, width = right - left + 1;
  for (let row = top; row <= bottom; row += 1) for (let column = left; column <= right; column += 1) {
    const cell = matrix[row][column];
    if (tableCellIsMerged(cell)) throw new Error('PPTX table merge range overlaps an existing merged cell');
  }
  const donors = [];
  for (let row = top; row <= bottom; row += 1) for (let column = left; column <= right; column += 1) {
    const original = elementChildren(firstChild(matrix[row][column], 'txBody'), 'p');
    if (original.some(paragraph => elementText(paragraph) || elementChildren(paragraph).some(node => ['fld', 'br'].includes(node.name.localName)))) {
      donors.push({ row, column });
    }
  }
  if (donors.length) writePptxMergedCellParagraphs(table, matrix, { row: top, column: left, donors }, profile);
  for (let row = top; row <= bottom; row += 1) for (let column = left; column <= right; column += 1) {
    const cell = matrix[row][column];
    setOoxmlAttribute(cell, ooxmlName('', 'rowSpan', ''), row === top && height > 1 ? String(height) : undefined);
    setOoxmlAttribute(cell, ooxmlName('', 'gridSpan', ''), column === left && width > 1 ? String(width) : undefined);
    setOoxmlAttribute(cell, ooxmlName('', 'hMerge', ''), column > left ? '1' : undefined);
    setOoxmlAttribute(cell, ooxmlName('', 'vMerge', ''), row > top ? '1' : undefined);
    if ((row !== top || column !== left) && firstChild(cell, 'txBody')) clearTableCell(cell, profile);
  }
}

export function writePptxMergedCellParagraphs(table, matrix, change, profile) {
  const tableRows = elementChildren(table, 'tr');
  const paragraphs = change.donors.flatMap(({ row, column }) => {
    const cell = matrix[row][column];
    const body = firstChild(cell, 'txBody');
    return elementChildren(body, 'p').map(paragraph => {
      const copy = cloneOoxmlNode(paragraph);
      const namespaces = new Set(copy.attributes.filter(item => item.name.namespaceUri === OOXML_NAMESPACE.xmlns).map(item => item.name.qualifiedName));
      for (const node of [body, cell, tableRows[row]]) for (const item of node.attributes) {
        if (item.name.namespaceUri !== OOXML_NAMESPACE.xmlns || namespaces.has(item.name.qualifiedName)) continue;
        namespaces.add(item.name.qualifiedName);
        setOoxmlAttribute(copy, item.name, item.value);
      }
      return copy;
    });
  });
  const origin = matrix[change.row][change.column];
  let body = firstChild(origin, 'txBody');
  if (!body) {
    const a = profile.drawingml;
    body = ooxmlElement(ooxmlName(origin.name.prefix, 'txBody', a), [], [
      ooxmlElement(ooxmlName(origin.name.prefix, 'bodyPr', a)), ooxmlElement(ooxmlName(origin.name.prefix, 'lstStyle', a)),
    ]);
    insertBeforeNamedChildren(origin, body, ['tcPr', 'extLst']);
  }
  const firstParagraph = elementChildren(body, 'p')[0];
  const insertion = firstParagraph ? body.children.indexOf(firstParagraph) : body.children.length;
  body.children = body.children.filter(node => !originalParagraph(node));
  body.children.splice(insertion, 0, ...paragraphs);
}

function originalParagraph(node) {
  return node.kind === 'element' && node.name.localName === 'p';
}

function splitTableCell(table, command) {
  const matrix = tableCellMatrix(table);
  const origin = tableCellPosition(command.cellId, command.shapeId, matrix);
  const cell = matrix[origin.row][origin.column];
  if (['1', 'true'].includes(attribute(cell, 'hMerge')) || ['1', 'true'].includes(attribute(cell, 'vMerge'))) {
    throw new Error('PPTX table split requires the top-left origin cell of a merged range');
  }
  const height = Number(attribute(cell, 'rowSpan') ?? 1), width = Number(attribute(cell, 'gridSpan') ?? 1);
  if (!Number.isSafeInteger(height) || !Number.isSafeInteger(width) || height < 1 || width < 1
    || origin.row + height > matrix.length || origin.column + width > matrix[origin.row].length) throw new Error('PPTX table merge span is invalid');
  if (height === 1 && width === 1) throw new Error('PPTX table cell is not merged');
  for (let row = origin.row; row < origin.row + height; row += 1) for (let column = origin.column; column < origin.column + width; column += 1) {
    const candidate = matrix[row][column];
    for (const nameValue of ['rowSpan', 'gridSpan', 'hMerge', 'vMerge']) setOoxmlAttribute(candidate, ooxmlName('', nameValue, ''), undefined);
  }
}

export function tableCellMatrix(table) {
  const rows = elementChildren(table, 'tr').map((row) => elementChildren(row, 'tc'));
  const width = elementChildren(firstChild(table, 'tblGrid'), 'gridCol').length;
  if (rows.length === 0 || width === 0 || rows.some((row) => row.length !== width)) throw new Error('PPTX table grid and row cell counts are inconsistent');
  return rows;
}

function tableCellPosition(value, shapeId, matrix) {
  const id = validatedId(value, 'cellId');
  const prefix = `${shapeId}:cell:`;
  const parts = id.startsWith(prefix) ? id.slice(prefix.length).split(':') : [];
  const row = Number(parts.length === 2 ? parts[0] : Number.NaN), column = Number(parts.length === 2 ? parts[1] : Number.NaN);
  if (!Number.isSafeInteger(row) || !Number.isSafeInteger(column) || !matrix[row]?.[column]) throw new Error(`PPTX table cell was not found: ${id}`);
  return { row, column };
}

function tableCellIsMerged(cell) {
  return Number(attribute(cell, 'rowSpan') ?? 1) !== 1 || Number(attribute(cell, 'gridSpan') ?? 1) !== 1
    || ['1', 'true'].includes(attribute(cell, 'hMerge')) || ['1', 'true'].includes(attribute(cell, 'vMerge'));
}

function validateTablePasteValues(value) {
  if (!Array.isArray(value) || value.length === 0 || value.length > 1_000) {
    throw new TypeError('PPTX pasted table values must be a non-empty matrix with at most 1000 rows');
  }
  let width;
  let characters = 0;
  return value.map((row, rowIndex) => {
    if (!Array.isArray(row) || row.length === 0 || row.length > 1_000) throw new TypeError(`PPTX pasted table row ${rowIndex} is invalid`);
    if (width === undefined) width = row.length;
    else if (row.length !== width) throw new TypeError('PPTX pasted table values must be rectangular');
    return row.map((cell, columnIndex) => {
      if (typeof cell !== 'string') throw new TypeError(`PPTX pasted table value ${rowIndex}:${columnIndex} must be text`);
      characters += cell.length;
      if (characters > 1_000_000) throw new RangeError('PPTX pasted table values exceed 1000000 characters');
      return cell;
    });
  });
}

function setTableCellPlainText(cell, value, profile) {
  const textBody = firstChild(cell, 'txBody');
  if (!textBody) throw new Error('PPTX table cell has no text body');
  const textElements = allDescendants(textBody).filter(({ name }) => name.localName === 't');
  if (textElements.length === 0) {
    replaceTextBodyParagraphs(textBody, [{ runs: [{ text: value }] }], profile);
    return;
  }
  distributeText(textElements, value, textElements.map(elementText));
}

function tableMergeRanges(table) {
  const matrix = tableCellMatrix(table);
  const ranges = [];
  for (let row = 0; row < matrix.length; row += 1) for (let column = 0; column < matrix[row].length; column += 1) {
    const cell = matrix[row][column];
    const horizontalMerge = trueOoxmlAttribute(cell, 'hMerge');
    const verticalMerge = trueOoxmlAttribute(cell, 'vMerge');
    const height = Number(attribute(cell, 'rowSpan') ?? 1);
    const width = Number(attribute(cell, 'gridSpan') ?? 1);
    if (horizontalMerge || verticalMerge || (height === 1 && width === 1)) continue;
    if (!Number.isSafeInteger(height) || !Number.isSafeInteger(width) || height < 1 || width < 1
      || row + height > matrix.length || column + width > matrix[row].length) {
      throw new Error('PPTX table merge span is invalid');
    }
    ranges.push({ top: row, left: column, height, width, origin: cloneOoxmlNode(cell) });
  }
  const occupied = matrix.map((row) => row.map(() => false));
  for (const range of ranges) for (let row = range.top; row < range.top + range.height; row += 1) {
    for (let column = range.left; column < range.left + range.width; column += 1) {
      if (occupied[row][column]) throw new Error('PPTX table merge ranges overlap');
      occupied[row][column] = true;
      const cell = matrix[row][column];
      if (row === range.top && column === range.left) continue;
      if ((column > range.left) !== trueOoxmlAttribute(cell, 'hMerge')
        || (row > range.top) !== trueOoxmlAttribute(cell, 'vMerge')) {
        throw new Error('PPTX table merge continuation is inconsistent');
      }
    }
  }
  for (let row = 0; row < matrix.length; row += 1) for (let column = 0; column < matrix[row].length; column += 1) {
    if (!occupied[row][column] && (trueOoxmlAttribute(matrix[row][column], 'hMerge') || trueOoxmlAttribute(matrix[row][column], 'vMerge'))) {
      throw new Error('PPTX table merge continuation has no origin');
    }
  }
  return ranges;
}

function promoteTableMergeOrigins(table, ranges) {
  for (const range of ranges.filter(({ promote }) => promote)) {
    const rows = elementChildren(table, 'tr');
    const cells = elementChildren(rows[range.top], 'tc');
    const target = cells[range.left];
    if (!target) throw new Error('PPTX table promoted merge origin is outside the table');
    rows[range.top].children.splice(rows[range.top].children.indexOf(target), 1, cloneOoxmlNode(range.origin));
  }
}

function rewriteTableMergeRanges(table, ranges, profile) {
  const matrix = tableCellMatrix(table);
  const positions = new Map();
  for (const range of ranges) {
    if (range.height < 1 || range.width < 1 || range.top < 0 || range.left < 0
      || range.top + range.height > matrix.length || range.left + range.width > matrix[range.top].length) {
      throw new Error('PPTX table merge span is invalid after structure editing');
    }
    for (let row = range.top; row < range.top + range.height; row += 1) for (let column = range.left; column < range.left + range.width; column += 1) {
      const cell = matrix[row][column];
        if (positions.has(cell)) throw new Error('PPTX table merge ranges overlap after structure editing');
        positions.set(cell, { rowSpan: row === range.top ? range.height : 1,
          gridSpan: column === range.left ? range.width : 1, hMerge: column > range.left, vMerge: row > range.top });
    }
  }
  for (const cell of matrix.flat()) {
    const { rowSpan = 1, gridSpan = 1, hMerge = false, vMerge = false } = positions.get(cell) ?? {};
    const previousHorizontal = trueOoxmlAttribute(cell, 'hMerge');
    const previousVertical = trueOoxmlAttribute(cell, 'vMerge');
    if (!previousHorizontal && !previousVertical && (hMerge || vMerge)) clearTableCell(cell, profile);
    for (const [name, size] of [['rowSpan', rowSpan], ['gridSpan', gridSpan]]) {
      if (Number(attribute(cell, name) ?? 1) !== size)
        setOoxmlAttribute(cell, ooxmlName('', name, ''), size > 1 ? String(size) : undefined);
    }
    if (previousHorizontal !== hMerge) setOoxmlAttribute(cell, ooxmlName('', 'hMerge', ''), hMerge ? '1' : undefined);
    if (previousVertical !== vMerge) setOoxmlAttribute(cell, ooxmlName('', 'vMerge', ''), vMerge ? '1' : undefined);
  }
}

function trueOoxmlAttribute(node, name) {
  return ['1', 'true'].includes(attribute(node, name));
}

export function clearTableCell(cell, profile) {
  const textBody = firstChild(cell, 'txBody');
  if (!textBody) throw new Error('PPTX table cell has no text body');
  replaceTextBodyParagraphs(textBody, [{ runs: [{ text: '' }] }], profile);
}

function tableMemberIndex(value, shapeId, kind, length) {
  const id = validatedId(value, `${kind}Id`);
  const prefix = `${shapeId}:${kind}:`;
  const index = id.startsWith(prefix) ? Number(id.slice(prefix.length)) : Number.NaN;
  if (!Number.isSafeInteger(index) || index < 0 || index >= length) throw new Error(`PPTX table ${kind} was not found: ${id}`);
  return index;
}

function tableInsertionPosition(value) {
  if (value !== 'before' && value !== 'after') throw new TypeError(`PPTX table insertion position is invalid: ${value}`);
  return value;
}

function insertSibling(parent, reference, inserted, position) {
  const index = parent.children.indexOf(reference);
  parent.children.splice(index + (position === 'after' ? 1 : 0), 0, inserted);
}

