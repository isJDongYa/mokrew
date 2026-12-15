// @ts-nocheck
import { docxStage } from '../../diagnostics.js';
import { wordPicture } from './wordDrawingFrame.js';
import { wordNodes } from './wordNodes.js';
import { wordSvgExtension, wordSvgMime, wordVectorIconBytes } from '../../wordVectorIcon.js';
// Ported from Echo Ink Studio echoink.growth.document.docx/src/docxRuntime/engine/wordDocumentEditor.part07.mjs
import { nextDocumentIdentifierBytes } from './wordIdentifiers.js';
import { chartWorkbook, readChartWorkbookValues } from '@mokrew/document/drawing/chart-workbook';
import { CHART_WORKBOOK_TYPE, applyOfficeChartSeriesPaint, createOfficeChartParts } from '@mokrew/document/drawing/chart-creation';
import { sheetColumn, sheetRange } from '@mokrew/document/sheet-layout';
import { resolveRelationshipTarget } from '@mokrew/document/opc/projection/xml';
import * as path from 'node:path';
import { resolveOfficeDocumentPart } from '@mokrew/document/opc/projection/xml';
import { OOXML_NAMESPACE, childOoxmlElements, findOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/index';
import { resolveOoxmlInternalRelationshipTarget } from '@mokrew/document/opc/ooxml/packageModel';
import { createOoxmlPartLookup, readArchiveText, writeArchiveText, } from '@mokrew/document/opc/opc/package';
import { syntheticWordParagraphId } from '../../wordIdentifiers.js';
import { wordPicturePart, writeWordPictureCrop, writeWordPictureStyle } from '../../wordPictures.js';
import { patchWordAnchorOptions, reorderWordDrawingLayer } from './wordAnchorEditing.js';
import { checkDrawingLocks } from './wordShapeGrouping.js';
import { setWordShapeAdjustment, setWordShapePathPoint, setWordShapeOutline } from './wordShapeAdjustment.js';
import { normalizeWordDocumentGrid } from './wordDocumentGrid.js';
import { writeWordTextSelectionEdit } from './wordTextSelection.js';
import { formatWordRunRange } from './runFormatting.js';
import { wordTableCellSpan, wordTableRowGrid } from '../../wordTableGrid.js';
import { findWordCustomXmlParent, parseWordCustomXmlStores, resolveWordCustomXmlBinding, setWordCustomXmlSelectionValue, } from '../../parser/customXmlBinding.js';
import { parseWordAltChunkSource, } from '../../parser/wordAltChunk.js';
import { wordNamespaces, applyWordDocumentCommand, materializeWordAltChunk, deleteWordAltChunk, createAltChunkMaterializedBlock, altChunkRunEdit, requireWordAltChunkTarget, updateWordContentControl, insertWordRepeatingSectionItem, deleteWordRepeatingSectionItem, openWordContentControl, wordContentControlType, assertWordContentControlEditable, parseContentControlBoolean, patchWordCheckbox, setExistingOrWordAttribute, replaceWordContentControlText, wordDataBinding, repeatingSectionItemIndex, requireWordRepeatingSection, wordRepeatingSectionItems, assertRepeatingSectionItemMutationAllowed, assertArrayIndex, resolveRepeatingSectionBinding, renumberClonedContentControls, clearClonedRepeatingSectionItem, clearCustomXmlLeafValues } from './wordDocumentEditor.part01.js';
import { pasteWordParagraphs, addWordComment, deleteWordComment, replyWordComment, setWordCommentResolved, validateWordCommentTextAndAuthor, createWordCommentParagraph, commentParagraphIdentifier, ensureCommentParagraphIdentifier, openCommentsExtended, ensureCommentsExtended, ensureCommentExtension, createWordCommentTask, updateWordCommentTask, undoWordCommentTaskEvent, ensureWordCommentDurableId, openCommentsIdsPart, ensureCommentsIdsPart, openDocumentTasksPart, ensureDocumentTasksPart, deleteWordCommentTaskMetadata, findDocumentTask, directChildByLocalName, evaluateDocumentTaskState, undoneDocumentTaskEventIds, validWordTaskHistory, currentDocumentTaskAnchor, commentAnchorSignedId, DOCUMENT_TASK_ACTIONS, commentTaskEvent, commentTaskAnchor, taskElement, taskAttribute, taskUserAttributes, validateCommentTaskUser, validateCommentTaskUsers, validateCommentTaskTitle, validateCommentTaskSchedule, validateCommentTaskPriority, validateCommentTaskProgress, commentTaskTimestamp, randomTaskGuid, normalizeDurableId, randomPositiveDurableId, durableIdToSignedDecimal, signedDecimalToDurableId, insertCommentBoundary, splitWordChildrenAtOffset, splitWordNodeAtOffset } from './wordDocumentEditor.part02.js';
import { protectedComplexFieldBoundary, descendantFieldControlTypes, insertWordField, updateWordField, deleteWordField, createComplexFieldNodes, fieldControlRun, fieldTextRun, enumerateWordFieldTargets, requireWordFieldTarget, insertBeforeComplexFieldBoundary, topLevelFieldChild, containsNode, setFieldText, setOptionalWordBooleanAttribute, validatedFieldInstruction, validatedFieldResult, insertWordSymbol, updateWordSymbol, deleteWordSymbol, createWordSymbolRun, setWordSymbolRunFont, requireWordSymbolAtOffset, validatedWordSymbol, wordSymbolCharacter, insertWordMath, updateWordMath, deleteWordMath, requireWordMathTarget, enumerateWordMathTargets, createWordMathExpression, validatedMathMatrix, validateMathDelimiterPair, mathTextRun, mathElement, mathAttribute, wordMathNamespace, validatedMathText, cloneWordElement, cloneOoxmlNode, wordVisibleTextLength, isMathRoot, isMathTextElement, isWordTextElement, removeWordCommentAnchors, findRelatedWordPart, validatedTextOffset, moveWordText, moveWordParagraphs, wordParagraphHasUnresolvedTextRevision, markMovedParagraph } from './wordDocumentEditor.part03.js';
import { replaceMovedParagraphKind, resolveWordRevision, resolveWordTableStructureRevision, unwrapWordMoveRange, unwrapWordMoveRevisions, collectWordMoveRanges, pairedWordMoveRevision, wordPropertyRevisionKind, resolveWordPropertyRevision, wordTrackChangesEnabled, setWordTrackChanges, openWordSettingsPart, ensureWordSettingsPart, wordRevisionContainerKind, restoreRejectedDeletionText, parseWordAst, wordParagraphs, requireParagraph, requireTable, structuralWordNodeId, tableRows, requireTableRowIndex, requireTableCellPosition, replaceWordText, setWordLastRenderedPageBreaks, stripWordLastRenderedPageBreaks, literalTextMatches, wholeWordMatch, isWordCharacter, createReplacementRun, paragraphId, ensureStableParagraphIdentifiers, ensureStableContextStructuralIdentifiers, replaceEditableParagraphContent, replaceTrackedParagraphContent, replaceTrackedRunFormatting, replaceEditableParagraphNodes, assertWordNoteReferencesPreserved, assertWordDynamicBlocksPreserved, assertWordLastRenderedPageBreaksPreserved, wordLastRenderedPageBreakCountFromEdit, wordLastRenderedPageBreakCount, isWordLastRenderedPageBreakContainer, wordDynamicBlockKeysFromEdit, wordDynamicBlockKeysFromNode, isWordDynamicBlockContainer, wordDynamicBlockKindFromElementName, wordNoteReferenceKeysFromEdit, validatedWordNoteReferenceKey, wordNoteReferenceKeysFromNode, isWordNoteReferenceContainer } from './wordDocumentEditor.part04.js';
import { repositionWordProtectedZeroWidthRuns, stripWordProtectedZeroWidthRuns, splitWordCurrentNodesAtOffset, wordCurrentTextLength, commonTextAffixes, isLowSurrogate, isHighSurrogate, sliceWordTextRunEdits, wordVisibleTextValue, revisionRuns, deletedWordRun, usedWordRevisionIds, wordRevisionElement, validatedRevisionMetadata, isEditableTextContainer, containsProtectedRunContent, patchParagraphFormat, patchTabStops, patchTrackedParagraphFormat, wordPropertyState, requireListNumberingId, requireParagraphListNumberingId, ensureWordListDefinitions, ensureWordCustomListDefinition, validateWordListDefinition, findMatchingListDefinition, addNumberingPictureBullet, pruneGeneratedWordListDefinitions, referencedWordNumberingIds, isGeneratedListId, collectPictureRelationshipIds, hasInternalRelationshipTarget, findCompatibleNumbering, createListAbstract, nextNumericId, createParagraph, createEditableRunNode, validateWordStructuredInlineElementExclusivity, validateWordStoryReferenceMark, wordStoryReferenceMarkElementName, validateWordNoteSeparatorMark, wordNoteSeparatorMarkElementName, createWordMathAstExpression } from './wordDocumentEditor.part05.js';
import { importWordMathAstNode, importedMathQualifiedName, existingNamespacePrefix, stableNamespacePrefix, validXmlLocalName, validatedWordHyperlink, createRun, validateWordLastRenderedPageBreakEdit, validateWordDynamicBlockEdit, wordDynamicBlockElementName, validateWordHyphenEdit, validateWordPositionalTabEdit, validateWordRubyEdit, createWordRuby, validateWordBreakEdit, createTable, setWordTableProperties, setWordTableRowProperties, setWordTableCellProperties, patchTrackedWordProperties, patchWordTableProperties, patchWordTableRowProperties, patchWordTableCellProperties, patchWordPropertyValue, patchWordPropertyToggle, patchWordTableWidth, patchWordPointMeasure, patchWordShading, patchWordBorders, patchWordCellMargins, validatedPointValue, validatedShortToken, validatedOoxmlColor, validateWordTableTextDirection, insertWordPropertyChild, insertWordTableRow, deleteWordTableRow, insertWordTableColumn, deleteWordTableColumn, nextWordStructuralRevision, markWordTableRowRevision, markWordTableCellRevision, markWordTableColumnDeletion, mergeWordTableCells, splitWordTableCell } from './wordDocumentEditor.part06.js';
import { patchChartExSeriesName, ensureChartExSeriesData, patchChartExDimension, replaceChartExLevelPoints, insertBeforeDrawingChildren, updateWordDiagram, WORDPROCESSING_INK_URI, INKML_NAMESPACE, insertWordInk, updateWordInk, deleteWordInkDrawing, requireWordInkTarget, findWordInkTargets, validateWordInkEdit, createInkMlPart, patchInkMlBrush, patchInkMlTraces, inkBrushProperties, inkTraceFormatChannels, inkChannelsForTraces, inkTraceText, formatInkNumber, validatedOptionalDrawingText, updateWordLegacyDrawing, deleteWordLegacyDrawing, requireWordLegacyDrawing, patchVmlShapeStyle, vmlParentGroupCoordinateSpace, vmlGroupCoordinateSpace, parseVmlStyleDeclarations, engineVmlLayoutLength, roundVmlCoordinate, patchVmlTextBoxProperties, patchVmlTextBoxText, patchVmlWrap, patchVmlStyleAttribute, replaceWordOlePart, replaceWordOleLinkTarget, replaceWordOlePreview, replacePartRelationshipTarget, removeRelationshipAndUnusedPart, removePartIfUnreferenced, archivePartIsReferenced, sourcePartPathFromRelationships, getRelationshipId, closestAncestor, closestAncestorByLocalName, pruneEmptyLegacyContainers, validatedDrawingLength, validatedDrawingOffset, validatedDrawingRotation, validatedDrawingColor, validatedMimeType, decodeBinaryPart } from './wordDocumentEditor.part08.js';
import { safePartExtension, sanitizePartFileName, CHART_PLOT_LOCAL_NAMES, requireWordDrawing, patchChartSeriesName, patchChartSeriesValues, replaceChartCachePoints, resizeChartFormula, validateDrawingText, directDrawingChild, ensureDrawingChild, chartElement, setElementText, textNode, textContentInEngine, chartLegendPositionValue, patchDrawingPlacementAttributes, patchDrawingExtent, reorderDrawingPlacementChildren, drawingWrapElement, drawingWrapFromPlacement, drawingOffsetFromPlacement, addImageRelationship, ensurePartRelationship, relationshipTargetById, partRelationshipById, removePartRelationship, nextWordStoryPartPath, ensureWordDocumentSetting, removeWordDocumentSetting, ensureContentTypeOverride, removeContentTypeOverride, ensureImageContentType, patchValChild, patchToggleChild, patchNumericProperty, ensureWordChild, directWordChild, removeDirectWordChild, wordElement, wordValElement, wordAttribute, wordName, attribute, unqualifiedAttribute, wordRelationshipNamespace, ensureIgnorableNamespace, ensureNamespace, isWord, insertAfter, removeNode, findParent, findAncestor, visit, descendantElementsByLocalName, decodeImage, sanitizeImageName, uniquePartPath, relationshipPartPath, assertGridSize, randomWordId, deterministicWordIdentifier, pointUpdate, pointsToTwips, pointsToEmu, pointsToSignedEmu, numberValue, normalizeColor, positiveDimension, escapeXml } from './wordDocumentEditor.part09.js';

import { wordMeasure } from '../../parser/wordSchemaValues.js';
import { wordSettingsContext, writeWordSettingsPart } from './wordDocumentEditor.part04.js';
import { insertWordSetting } from './wordSettingsOrder.js';
import { wordTableWidthLexical } from './wordTableValues.js';

function tableCellsForExactGridRange(row, startColumn, endColumn, columns) {
    const shape = wordTableRowGrid(row, columns);
    const selected = [];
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

function tableCellAtGridColumn(row, column, columns) {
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

function setTableCellVerticalMerge(context, cell, value) {
    const properties = ensureWordChild(context, cell, 'tcPr', 0);
    const previous = directWordChild(properties, 'vMerge');
    if (!value) removeDirectWordChild(properties, 'vMerge');
    else if (previous) setOoxmlAttribute(previous, wordName(context, 'val'), value === 'restart' ? 'restart' : undefined);
    else insertWordPropertyChild(context, properties, wordElement(context, 'vMerge', value === 'restart' ? [wordAttribute(context, 'val', 'restart')] : []));
}

function tableCellVerticalMerge(cell) {
    const properties = childOoxmlElements(cell).find((element) => isWord(element, 'tcPr'));
    const merge = properties && childOoxmlElements(properties).find((element) => isWord(element, 'vMerge'));
    if (!merge)
        return 'none';
    return getOoxmlAttribute(merge, merge.name.namespaceUri, 'val') ?? 'continue';
}

function ensureWordTableGrid(context, table) {
    const existing = childOoxmlElements(table).find((element) => isWord(element, 'tblGrid'));
    const declared = existing && childOoxmlElements(existing).filter(column => isWord(column, 'gridCol')).length;
    const columns = Math.max(1, ...childOoxmlElements(table)
        .filter((element) => isWord(element, 'tr'))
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

function tableRowGridColumnCount(row, columns) {
    const shape = wordTableRowGrid(row, columns);
    return shape.before + shape.occupied + shape.after;
}

function tableCellGridSpan(cell) {
    return wordTableCellSpan(cell);
}

function setTableCellGridSpan(context, cell, span) {
    const properties = ensureWordChild(context, cell, 'tcPr', 0);
    const previous = directWordChild(properties, 'gridSpan');
    if (span <= 1) removeDirectWordChild(properties, 'gridSpan');
    else if (previous) setOoxmlAttribute(previous, wordName(context, 'val'), String(span));
    else insertWordPropertyChild(context, properties, wordValElement(context, 'gridSpan', String(span)));
}

function insertWordTableCellAtGridColumn(context, row, columnIndex, width, columns) {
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
            row.children.splice(row.children.indexOf(cell), 0, inserted);
            return inserted;
        }
        gridCursor += span;
    }
    const inserted = createTableCell(context, width);
    row.children.push(inserted);
    return inserted;
}

function deleteWordTableCellAtGridColumn(context, row, columnIndex, width, columns) {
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
                row.children.splice(row.children.indexOf(cell), 1);
            }
            return;
        }
        gridCursor += span;
    }
}

export function changeWordRowGap(context, row, side, count, delta) {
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

function offsetWordCellWidth(context, cell, delta) {
    offsetWordGridWidth(context, directWordChild(directWordChild(cell, 'tcPr') ?? cell, 'tcW'), delta);
}

function offsetWordGridWidth(context, element, delta) {
    if (!element || !Number.isFinite(delta) || getOoxmlAttribute(element, context.wordNamespace, 'type') !== 'dxa') return;
    const points = wordMeasure(getOoxmlAttribute(element, context.wordNamespace, 'w'), 20, { signed: false });
    if (points !== undefined) setOoxmlAttribute(element, wordName(context, 'w'), wordTableWidthLexical(
        context.wordNamespace, 'dxa', Math.max(0, Math.round(points * 20 + delta)),
    ));
}

function createTableCell(context, width, paragraphId) {
    const cell = wordElement(context, 'tc', [], [
        wordElement(context, 'tcPr', [], [
            wordElement(context, 'tcW', [
                wordAttribute(context, 'w', wordTableWidthLexical(context.wordNamespace, 'dxa', width)),
                wordAttribute(context, 'type', 'dxa'),
            ]),
        ]),
        createParagraph(context, [{ text: '' }], undefined, paragraphId),
    ]);
    setOoxmlAttribute(
        cell,
        ooxmlName('eink', 'id', OOXML_NAMESPACE.mokrewWordIdentifiers),
        nextDocumentIdentifierBytes(16).toString('hex'),
    );
    return cell;
}

function validatedStructureIndex(value, length, allowEnd, name) {
    const maximum = allowEnd ? length : length - 1;
    if (!Number.isSafeInteger(value) || value < 0 || value > maximum) {
        throw new TypeError(`DOCX ${name} must be an integer between 0 and ${maximum}`);
    }
    return value;
}

function createPageBreak(context) {
    const paragraph = createParagraph(context, []);
    paragraph.children.push(wordElement(context, 'r', [], [
        wordElement(context, 'br', [wordAttribute(context, 'type', 'page')]),
    ]));
    return paragraph;
}

function insertBodyBlock(context, afterParagraphId, block, before = false) {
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

function bodySectionProperties(context) {
    return childOoxmlElements(context.body).flatMap(node => {
        if (isWord(node, 'sectPr')) return [node];
        const properties = isWord(node, 'p') && directWordChild(node, 'pPr');
        const section = properties && directWordChild(properties, 'sectPr');
        return section ? [section] : [];
    });
}

function patchSectionLayout(context, command) {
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
        if (!['lrTb','tbRl','tbRlV','btLr','tbLrV'].includes(command.textDirection)) throw new Error('Invalid DOCX section text direction');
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
        for (const side of ['top', 'right', 'bottom', 'left']) {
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
            if (!Array.isArray(items) || items.length !== command.columns.count) throw new TypeError('DOCX column widths must match the column count');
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
        if (manuscript) ensureIgnorableNamespace(context.root, 'eink', OOXML_NAMESPACE.mokrewWordIdentifiers);
        const grid = ensureWordChild(context, section, 'docGrid');
        for (const key of ['rows','columns','color','previousOrientation','previousDirection']) {
            const attr = ooxmlName('eink', 'manuscript_' + key, OOXML_NAMESPACE.mokrewWordIdentifiers);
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
        ['verticalAlignment','vAlign','val'],
    ]) {
        if (command[key] === undefined) continue;
        let node = directWordChild(section, tag);
        if (!node && command[key] !== null) {
            node = wordElement(context, tag);
            insertWordPropertyChild(context, section, node);
        }
        if (node) {
            setOoxmlAttribute(node, wordName(context, attr), command[key] ?? undefined);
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

function insertWordSectionBreak(context, command) {
    const paragraphId = command.paragraphId ?? command.afterParagraphId;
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
    const followingSection = context.body.children.slice(bodyIndex + 1).find((node) => {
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
        patchSectionLayout(context,{sectionId:'word:section:'+index,orientation:command.blankOrientation});
    }
}

function sectionBreakAtWordCaret(context, paragraph, bodyIndex, offset) {
    const properties = directWordChild(paragraph, 'pPr');
    const contents = paragraph.children.filter(child => child !== properties);
    const length = contents.reduce((total, child) => total + wordCurrentTextLength(child), 0);
    validatedTextOffset(offset, length, 'section break offset');
    const atEnd = offset === length;
    const nextBlock = context.body.children.slice(bodyIndex + 1).some(node => node.kind === 'element' && !isWord(node, 'sectPr'));
    if (atEnd && (nextBlock || properties && directWordChild(properties, 'sectPr'))) return paragraph;

    ensureStableParagraphIdentifiers(context);
    const added = createParagraph(context, []);
    added.attributes.push(...paragraph.attributes.filter(({ name }) => name.namespaceUri !== OOXML_NAMESPACE.word2010
        || name.localName !== 'paraId' && name.localName !== 'textId').map(({ name, value }) => ({ name, value })));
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

// Removing a section is distinct from removing its trailing break. Keep
// the previous layout and the following section's own start/numbering.
function deleteSectionContent(context, sections, index) {
    if (index <= 0 || index >= sections.length) throw new Error('Cannot delete the first DOCX section');
    const body = context.body;
    const previous = sections[index - 1];
    const boundaryIndex = section => {
        if (body.children.includes(section)) return body.children.indexOf(section);
        const properties = findParent(context.root, section);
        const paragraph = properties && findParent(context.root, properties);
        if (!paragraph || !isWord(paragraph, 'p')) return -1;
        return body.children.indexOf(paragraph);
    };
    const start = boundaryIndex(previous) + 1;
    const end = boundaryIndex(sections[index]);
    if (start < 1 || end < start) throw new Error('The section is not a contiguous range of body blocks');
    const removed = body.children.slice(start, end + 1);
    // A crossing anchor or a locked content control must not be cut in half.
    const anchors = new Set();
    let depth = 0;
    const inspect = node => {
        if (node.kind !== 'element') return;
        if (isWord(node, 'lock') || isWord(node, 'permStart') || isWord(node, 'permEnd')) {
            throw new Error('Cannot remove protected content with a section');
        }
        const name = node.name.localName;
        if (isWord(node, name) && /^(bookmark|commentRange|moveFromRange|moveToRange)(Start|End)$/u.test(name)) {
            const key = name.replace(/(Start|End)$/u, '') + ':' + getOoxmlAttribute(node, context.wordNamespace, 'id');
            if (name.endsWith('Start')) anchors.add(key);
            else if (!anchors.delete(key)) throw new Error('A range crosses the section boundary');
        }
        if (isWord(node, 'fldChar')) {
            const type = getOoxmlAttribute(node, context.wordNamespace, 'fldCharType');
            if (type === 'begin') depth++;
            if (type === 'end' && --depth < 0) throw new Error('A field crosses the section boundary');
        }
        for (const child of childOoxmlElements(node)) inspect(child);
    };
    for (const child of removed) inspect(child);
    if (anchors.size || depth) throw new Error('A range crosses the section boundary');
    const next = sections[index + 1];
    if (next) {
        // The next section may have inherited a variant from the one being
        // removed. Materialize only that reference, not a fresh story part.
        for (const name of ['headerReference', 'footerReference']) {
            const type = node => getOoxmlAttribute(node, context.wordNamespace, 'type');
            const existing = new Set(directWordChildrenInEngine(next, name).map(type));
            for (const ref of directWordChildrenInEngine(sections[index], name)) {
                if (!existing.has(type(ref))) insertWordPropertyChild(context, next, cloneOoxmlNode(ref));
            }
        }
        body.children.splice(start, removed.length);
    } else {
        const properties = findParent(context.root, previous);
        removeNode(properties, previous);
        if (!properties.attributes.length && !properties.children.length) removeNode(context.root, properties);
        body.children.splice(start, removed.length, previous);
    }
}

function deleteWordSectionBreak(context, sectionId, wholeSection = false) {
    const sections = context.body.children.flatMap(node => {
        if (node.kind !== 'element') return [];
        if (isWord(node, 'sectPr')) return [node];
        const pPr = isWord(node, 'p') ? directWordChild(node, 'pPr') : undefined;
        const section = pPr && directWordChild(pPr, 'sectPr');
        return section ? [section] : [];
    });
    if (!context.body.children.includes(sections.at(-1))) {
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
    const followingSection = sections[index + 1];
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

function setWordHeaderFooter(entries, documentPartPath, context, command) {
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
    let partPath = wordHeaderFooterTarget(entries, documentPartPath, partChanges, reference, command.story);
    if (!partPath) {
        partPath = nextWordStoryPartPath(partChanges, documentPartPath, command.story);
        const relationshipNamespace = wordRelationshipNamespace(context);
        const relationshipId = ensurePartRelationship(entries, documentPartPath, relationshipNamespace + '/' + command.story,
            path.posix.relative(path.posix.dirname(documentPartPath), partPath), undefined, partChanges);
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
    const paragraphChildren = [];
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
    ensureContentTypeOverride(entries, `/${partPath}`, `application/vnd.openxmlformats-officedocument.wordprocessingml.${command.story}+xml`, partChanges);
    if (command.type === 'first' && !directWordChild(section, 'titlePg')) {
        insertWordPropertyChild(context, section, wordElement(context, 'titlePg'));
    }
    if (command.type === 'even')
        ensureWordDocumentSetting(entries, documentPartPath, context, 'evenAndOddHeaders');
}

function wordPageNumberField(context, instruction) {
    return wordElement(context, 'fldSimple', [
        wordAttribute(context, 'instr', ` ${instruction} `),
    ], [createRun(context, { text: '1' })]);
}

function deleteWordHeaderFooter(entries, documentPartPath, context, command) {
    const sections = bodySectionProperties(context);
    const section = sections[validatedWordSectionIndex(command.sectionId, sections.length)];
    if (!section)
        throw new Error(`DOCX section does not exist: ${command.sectionId}`);
    const reference = wordHeaderFooterReference(section, context, command);
    if (!reference)
        throw new Error(`DOCX ${command.story} ${command.type} story does not exist in ${command.sectionId}`);
    const relationshipId = getRelationshipId(reference);
    const partPath = wordHeaderFooterTarget(entries, documentPartPath, context.partChanges, reference, command.story);
    removeNode(section, reference);
    const relationshipStillReferenced = relationshipId !== undefined
        && findOoxmlElements(context.document, context.wordNamespace, 'headerReference')
            .concat(findOoxmlElements(context.document, context.wordNamespace, 'footerReference'))
            .some((element) => getRelationshipId(element) === relationshipId);
    if (partPath && !relationshipStillReferenced) {
        removePartRelationship(entries, documentPartPath, relationshipId, context.partChanges);
        removePartIfUnreferenced(entries, partPath, context.partChanges);
    }
    if (command.type === 'first' && !childOoxmlElements(section).some((element) => ((isWord(element, 'headerReference') || isWord(element, 'footerReference'))
        && getOoxmlAttribute(element, context.wordNamespace, 'type') === 'first')))
        removeDirectWordChild(section, 'titlePg');
    if (command.type === 'even' && !findOoxmlElements(context.document, context.wordNamespace, 'headerReference')
        .concat(findOoxmlElements(context.document, context.wordNamespace, 'footerReference'))
        .some((element) => getOoxmlAttribute(element, context.wordNamespace, 'type') === 'even')) {
        removeWordDocumentSetting(entries, documentPartPath, context, 'evenAndOddHeaders');
    }
}

function wordHeaderFooterReference(section, context, { story, type }) {
    if (!['header', 'footer'].includes(story) || !['default', 'first', 'even'].includes(type)) {
        throw new TypeError('Invalid DOCX header or footer variant');
    }
    return childOoxmlElements(section).find(element => isWord(element, story + 'Reference')
        && (getOoxmlAttribute(element, context.wordNamespace, 'type') ?? 'default') === type);
}

function wordHeaderFooterTarget(entries, documentPartPath, partChanges, reference, story) {
    const id = reference && getRelationshipId(reference);
    const relation = id && partRelationshipById(entries, documentPartPath, id, false, partChanges);
    if (!relation?.type.endsWith('/' + story)) return undefined;
    const target = resolveOoxmlInternalRelationshipTarget(documentPartPath, relation.target);
    return createOoxmlPartLookup(partChanges)(target) ?? target;
}

function wordStoryReferenceInsertionIndex(section, story) {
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

function insertWordNote(entries, documentPartPath, context, command) {
    const text = command.text === '' ? '' : validatedWordNoteText(command.text);
    const paragraph = requireParagraph(context, command.paragraphId);
    const offset = validatedTextOffset(command.offset, wordVisibleTextLength(paragraph), 'offset');
    const notes = ensureWordNotesPart(entries, documentPartPath, context, command.noteType);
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
    const referenceRun = wordElement(context, 'r', [], [
        wordElement(context, `${command.noteType}Reference`, [wordAttribute(context, 'id', noteId)]),
    ]);
    const properties = wordElement(context, 'rPr', [], [
        wordElement(context, 'rStyle', [wordAttribute(context, 'val', command.noteType === 'footnote' ? 'FootnoteReference' : 'EndnoteReference')]),
    ]);
    if (mark) {
        referenceRun.children[0].attributes.push(wordAttribute(context,'customMarkFollows','1'));
        referenceRun.children.push(...createRun(context,{text:mark}).children.filter(node=>isWord(node,'t')));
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

function relocateNoteReference(context, command) {
    const refs = findOoxmlElements(context.document,context.wordNamespace,command.noteType+'Reference')
        .filter(node=>getOoxmlAttribute(node,context.wordNamespace,'id')===command.noteId);
    const source = requireParagraph(context,command.fromParagraphId);
    const target = requireParagraph(context,command.moveTo.paragraphId);
    const ref = refs[0];
    const run = ref && findParent(context.root,ref);
    if (refs.length !== 1 || !run || !isWord(run,'r') || !source.children.includes(run)
        || childOoxmlElements(run).some(child=>child!==ref && !isWord(child,'rPr'))
        || ['1','true','on'].includes(getOoxmlAttribute(ref,context.wordNamespace,'customMarkFollows'))) {
        throw new Error('DOCX note has an ambiguous or compound reference');
    }
    const offset = validatedTextOffset(command.moveTo.offset,wordVisibleTextLength(target),'offset');
    const simple = node => isWord(node,'r') && childOoxmlElements(node).every(child =>
        ['rPr','t','br','tab','cr','footnoteReference','endnoteReference'].some(name=>isWord(child,name)));
    if (childOoxmlElements(target).some(node=>!isWord(node,'pPr') && !simple(node)))
        throw new Error('Cannot move the note reference across protected inline objects');
    removeNode(source,run);
    const split = splitWordChildrenAtOffset(context,target.children,offset);
    target.children = [...split.before,run,...split.after];
}

function updateWordNote(entries, documentPartPath, context, command) {
    const notes = openWordNotesPart(entries, documentPartPath, context, command.noteType);
    if (!notes)
        throw new Error(`DOCX ${command.noteType} part does not exist`);
    const note = requireWordNote(notes.root, context, command.noteType, command.noteId);
    if (command.kind === 'word.updateNote' && command.moveTo !== undefined) {
        relocateNoteReference(context,command);
        return;
    }
    const story = notePartContext(context, notes.root);
    if (command.kind === 'word.editNoteRange') {
        const paragraph = Number.isSafeInteger(command.paragraph) && directWordChildrenInEngine(note, 'p')[command.paragraph];
        if (!paragraph) throw new Error('The Word note paragraph no longer exists');
        if (command.format) {
            if (!formatWordRunRange(story, paragraph, command, false)) return;
        } else {
            const kind = command.split ? 'word.splitAtSelection' : 'word.editTextSelection';
            writeWordTextSelectionEdit(story, { expectedLength: wordVisibleTextLength(paragraph), ...command, kind }, paragraph);
        }
    } else {
        const reference=findOoxmlElements(context.document,context.wordNamespace,command.noteType+'Reference')
            .find(node=>getOoxmlAttribute(node,context.wordNamespace,'id')===command.noteId);
        const run=reference && findParent(context.root,reference);
        const custom=run && directWordChild(run,'t');
        const mark=custom && ['1','true','on'].includes(getOoxmlAttribute(reference,context.wordNamespace,'customMarkFollows'))
            ? textContentInEngine(custom) : '';
        note.children = createWordNoteElement(story, command.noteType, command.noteId, validatedWordNoteText(command.text),
            mark,run && bracketedNoteRun(run,reference)).children;
    }
    writeWordNotePart(context, notes);
}

function updateWordNoteSpecialStory(entries, documentPartPath, context, command) {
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
    const notes = ensureWordNotesPart(entries, documentPartPath, context, command.noteType);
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
        const editable = node => isWord(node,'t') || isWord(node,'br') || isWord(node,'tab');
        const replacement = command.text ? createRun(storyContext,{text:command.text}) : undefined;
        const pieces = replacement?.children.filter(editable) ?? [];
        let replaced = false;
        for (const run of runs) {
            if (!run.children.some(editable)) continue;
            run.children = run.children.flatMap(node => {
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
    ensureWordSpecialNoteSettings(entries, documentPartPath, context, command.noteType, notes.root);
    writeWordNotePart(context, notes);
}

function nextWordSpecialNoteId(used, preferred) {
    let candidate = preferred;
    while (used.has(String(candidate)))
        candidate -= 1;
    return String(candidate);
}

function bracketedNoteRun(run, reference) {
    const children=childOoxmlElements(run).filter(node=>!isWord(node,'rPr'));
    return children.length===3 && children[1]===reference && isWord(children[0],'t') && isWord(children[2],'t')
        && textContentInEngine(children[0])==='[' && textContentInEngine(children[2])===']';
}

function deleteWordNote(entries, documentPartPath, context, command) {
    const notes = openWordNotesPart(entries, documentPartPath, context, command.noteType);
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
        if (run && ['1','true','on'].includes(getOoxmlAttribute(reference, context.wordNamespace,'customMarkFollows'))) {
            const next = run.children.slice(run.children.indexOf(reference)+1).find(node=>node.kind==='element');
            if (next && isWord(next,'t')) removeNode(run,next);
        }
        removeNode(context.root, reference);
        if (run && isWord(run, 'r') && run.children.every(child => child.kind === 'element' && isWord(child, 'rPr')))
            removeNode(context.root, run);
    }
    writeWordNotePart(context, notes);
}

function openWordNotesPart(entries, documentPartPath, context, noteType) {
    const plural = `${noteType}s`;
    const suffix = new RegExp(`/${plural}$`, 'u');
    const standardPath = path.posix.join(path.posix.dirname(documentPartPath), `${plural}.xml`);
    const partPath = findRelatedWordPart(entries, documentPartPath, suffix, context.partChanges)
        ?? ((context.partChanges ?? entries).has(standardPath) ? standardPath : undefined);
    if (!partPath)
        return undefined;
    const document = context.partChanges?.read(partPath) ?? parseOoxmlXml(readArchiveText(entries, partPath), partPath);
    const root = document.children.find((node) => (node.kind === 'element'
        && node.name.namespaceUri === context.wordNamespace
        && node.name.localName === plural));
    if (!root)
        throw new Error(`DOCX ${plural} root is missing: ${partPath}`);
    return { partPath, document, root };
}

export function writeWordNotePart(context, { partPath, document }) {
    context.partChanges.write(partPath, document);
}

function notePartContext(context, root) {
    const prefix = root.name.prefix || existingNamespacePrefix(root, context.wordNamespace) || stableNamespacePrefix(context.wordNamespace);
    ensureNamespace(root, prefix, context.wordNamespace);
    return { ...context, root, wordPrefix: prefix };
}

function ensureWordNotesPart(entries, documentPartPath, context, noteType) {
    const existing = openWordNotesPart(entries, documentPartPath, context, noteType);
    if (existing) {
        ensureWordSpecialNoteSettings(entries, documentPartPath, context, noteType, existing.root);
        return existing;
    }
    const plural = `${noteType}s`;
    const partPath = path.posix.join(path.posix.dirname(documentPartPath), `${plural}.xml`);
    const root = wordElement(context, plural);
    ensureNamespace(root, context.wordPrefix, context.wordNamespace);
    const document = { kind: 'document', children: [root] };
    root.children.push(createWordSpecialNote(context, noteType, '-1', 'separator'), createWordSpecialNote(context, noteType, '0', 'continuationSeparator'));
    const relationshipBase = context.wordNamespace === OOXML_NAMESPACE.strictWordprocessingml
        ? 'http://purl.oclc.org/ooxml/officeDocument/relationships'
        : 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    ensurePartRelationship(entries, documentPartPath, `${relationshipBase}/${plural}`, path.posix.relative(path.posix.dirname(documentPartPath), partPath), undefined, context.partChanges);
    ensureContentTypeOverride(entries, `/${partPath}`, `application/vnd.openxmlformats-officedocument.wordprocessingml.${plural}+xml`, context.partChanges);
    ensureWordSpecialNoteSettings(entries, documentPartPath, context, noteType, root);
    return { partPath, document, root };
}

function ensureWordSpecialNoteSettings(entries, documentPartPath, context, noteType, notesRoot) {
    const specialIds = directWordChildrenInEngine(notesRoot, noteType).flatMap((note) => {
        const type = getOoxmlAttribute(note, context.wordNamespace, 'type') ?? 'normal';
        const id = getOoxmlAttribute(note, context.wordNamespace, 'id');
        return id && (type === 'separator' || type === 'continuationSeparator' || type === 'continuationNotice')
            ? [id]
            : [];
    });
    if (specialIds.length === 0)
        return;
    const settings = ensureWordSettingsPart(entries, documentPartPath, context);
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
    writeWordSettingsPart(entries, context, settings);
}

function createWordNoteElement(context, noteType, id, text, mark = '', brackets = false) {
    const referenceStyle = noteType === 'footnote' ? 'FootnoteReference' : 'EndnoteReference';
    const textStyle = noteType === 'footnote' ? 'FootnoteText' : 'EndnoteText';
    return wordElement(context, noteType, [wordAttribute(context, 'id', id)], [
        wordElement(context, 'p', [], [
            wordElement(context, 'pPr', [], [wordElement(context, 'pStyle', [wordAttribute(context, 'val', textStyle)])]),
            wordElement(context, 'r', [], [
                wordElement(context, 'rPr', [], [wordElement(context, 'rStyle', [wordAttribute(context, 'val', referenceStyle)])]),
                ...(brackets?[wordElement(context,'t',[],[textNode('[')])]:[]),
                ...(mark ? createRun(context,{text:mark}).children.filter(node=>isWord(node,'t')) : [wordElement(context, `${noteType}Ref`)]),
                ...(brackets?[wordElement(context,'t',[],[textNode(']')])]:[]),
            ]),
            wordElement(context, 'r', [], [wordElement(context, 'tab')]),
            createRun(context, { text }),
        ]),
    ]);
}

function createWordSpecialNote(context, noteType, id, specialType, text = '') {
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

function requireWordNote(root, context, noteType, noteId) {
    if (!/^[1-9]\d*$/u.test(noteId))
        throw new TypeError(`Invalid DOCX ${noteType} id: ${noteId}`);
    const note = directWordChildrenInEngine(root, noteType).find((candidate) => (getOoxmlAttribute(candidate, context.wordNamespace, 'id') === noteId
        && !['separator', 'continuationSeparator', 'continuationNotice'].includes(getOoxmlAttribute(candidate, context.wordNamespace, 'type') ?? 'normal')));
    if (!note)
        throw new Error(`DOCX ${noteType} does not exist: ${noteId}`);
    return note;
}

function directWordChildrenInEngine(parent, localName) {
    return childOoxmlElements(parent).filter((child) => isWord(child, localName));
}

function validatedWordNoteText(text) {
    if (!text.trim() || text.length > 100_000) {
        throw new TypeError('DOCX note text must contain between 1 and 100,000 characters');
    }
    return text;
}

function validatedWordSectionIndex(sectionId, length) {
    const match = /^word:section:(\d+)$/u.exec(sectionId);
    if (!match)
        throw new TypeError(`Invalid DOCX section id: ${sectionId}`);
    if (length === 0 && match[1] === '0')
        return 0;
    return validatedStructureIndex(Number(match[1]), length, false, 'sectionId');
}

function validatedPageLength(value, name) {
    if (!Number.isFinite(value) || value < 0 || value > 2_000) {
        throw new TypeError(`DOCX page ${name} must be between 0 and 2000 points`);
    }
    return value;
}

function installVectorSource(entries, documentPartPath, context, command, blip, prefix) {
    const relationshipNamespace=wordRelationshipNamespace(context);
    const drawingNamespace=blip.name.namespaceUri;
    const svg = wordVectorIconBytes(command.svgBase64);
    const raster = Buffer.from(command.base64, 'base64');
    if (command.mimeType !== 'image/png' || raster.length < 33
        || !raster.subarray(0, 8).equals(Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]))
        || raster.toString('ascii', 12, 16) !== 'IHDR' || !raster.readUInt32BE(16) || !raster.readUInt32BE(20)) {
        throw new TypeError('A DOCX vector icon requires a PNG compatibility picture');
    }
    const directory = path.posix.dirname(documentPartPath);
    const svgPart = uniquePartPath(entries, path.posix.join(directory, 'media'), sanitizeImageName(command.fileName, 'svg'));
    entries.set(svgPart, svg);
    ensureContentTypeOverride(entries, '/' + svgPart, wordSvgMime, context.partChanges);
    const id = addImageRelationship(entries, documentPartPath, path.posix.relative(directory, svgPart), context.wordNamespace, context.partChanges);
    const svgBlip = ooxmlElement(ooxmlName('asvg', 'svgBlip', OOXML_NAMESPACE.drawingSvg), [
        { name: ooxmlName('xmlns', 'asvg', OOXML_NAMESPACE.xmlns), value: OOXML_NAMESPACE.drawingSvg },
        { name: ooxmlName(prefix, 'embed', relationshipNamespace), value: id },
    ]);
    let list=childOoxmlElements(blip).find(child=>child.name.namespaceUri===drawingNamespace&&child.name.localName==='extLst');
    if(!list) {
        list=ooxmlElement(ooxmlName(blip.name.prefix,'extLst',drawingNamespace),[],[]);
        blip.children.push(list);
    }
    list.children.push(ooxmlElement(ooxmlName(blip.name.prefix,'ext',drawingNamespace),[
        {name:ooxmlName('','uri',''),value:wordSvgExtension},
    ],[svgBlip]));
}

function addWordImagePart(entries, documentPartPath, context, command) {
    const bytes = decodeImage(command.base64);
    if (!['image/png', 'image/jpeg', 'image/gif'].includes(command.mimeType)) {
        throw new TypeError('DOCX picture must be PNG, JPEG or GIF');
    }
    const extension = command.mimeType === 'image/png' ? 'png' : command.mimeType === 'image/jpeg' ? 'jpg' : 'gif';
    const requestedName = sanitizeImageName(command.fileName, extension);
    const mediaDirectory = path.posix.join(path.posix.dirname(documentPartPath), 'media');
    const partPath = uniquePartPath(entries, mediaDirectory, requestedName);
    entries.set(partPath, bytes);
    ensureImageContentType(entries, extension, command.mimeType, context.partChanges);
    const relationshipId = addImageRelationship(entries, documentPartPath, path.posix.relative(path.posix.dirname(documentPartPath), partPath),
        context.wordNamespace, context.partChanges);
    return { relationshipId, requestedName };
}

function addWordImage(entries, documentPartPath, context, command) {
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
    const paragraph = node('w:p', declarations, [node('w:r',{},[drawing])]);
    if(command.svgBase64!==undefined)
        installVectorSource(entries,documentPartPath,context,command,descendantElementsByLocalName(paragraph,'blip')[0],'r');
    setOoxmlAttribute(paragraph, ooxmlName('w14', 'paraId', OOXML_NAMESPACE.word2010), randomWordId());
    ensureNamespace(paragraph, 'w14', OOXML_NAMESPACE.word2010);
    return paragraph;
}

// An rId is local to its source part. Preserve it if any other picture,
// fallback branch or unrecognized extension still uses it. The existing OPC
// graph check then handles other rIds and references from other parts.
function retireWordPictureReference(entries, documentPartPath, context, id) {
    if (!id || !context.partChanges) return;
    const nodes = [context.root];
    while (nodes.length) {
        const node = nodes.pop();
        if (node.attributes.some(attribute => attribute.value === id)) return;
        for (const child of childOoxmlElements(node)) nodes.push(child);
    }
    const relation = partRelationshipById(entries, documentPartPath, id, true, context.partChanges);
    if (!relation?.type.endsWith('/image')) return;
    const path = relation.targetMode === 'External' ? undefined
        : resolveOoxmlInternalRelationshipTarget(documentPartPath, relation.target);
    removePartRelationship(entries, documentPartPath, id, context.partChanges);
    if (path) removePartIfUnreferenced(entries, path, context.partChanges);
}

export function replaceWordImage(entries, documentPartPath, context, command) {
    const placement = requireWordDrawing(context, command.drawingId, 'blip');
    const target = wordPicturePart(placement);
    if (!target) throw new Error(`DOCX DrawingML picture was not found: ${command.drawingId}`);
    const namespace = wordRelationshipNamespace(context);
    const existing = target.blip.attributes.find(item => item.name.namespaceUri === namespace && ['embed', 'link'].includes(item.name.localName));
    const prefix = existing?.name.prefix || 'r';
    const replaced = new Set([target.blip, ...descendantElementsByLocalName(target.blip, 'svgBlip')]
        .flatMap(node => node.attributes.filter(a => a.name.namespaceUri === namespace && ['embed', 'link'].includes(a.name.localName))
            .map(a => a.value)));
    const { relationshipId } = addWordImagePart(entries, documentPartPath, context, command);
    ensureNamespace(target.blip, prefix, namespace);
    setOoxmlAttribute(target.blip, ooxmlName(prefix, 'embed', namespace), relationshipId);
    setOoxmlAttribute(target.blip, ooxmlName(prefix, 'link', namespace), undefined);
    for (const list of childOoxmlElements(target.blip).filter(node => node.name.localName === 'extLst')) {
        for (const extension of childOoxmlElements(list)) {
            if (descendantElementsByLocalName(extension, 'svgBlip').length) removeNode(list, extension);
        }
        if (!childOoxmlElements(list).length) removeNode(target.blip, list);
    }
    if(command.svgBase64!==undefined)installVectorSource(entries,documentPartPath,context,command,target.blip,prefix);
    for (const id of replaced) retireWordPictureReference(entries, documentPartPath, context, id);
}

// Inline DrawingML cannot contain anchor children. Keep only the layout on
// this AST node while inline. An undo, a deleted picture or another document
// cannot reuse it via a colliding drawing ID. It is not part of serialized XML.
const anchorAttributes = new Set(['simplePos','relativeHeight','behindDoc','locked','layoutInCell','allowOverlap',
    'distT','distB','distL','distR']);
const anchorNodes = new Set(['simplePos','positionH','positionV','wrapNone','wrapSquare','wrapTight','wrapThrough','wrapTopAndBottom']);
function rememberAnchor(placement) {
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
function restoreAnchor(placement, previous) {
    for (const {name,value} of previous.attributes) setOoxmlAttribute(placement,name,value);
    for (const child of previous.children) {
        const index = placement.children.findIndex(node=>node.name?.namespaceUri===placement.name.namespaceUri &&
            (node.name.localName===child.name.localName ||
             (node.name.localName.startsWith('wrap') && child.name.localName.startsWith('wrap'))));
        if (index>=0) placement.children[index]=child;
    }
}

function patchWordImageProperties(entries, documentPartPath, context, command) {
    if (!command.drawingId || command.drawingId.length > 512) {
        throw new TypeError('DOCX image drawingId is invalid');
    }
    const matches = descendantElementsByLocalName(context.root, 'docPr').filter((element) => {
        const parent = findParent(context.root, element);
        return (parent?.name.localName === 'inline' || parent?.name.localName === 'anchor')
            && getOoxmlAttribute(element, undefined, 'id') === command.drawingId;
    });
    if (matches.length === 0) {
        const legacy = descendantElementsByLocalName(context.root, 'shape')
            .concat(...['arc', 'curve', 'group', 'line', 'oval', 'polyline', 'rect', 'roundrect']
            .map((name) => descendantElementsByLocalName(context.root, name)))
            .filter((element) => element.name.namespaceUri === OOXML_NAMESPACE.vml)
            .filter((element) => getOoxmlAttribute(element, undefined, 'id') === command.drawingId)
            .filter((element) => descendantElementsByLocalName(element, 'imagedata').length > 0);
        if (legacy.length === 1 && command.pictureStyle === undefined && command.crop === undefined && command.hidden === undefined
            && command.layerTarget === undefined && command.shapeAdjustment === undefined && command.shapePathPoint === undefined) {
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
    const docPr = matches[0];
    let placement = findParent(context.root, docPr);
    if (!placement || (placement.name.localName !== 'inline' && placement.name.localName !== 'anchor')) {
        throw new Error(`DOCX image placement is invalid: ${command.drawingId}`);
    }
    const standalone = descendantElementsByLocalName(placement, 'graphicData')[0]?.children
        .find(node => node.kind === 'element' && ['wsp', 'sp'].includes(node.name.localName));
    const operations=[];
    if(command.width!==undefined||command.height!==undefined)operations.push('noResize');
    if(command.rotation!==undefined)operations.push('noRot');
    if(command.horizontalOffset!==undefined||command.verticalOffset!==undefined||command.placement!==undefined)operations.push('noMove');
    if(!standalone && operations.length)checkDrawingLocks(placement,operations);
    if(command.shapeOutline!==undefined)setWordShapeOutline(standalone,command.shapeOutline);
    const locks = standalone ? descendantElementsByLocalName(standalone, 'spLocks') : [];
    const locked = name => locks.some(node => ['1', 'true'].includes(getOoxmlAttribute(node, undefined, name)));
    if ((command.width !== undefined || command.height !== undefined) && locked('noResize')) throw new Error('This Word shape cannot be resized');
    if (operations.includes('noMove') && locked('noMove')) throw new Error('This Word shape cannot be moved');
    if (command.rotation !== undefined && locked('noRot')) throw new Error('This Word shape cannot be rotated');
    const requestedPlacement = command.placement
        ?? (command.wrap !== undefined || command.behindText !== undefined || placement.name.localName === 'anchor' ? 'floating' : 'inline');
    if (!['inline', 'floating'].includes(requestedPlacement)) throw new TypeError('Invalid DOCX drawing placement');
    const changesPlacement = (requestedPlacement === 'floating') !== (placement.name.localName === 'anchor');
    if (changesPlacement) {
        const parent = findParent(context.root, placement);
        if (!parent)
            throw new Error(`DOCX image placement parent is missing: ${command.drawingId}`);
        const replacement = {
            ...placement,
            name: ooxmlName(placement.name.prefix || 'wp', requestedPlacement === 'floating' ? 'anchor' : 'inline', placement.name.namespaceUri),
            attributes: [...placement.attributes],
            children: [...placement.children],
        };
        if (requestedPlacement === 'inline') replacement.formerAnchor = rememberAnchor(placement);
        parent.children.splice(parent.children.indexOf(placement), 1, replacement);
        placement = replacement;
        patchDrawingPlacementAttributes(placement, requestedPlacement);
    }
    patchDrawingExtent(placement, command.width, command.height);
    if (command.hidden !== undefined) {
        if (typeof command.hidden !== 'boolean') throw new TypeError('Invalid DOCX drawing visibility');
        setOoxmlAttribute(docPr, ooxmlName('', 'hidden', ''), command.hidden ? '1' : undefined);
    }
    if (command.layerTarget !== undefined) reorderWordDrawingLayer(context, placement, command);
    if (command.shapeAdjustment !== undefined) setWordShapeAdjustment(placement, command.shapeAdjustment);
    if (command.shapePathPoint !== undefined) setWordShapePathPoint(context, placement, command.shapePathPoint);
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
        setOoxmlAttribute(transforms[0], ooxmlName('', 'rot', ''), String(Math.round(command.rotation * 60_000)));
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

export function insertWordChart(entries, documentPartPath, context, command) {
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
    if (!Array.isArray(series) || series.length > 32
        || series.some(item => !item || !Array.isArray(item.categories) || item.categories.length > 10_000
            || typeof item.name !== 'string' || item.name.length > 512)) {
        throw new TypeError('The chart must have at most 32 series and 10,000 categories per series');
    }
    const parent = path.posix.dirname(documentPartPath);
    const chartPath = uniquePartPath(partChanges, path.posix.join(parent, 'charts'), 'chart.xml');
    const workbookPath = uniquePartPath(partChanges, path.posix.join(parent, 'embeddings'), 'chart-data.xlsx');
    const id = ensurePartRelationship(entries, documentPartPath, r + '/chart', path.posix.relative(parent, chartPath), undefined, partChanges);
    const workbookTarget = path.posix.relative(path.posix.dirname(chartPath), workbookPath);
    const workbookRelationshipId = ensurePartRelationship(entries, chartPath, r + '/package', workbookTarget, undefined, partChanges);
    const created = createOfficeChartParts({
        profile: { conformance: strict ? 'strict' : 'transitional', chart: c, drawingml: a, relationshipAttributes: r },
        workbookRelationshipId, chartType: command.chartType, title, series, explicitPaint: true,
    }, (values, strict) => partChanges.createWorkbook(workbookPath, values, strict));
    ensureContentTypeOverride(entries, '/' + chartPath, 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml', partChanges);
    ensureContentTypeOverride(entries, '/' + workbookPath, CHART_WORKBOOK_TYPE, partChanges);
    partChanges.write(chartPath, created.chart);
    const occupied = new Set(descendantElementsByLocalName(context.root, 'docPr')
        .map(node => getOoxmlAttribute(node, undefined, 'id')));
    const drawingId = nextNumericId(occupied, 1);
    const namespaces = { w: context.wordNamespace, r, wp, a, c };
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
    const drawing = ooxmlElement(ooxmlName('w', 'drawing', namespaces.w), [], [inline]);
    const run = ooxmlElement(ooxmlName('w', 'r', namespaces.w), [], [drawing]);
    insertBodyBlock(context, command.afterParagraphId, ooxmlElement(ooxmlName('w', 'p', namespaces.w), declarations, [run]));
}

function updateWordChart(entries, documentPartPath, context, command) {
    const { partChanges } = context;
    const drawing = requireWordDrawing(context, command.drawingId, 'chart');
    const chartReference = descendantElementsByLocalName(drawing, 'chart')[0];
    const relationshipId = getOoxmlAttribute(chartReference, undefined, 'id');
    const chartTarget = relationshipId
        ? relationshipTargetById(entries, documentPartPath, relationshipId, partChanges)
        : undefined;
    const chartPartPath = chartTarget && createOoxmlPartLookup(partChanges)(chartTarget);
    if (!chartPartPath) {
        throw new Error(`DOCX chart part does not exist: ${command.drawingId}`);
    }
    const document = partChanges.read(chartPartPath);
    const root = document.children.find((node) => node.kind === 'element');
    const chart = root && (root.name.localName === 'chart' ? root : descendantElementsByLocalName(root, 'chart')[0]);
    if (!root || !chart)
        throw new Error(`DOCX chart XML is invalid: ${chartPartPath}`);
    const chartNamespace = chart.name.namespaceUri;
    const chartPrefix = chart.name.prefix;
    const drawingNamespace = chartNamespace.includes('purl.oclc.org')
        ? OOXML_NAMESPACE.strictDrawingml
        : OOXML_NAMESPACE.drawingml;
    const drawingPrefix = descendantElementsByLocalName(root, 't')
        .find(({ name }) => name.namespaceUri === drawingNamespace)?.name.prefix || 'a';
    if (chartNamespace === 'http://schemas.microsoft.com/office/drawing/2014/chartex') {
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
            existingText.forEach((node, index) => setElementText(node, index ? '' : command.title));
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
        let legend = directDrawingChild(chart, 'legend');
        if (!legend) {
            legend = chartElement(chartPrefix, chartNamespace, 'legend');
            const plotVisibleOnly = directDrawingChild(chart, 'plotVisOnly');
            chart.children.splice(plotVisibleOnly ? chart.children.indexOf(plotVisibleOnly) : chart.children.length, 0, legend);
        }
        if (command.legend.position !== undefined) {
            const position = ensureDrawingChild(legend, chartPrefix, chartNamespace, 'legendPos');
            setOoxmlAttribute(position, ooxmlName('', 'val', ''), chartLegendPositionValue(command.legend.position));
        }
        if (command.legend.overlay !== undefined) {
            const overlay = ensureDrawingChild(legend, chartPrefix, chartNamespace, 'overlay');
            setOoxmlAttribute(overlay, ooxmlName('', 'val', ''), command.legend.overlay ? '1' : '0');
        }
    }
    if (command.plotVisibleOnly !== undefined) {
        const visible = ensureDrawingChild(chart, chartPrefix, chartNamespace, 'plotVisOnly');
        setOoxmlAttribute(visible, ooxmlName('', 'val', ''), command.plotVisibleOnly ? '1' : '0');
    }
    if (command.displayBlanksAs !== undefined) {
        const blanks = ensureDrawingChild(chart, chartPrefix, chartNamespace, 'dispBlanksAs');
        setOoxmlAttribute(blanks, ooxmlName('', 'val', ''), command.displayBlanksAs);
    }
    const plotArea = directDrawingChild(chart, 'plotArea');
    const plots = (plotArea ? childOoxmlElements(plotArea) : [])
        .filter(({ name }) => CHART_PLOT_LOCAL_NAMES.has(name.localName));
    if (command.chartType) changeWordChartType(plots, command.chartType, chartPrefix, chartNamespace, drawingNamespace);
    if (command.embeddedSeries) {
        patchWordEmbeddedChartSeries(entries, partChanges, chartPartPath, root, plots, command.embeddedSeries, chartPrefix, chartNamespace);
    }
    for (const edit of command.series ?? []) {
        const plot = plots[validatedStructureIndex(edit.plotIndex, plots.length, false, 'chart plot index')];
        if (!plot)
            throw new Error(`DOCX chart plot does not exist: ${edit.plotIndex}`);
        const series = childOoxmlElements(plot).filter(({ name }) => name.localName === 'ser');
        const target = series[validatedStructureIndex(edit.seriesIndex, series.length, false, 'chart series index')];
        if (!target)
            throw new Error(`DOCX chart series does not exist: ${edit.seriesIndex}`);
        if (edit.name !== undefined)
            patchChartSeriesName(target, edit.name, chartPrefix, chartNamespace);
        if (edit.categories !== undefined) {
            patchChartSeriesValues(target, 'cat', edit.categories, false, chartPrefix, chartNamespace);
        }
        if (edit.values !== undefined) {
            patchChartSeriesValues(target, 'val', edit.values, true, chartPrefix, chartNamespace);
        }
        if (edit.xValues !== undefined) {
            patchChartSeriesValues(target, 'xVal', edit.xValues, true, chartPrefix, chartNamespace);
        }
        if (edit.yValues !== undefined) {
            patchChartSeriesValues(target, 'yVal', edit.yValues, true, chartPrefix, chartNamespace);
        }
        if (edit.bubbleSizes !== undefined) {
            patchChartSeriesValues(target, 'bubbleSize', edit.bubbleSizes, true, chartPrefix, chartNamespace);
        }
    }
    partChanges.write(chartPartPath, document);
}

function changeWordChartType(plots, type, prefix, namespace, drawingNamespace) {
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
    function keep(element, shared, specific) {
        if (childOoxmlElements(element).some(child => child.name.namespaceUri !== namespace
            || !shared.has(child.name.localName) && !specific.has(child.name.localName))) {
            throw new Error('The source plot has settings that cannot be converted');
        }
        element.children = element.children.filter(node => node.kind !== 'element' || shared.has(node.name.localName));
    }
    keep(plot, sharedPlot, specificPlot);
    for (const [index, series] of childOoxmlElements(plot).filter(({ name }) => name.localName === 'ser').entries()) {
        keep(series, sharedSeries, specificSeries);
        applyOfficeChartSeriesPaint(series, drawingNamespace, type === 'column' ? 'bar' : 'line', index);
    }
    plot.name = ooxmlName(plot.name.prefix, expected, namespace);
    const groupingType = type === 'column' ? 'clustered' : 'standard';
    if (grouping) setOoxmlAttribute(grouping, ooxmlName('', 'val', ''), groupingType);
    else plot.children.unshift(chartElement(prefix, namespace, 'grouping', [unqualifiedAttribute('val', groupingType)]));
    if (type === 'column') plot.children.unshift(chartElement(prefix, namespace, 'barDir', [unqualifiedAttribute('val', 'col')]));
}

function patchWordEmbeddedChartSeries(entries, partChanges, part, root, plots, edit, prefix, namespace) {
    const plot = plots[validatedStructureIndex(edit.plotIndex, plots.length, false, 'chart plot index')];
    const series = childOoxmlElements(plot).filter(({ name }) => name.localName === 'ser');
    const target = series[validatedStructureIndex(edit.seriesIndex, series.length, false, 'chart series index')];
    const numberReference = directDrawingChild(directDrawingChild(target, 'val'), 'numRef');
    const formula = directDrawingChild(numberReference, 'f');
    const previous = formula ? textContentInEngine(formula) : '';
    const count = Number(getOoxmlAttribute(directDrawingChild(directDrawingChild(numberReference, 'numCache'), 'ptCount'), undefined, 'val'));
    if (!previous || !Number.isSafeInteger(count) || count < 1 || count > 100_000) throw new Error('The series requires an existing numeric cell reference and cache');
    const id = getOoxmlAttribute(directDrawingChild(root, 'externalData'), undefined, 'id');
    const relationship = id && partRelationshipById(entries, part, id, true, partChanges);
    const resolvedTarget = relationship && relationship.targetMode !== 'External'
        ? createOoxmlPartLookup(partChanges)(resolveRelationshipTarget(part, relationship.target)) : undefined;
    const relationships = relationship ? [{ id, ...relationship, resolvedTarget }] : [];
    const workbook = chartWorkbook(root, relationships);
    const staged = workbook?.kind === 'embedded' && partChanges.workbook(workbook.partPath);
    if (!staged) throw new Error('Editing series data requires a local embedded XLSX workbook');
    if (edit.categories !== undefined) {
        const labels=edit.categories;
        if (edit.values!==undefined || edit.valueFormula!==undefined || !Array.isArray(labels) || labels.length!==count ||
            labels.some(label=>typeof label!=='string' || label.length>32767 || /[\u0000-\u0008\u000b\u000c\u000e-\u001f]/u.test(label))) {
            throw new TypeError('Enter one text label for each existing chart category');
        }
        const category=directDrawingChild(directDrawingChild(target,'cat'),'strRef');
        const source=category && directDrawingChild(category,'f');
        const range=source && sheetRange(textContentInEngine(source));
        if(!range?.sheet || (range.end.column!==range.start.column && range.end.row!==range.start.row) ||
            range.end.column-range.start.column+range.end.row-range.start.row+1!==count)
            throw new Error('Editing categories requires a local one-dimensional text range');
        const matching=new Set();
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
        const lookup=staged.sheet(range.sheet);
        const changes=labels.flatMap((value,i)=>{
            const row=range.start.row+(vertical?i:0),column=range.start.column+(vertical?0:i);
            const cell=sheetColumn(column)+row;
            const prior=lookup(row,column,staged.pending[range.sheet.toLowerCase()+'!'+cell])?.value;
            if(typeof prior!=='string')throw new Error('Chart category source is not a text cell: '+cell);
            return prior===value?[]:[{sheet:range.sheet,cell,value}];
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
    const currentValues = readChartWorkbookValues(staged.sheet, next, count, staged.pending);
    const values = edit.values ?? currentValues;
    if (!Array.isArray(values) || values.length !== count || values.some(value => typeof value !== 'number' || !Number.isFinite(value))) {
        throw new TypeError('Enter one finite number for each existing category');
    }
    if (edit.values !== undefined && values.some((value, index) => value !== currentValues[index])) {
        const range = sheetRange(previous);
        const originalFormula = formula;
        const overlap = descendantElementsByLocalName(root, 'f').find(node => {
            if (node === originalFormula) return false;
            const other = sheetRange(textContentInEngine(node));
            return other?.sheet?.toLowerCase() === range.sheet.toLowerCase()
                && other.start.column <= range.end.column && range.start.column <= other.end.column
                && other.start.row <= range.end.row && range.start.row <= other.end.row;
        });
        if (overlap) throw new Error('Multiple chart sources share these cells. Change the values in the source workbook.');
        const columnSeries = range.start.column === range.end.column;
        const changes = values.flatMap((value, index) => value === currentValues[index] ? [] : [{
            sheet: range.sheet,
            cell: sheetColumn(range.start.column + (columnSeries ? 0 : index)) + (range.start.row + (columnSeries ? index : 0)),
            value,
        }]);
        staged.update(changes);
    }
    patchChartSeriesValues(target, 'val', values, true, prefix, namespace);
    setElementText(formula, next);
}

function updateWordChartEx(root, chart, command, prefix, namespaceUri) {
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
    const plotGroups = new Map();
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
