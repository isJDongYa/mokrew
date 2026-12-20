// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.docx/src/docxRuntime/engine/wordDocumentEditor.part04.mjs
import { modelNamespaces } from '../../wordModel3d.js';
import { newWordPart } from './wordNodes.js';
import { collectWordMoveRanges as collectMoveRanges, completeWordMovePairs } from '../../wordMoveRanges.js';
import { nextDocumentIdentifierBytes } from './wordIdentifiers.js';
import * as path from 'node:path';
import { resolveOfficeDocumentPart } from '@mokrew/document/opc/projection/xml';
import { OOXML_NAMESPACE, SUPPORTED_DOCX_NAMESPACES, childOoxmlElements, findOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName, parseOoxmlXml, processMarkupCompatibility, serializeOoxmlXml, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/index';
import { officePackageFromArchive, readArchiveText, writeArchiveText, } from '@mokrew/document/opc/opc/package';
import { nativeWordIdentifier, storedWordParagraphId, syntheticWordParagraphId, syntheticWordStructuralId } from '../../wordIdentifiers.js';
import { wordTableMembers, wordTableRowGrid } from '../../wordTableGrid.js';
import { findWordCustomXmlParent, parseWordCustomXmlStores, resolveWordCustomXmlBinding, setWordCustomXmlSelectionValue, } from '../../parser/customXmlBinding.js';
import { parseWordAltChunkSource, } from '../../parser/wordAltChunk.js';
import { wordNamespaces, applyWordDocumentCommand, materializeWordAltChunk, deleteWordAltChunk, createAltChunkMaterializedBlock, altChunkRunEdit, requireWordAltChunkTarget, updateWordContentControl, insertWordRepeatingSectionItem, deleteWordRepeatingSectionItem, openWordContentControl, wordContentControlType, assertWordContentControlEditable, parseContentControlBoolean, patchWordCheckbox, setExistingOrWordAttribute, replaceWordContentControlText, wordDataBinding, repeatingSectionItemIndex, requireWordRepeatingSection, wordRepeatingSectionItems, assertRepeatingSectionItemMutationAllowed, assertArrayIndex, resolveRepeatingSectionBinding, renumberClonedContentControls, clearClonedRepeatingSectionItem, clearCustomXmlLeafValues } from './wordDocumentEditor.part01.js';
import { pasteWordParagraphs, addWordComment, deleteWordComment, replyWordComment, setWordCommentResolved, validateWordCommentTextAndAuthor, createWordCommentParagraph, commentParagraphIdentifier, ensureCommentParagraphIdentifier, openCommentsExtended, ensureCommentsExtended, ensureCommentExtension, createWordCommentTask, updateWordCommentTask, undoWordCommentTaskEvent, ensureWordCommentDurableId, openCommentsIdsPart, ensureCommentsIdsPart, openDocumentTasksPart, ensureDocumentTasksPart, deleteWordCommentTaskMetadata, findDocumentTask, directChildByLocalName, evaluateDocumentTaskState, undoneDocumentTaskEventIds, validWordTaskHistory, currentDocumentTaskAnchor, commentAnchorSignedId, DOCUMENT_TASK_ACTIONS, commentTaskEvent, commentTaskAnchor, taskElement, taskAttribute, taskUserAttributes, validateCommentTaskUser, validateCommentTaskUsers, validateCommentTaskTitle, validateCommentTaskSchedule, validateCommentTaskPriority, validateCommentTaskProgress, commentTaskTimestamp, randomTaskGuid, normalizeDurableId, randomPositiveDurableId, durableIdToSignedDecimal, signedDecimalToDurableId, insertCommentBoundary, splitWordChildrenAtOffset, splitWordNodeAtOffset } from './wordDocumentEditor.part02.js';
import { protectedComplexFieldBoundary, descendantFieldControlTypes, insertWordField, updateWordField, deleteWordField, createComplexFieldNodes, fieldControlRun, fieldTextRun, enumerateWordFieldTargets, requireWordFieldTarget, insertBeforeComplexFieldBoundary, topLevelFieldChild, containsNode, setFieldText, setOptionalWordBooleanAttribute, validatedFieldInstruction, validatedFieldResult, insertWordSymbol, updateWordSymbol, deleteWordSymbol, createWordSymbolRun, setWordSymbolRunFont, requireWordSymbolAtOffset, validatedWordSymbol, wordSymbolCharacter, insertWordMath, updateWordMath, deleteWordMath, requireWordMathTarget, enumerateWordMathTargets, createWordMathExpression, validatedMathMatrix, validateMathDelimiterPair, mathTextRun, mathElement, mathAttribute, wordMathNamespace, validatedMathText, cloneWordElement, cloneOoxmlNode, wordVisibleTextLength, isMathRoot, isMathTextElement, isWordTextElement, removeWordCommentAnchors, findRelatedWordPart, validatedTextOffset, moveWordText, moveWordParagraphs, wordParagraphHasUnresolvedTextRevision, markMovedParagraph } from './wordDocumentEditor.part03.js';
import { repositionWordProtectedZeroWidthRuns, stripWordProtectedZeroWidthRuns, splitWordCurrentNodesAtOffset, wordCurrentTextLength, commonTextAffixes, isLowSurrogate, isHighSurrogate, sliceWordTextRunEdits, wordVisibleTextValue, revisionRuns, deletedWordRun, usedWordRevisionIds, wordRevisionElement, validatedRevisionMetadata, isEditableTextContainer, containsProtectedRunContent, patchParagraphFormat, patchTabStops, patchTrackedParagraphFormat, wordPropertyState, requireListNumberingId, requireParagraphListNumberingId, ensureWordListDefinitions, ensureWordCustomListDefinition, validateWordListDefinition, findMatchingListDefinition, addNumberingPictureBullet, pruneGeneratedWordListDefinitions, referencedWordNumberingIds, isGeneratedListId, collectPictureRelationshipIds, hasInternalRelationshipTarget, findCompatibleNumbering, createListAbstract, nextNumericId, createParagraph, createEditableRunNode, validateWordStructuredInlineElementExclusivity, validateWordStoryReferenceMark, wordStoryReferenceMarkElementName, validateWordNoteSeparatorMark, wordNoteSeparatorMarkElementName, createWordMathAstExpression } from './wordDocumentEditor.part05.js';
import { importWordMathAstNode, importedMathQualifiedName, existingNamespacePrefix, stableNamespacePrefix, validXmlLocalName, validatedWordHyperlink, createRun, validateWordLastRenderedPageBreakEdit, validateWordDynamicBlockEdit, wordDynamicBlockElementName, validateWordHyphenEdit, validateWordPositionalTabEdit, validateWordRubyEdit, createWordRuby, validateWordBreakEdit, createTable, setWordTableProperties, setWordTableRowProperties, setWordTableCellProperties, patchTrackedWordProperties, patchWordTableProperties, patchWordTableRowProperties, patchWordTableCellProperties, patchWordPropertyValue, patchWordPropertyToggle, patchWordTableWidth, patchWordPointMeasure, patchWordShading, patchWordBorders, patchWordCellMargins, validatedPointValue, validatedShortToken, validatedOoxmlColor, validateWordTableTextDirection, insertWordPropertyChild, insertWordTableRow, deleteWordTableRow, insertWordTableColumn, deleteWordTableColumn, nextWordStructuralRevision, markWordTableRowRevision, markWordTableCellRevision, markWordTableColumnDeletion, mergeWordTableCells, splitWordTableCell } from './wordDocumentEditor.part06.js';
import { tableCellsForExactGridRange, tableCellAtGridColumn, setTableCellVerticalMerge, tableCellVerticalMerge, ensureWordTableGrid, tableRowGridColumnCount, tableCellGridSpan, setTableCellGridSpan, insertWordTableCellAtGridColumn, deleteWordTableCellAtGridColumn, createTableCell, validatedStructureIndex, createPageBreak, insertBodyBlock, patchSectionLayout, insertWordSectionBreak, deleteWordSectionBreak, setWordHeaderFooter, wordPageNumberField, deleteWordHeaderFooter, wordStoryReferenceInsertionIndex, insertWordNote, updateWordNote, updateWordNoteSpecialStory, nextWordSpecialNoteId, deleteWordNote, openWordNotesPart, ensureWordNotesPart, ensureWordSpecialNoteSettings, createWordNoteElement, createWordSpecialNote, requireWordNote, directWordChildrenInEngine, validatedWordNoteText, validatedWordSectionIndex, validatedPageLength, addWordImage, patchWordImageProperties, updateWordChart, updateWordChartEx } from './wordDocumentEditor.part07.js';
import { patchChartExSeriesName, ensureChartExSeriesData, patchChartExDimension, replaceChartExLevelPoints, insertBeforeDrawingChildren, updateWordDiagram, WORDPROCESSING_INK_URI, INKML_NAMESPACE, insertWordInk, updateWordInk, deleteWordInkDrawing, requireWordInkTarget, findWordInkTargets, validateWordInkEdit, createInkMlPart, patchInkMlBrush, patchInkMlTraces, inkBrushProperties, inkTraceFormatChannels, inkChannelsForTraces, inkTraceText, formatInkNumber, validatedOptionalDrawingText, updateWordLegacyDrawing, deleteWordLegacyDrawing, requireWordLegacyDrawing, patchVmlShapeStyle, vmlParentGroupCoordinateSpace, vmlGroupCoordinateSpace, parseVmlStyleDeclarations, engineVmlLayoutLength, roundVmlCoordinate, patchVmlTextBoxProperties, patchVmlTextBoxText, patchVmlWrap, patchVmlStyleAttribute, replaceWordOlePart, replaceWordOleLinkTarget, replaceWordOlePreview, replacePartRelationshipTarget, removeRelationshipAndUnusedPart, removePartIfUnreferenced, archivePartIsReferenced, sourcePartPathFromRelationships, getRelationshipId, closestAncestor, closestAncestorByLocalName, pruneEmptyLegacyContainers, validatedDrawingLength, validatedDrawingOffset, validatedDrawingRotation, validatedDrawingColor, validatedMimeType, decodeBinaryPart } from './wordDocumentEditor.part08.js';
import { safePartExtension, sanitizePartFileName, CHART_PLOT_LOCAL_NAMES, requireWordDrawing, patchChartSeriesName, patchChartSeriesValues, replaceChartCachePoints, resizeChartFormula, validateDrawingText, directDrawingChild, ensureDrawingChild, chartElement, setElementText, textNode, textContentInEngine, chartLegendPositionValue, patchDrawingPlacementAttributes, patchDrawingExtent, reorderDrawingPlacementChildren, drawingWrapElement, drawingWrapFromPlacement, drawingOffsetFromPlacement, addImageRelationship, ensurePartRelationship, relationshipTargetById, partRelationshipById, removePartRelationship, nextWordStoryPartPath, ensureWordDocumentSetting, removeWordDocumentSetting, ensureContentTypeOverride, removeContentTypeOverride, ensureImageContentType, patchValChild, patchToggleChild, patchNumericProperty, ensureWordChild, directWordChild, removeDirectWordChild, wordElement, wordValElement, wordAttribute, wordName, attribute, unqualifiedAttribute, wordRelationshipNamespace, ensureIgnorableNamespace, ensureNamespace, isWord, insertAfter, removeNode, findParent, findAncestor, visit, descendantElementsByLocalName, decodeImage, sanitizeImageName, uniquePartPath, relationshipPartPath, assertGridSize, randomWordId, deterministicWordIdentifier, pointUpdate, pointsToTwips, pointsToEmu, pointsToSignedEmu, numberValue, normalizeColor, positiveDimension, escapeXml } from './wordDocumentEditor.part09.js';

import { insertWordSetting } from './wordSettingsOrder.js';

function replaceMovedParagraphKind(context, paragraph, from, to, nextRevisionId, author, date) {
    const revisions = findOoxmlElements(paragraph, context.wordNamespace, from);
    for (const revision of revisions) {
        const parent = findParent(paragraph, revision);
        if (!parent)
            throw new Error('DOCX moved paragraph revision parent is missing');
        parent.children.splice(parent.children.indexOf(revision), 1, wordElement(context, to, [
            wordAttribute(context, 'id', nextRevisionId()),
            wordAttribute(context, 'author', author),
            wordAttribute(context, 'date', date),
        ], revision.children.map(cloneOoxmlNode)));
    }
}

function resolveWordRevision(context, revisionId, resolution, { projection = false, allowMissing = false } = {}) {
    const normalizedId = revisionId.trim();
    if (!normalizedId)
        throw new TypeError('DOCX revision id must not be empty');
    if (resolveWordTableStructureRevision(context, normalizedId, resolution, projection))
        return;
    const movePair = pairedWordMoveRevision(context, normalizedId, projection);
    if (movePair) {
        for (const range of [...movePair.ranges].reverse()) {
            const removesRange = resolution === 'accept' ? range.kind === 'moveFrom' : range.kind === 'moveTo';
            if (range.parent !== range.endParent) {
                resolveWordCrossParagraphMove(context, range, removesRange);
                continue;
            }
            const startIndex = range.parent.children.indexOf(range.start);
            const endIndex = range.parent.children.indexOf(range.end);
            if (startIndex < 0 || endIndex <= startIndex) {
                throw new Error(`DOCX move range is malformed: ${range.name}`);
            }
            if (removesRange) {
                range.parent.children.splice(startIndex, endIndex - startIndex + 1);
                continue;
            }
            unwrapWordMoveRange(context, range.parent, range.start, range.end, movePair.revisionIds);
            range.parent.children.splice(range.parent.children.indexOf(range.end), 1);
            range.parent.children.splice(startIndex, 1);
        }
        return;
    }
    const targetRevisionIds = new Set([normalizedId]);
    let matches = 0;
    const resolveChildren = (parent, ancestors = []) => {
        for (let index = 0; index < parent.children.length; index += 1) {
            const child = parent.children[index];
            if (child.kind !== 'element')
                continue;
            const revisionKind = wordRevisionContainerKind(child);
            const propertyRevisionKind = wordPropertyRevisionKind(child);
            const childRevisionId = revisionKind || propertyRevisionKind
                ? getOoxmlAttribute(child, context.wordNamespace, 'id')
                : undefined;
            if (propertyRevisionKind && targetRevisionIds.has(childRevisionId ?? '')) {
                matches += 1;
                resolveWordPropertyRevision(parent, index, child, resolution);
                index -= 1;
                continue;
            }
            // Snapshots describe the former state, not another set of live edits.
            if (propertyRevisionKind) continue;
            if (revisionKind && targetRevisionIds.has(childRevisionId ?? '')) {
                matches += 1;
                const keepsContents = resolution === 'accept'
                    ? revisionKind === 'ins' || revisionKind === 'moveTo'
                    : revisionKind === 'del' || revisionKind === 'moveFrom';
                const [paragraph, properties] = ancestors.slice(-2);
                if (paragraph && properties && isWord(paragraph, 'p') && isWord(properties, 'pPr') && isWord(parent, 'rPr')
                    && (revisionKind === 'ins' || revisionKind === 'del')) {
                    if (!keepsContents) mergeWordParagraphMark(paragraph, properties, ancestors.at(-3));
                    parent.children.splice(index--, 1);
                    continue;
                }
                const replacement = keepsContents
                    ? child.children.map((node) => restoreRejectedDeletionText(context, node, revisionKind))
                    : [];
                parent.children.splice(index, 1, ...replacement);
                for (const replacementNode of replacement) {
                    if (replacementNode.kind === 'element')
                        resolveChildren(replacementNode, [...ancestors, parent]);
                }
                index += replacement.length - 1;
                continue;
            }
            const before = matches;
            resolveChildren(child, [...ancestors, parent]);
            if (matches !== before && isWord(child, 'hyperlink') && !childOoxmlElements(child).length) {
                parent.children.splice(index--, 1);
            }
        }
    };
    resolveChildren(context.document);
    if (matches === 0 && !projection && !allowMissing)
        throw new Error(`DOCX revision was not found: ${normalizedId}`);
}

function mergeWordParagraphMark(paragraph, properties, container) {
    if (!container) return;
    const currentIndex = container.children.indexOf(paragraph);
    const following = container.children.slice(currentIndex + 1).find(node =>
        node.kind === 'element' && ['p', 'tbl', 'sdt', 'altChunk', 'sectPr'].includes(node.name.localName));
    if (!following || !isWord(following, 'p')) return;
    const followingProperties = childOoxmlElements(following).find(node => isWord(node, 'pPr'));
    const followingIndex = container.children.indexOf(following);
    // The surviving end mark has the following paragraph's properties.
    paragraph.children = [
        ...(followingProperties ? [followingProperties] : []),
        ...paragraph.children.filter(node => node !== properties),
        ...container.children.slice(currentIndex + 1, followingIndex),
        ...following.children.filter(node => node !== followingProperties),
    ];
    container.children.splice(currentIndex + 1, followingIndex - currentIndex);
}

function resolveWordTableStructureRevision(context, revisionId, resolution, projection = false) {
    const matches = [];
    const inspect = (parent) => {
        for (const child of parent.children) {
            if (child.kind !== 'element')
                continue;
            const id = getOoxmlAttribute(child, context.wordNamespace, 'id');
            if (id === revisionId) {
                if (parent.kind === 'element' && isWord(parent, 'trPr')
                    && (isWord(child, 'ins') || isWord(child, 'del'))) {
                    const row = findParent(context.root, parent);
                    if (row && isWord(row, 'tr')) {
                        matches.push({ marker: child, kind: isWord(child, 'ins') ? 'row-insert' : 'row-delete', owner: row });
                    }
                }
                else if (isWord(child, 'cellIns') || isWord(child, 'cellDel')) {
                    const properties = parent.kind === 'element' && isWord(parent, 'tcPr') ? parent : undefined;
                    const cell = properties && findParent(context.root, properties);
                    if (cell && isWord(cell, 'tc')) {
                        matches.push({ marker: child, kind: isWord(child, 'cellIns') ? 'cell-insert' : 'cell-delete', owner: cell });
                    }
                }
            }
            inspect(child);
        }
    };
    inspect(context.document);
    if (matches.length === 0)
        return false;
    const kinds = new Set(matches.map(({ kind }) => kind));
    if (kinds.size !== 1)
        throw new Error(`DOCX structure revision ${revisionId} mixes incompatible operations`);
    const kind = matches[0].kind;
    const removesStructure = resolution === 'accept'
        ? kind === 'row-delete' || kind === 'cell-delete'
        : kind === 'row-insert' || kind === 'cell-insert';
    if (!removesStructure) {
        for (const { marker } of matches)
            removeNode(context.root, marker);
        return true;
    }
    if (kind === 'row-insert' || kind === 'row-delete') {
        for (const row of new Set(matches.map(({ owner }) => owner))) {
            const table = tableMemberOwner(context.root, row);
            if (!table || !isWord(table, 'tbl'))
                throw new Error('DOCX revised table row has no table parent');
            if (tableRows(table).length <= 1) {
                if (!projection) throw new Error('A DOCX table must retain at least one row');
                removeNode(context.root, table);
            } else deleteWordTableRow(context, table, tableRows(table).indexOf(row));
        }
        return true;
    }
    const firstCell = matches[0].owner;
    const firstRow = tableMemberOwner(context.root, firstCell);
    const table = firstRow && tableMemberOwner(context.root, firstRow);
    if (!firstRow || !isWord(firstRow, 'tr') || !table || !isWord(table, 'tbl')) {
        throw new Error('DOCX revised table cell has no table parent');
    }
    const shape = wordTableRowGrid(firstRow);
    let gridColumnIndex = shape.before;
    for (const cell of shape.cells) {
        if (cell === firstCell)
            break;
        gridColumnIndex += tableCellGridSpan(cell);
    }
    deleteWordTableColumn(context, table, gridColumnIndex);
    return true;
}

function unwrapWordMoveRange(context, parent, start, end, revisionIds) {
    let index = parent.children.indexOf(start) + 1;
    while (index < parent.children.indexOf(end)) {
        const child = parent.children[index];
        if (child?.kind !== 'element') {
            index += 1;
            continue;
        }
        const isMove = wordNamespaces.has(child.name.namespaceUri)
            && (child.name.localName === 'moveFrom' || child.name.localName === 'moveTo');
        const id = isMove ? getOoxmlAttribute(child, child.name.namespaceUri, 'id') : undefined;
        if (isMove && id && revisionIds.has(id)) {
            const replacement = retainedWordMoveChildren(context, child);
            parent.children.splice(index, 1, ...replacement);
            for (const node of replacement) {
                if (node.kind === 'element')
                    unwrapWordMoveRevisions(context, node, revisionIds);
            }
            index += replacement.length;
            continue;
        }
        unwrapWordMoveRevisions(context, child, revisionIds);
        index += 1;
    }
}

function unwrapWordMoveRevisions(context, parent, revisionIds) {
    for (let index = 0; index < parent.children.length; index += 1) {
        const child = parent.children[index];
        if (child.kind !== 'element')
            continue;
        const isMove = wordNamespaces.has(child.name.namespaceUri)
            && (child.name.localName === 'moveFrom' || child.name.localName === 'moveTo');
        const id = isMove ? getOoxmlAttribute(child, child.name.namespaceUri, 'id') : undefined;
        if (isMove && id && revisionIds.has(id)) {
            const replacement = retainedWordMoveChildren(context, child);
            parent.children.splice(index, 1, ...replacement);
            for (const node of replacement) {
                if (node.kind === 'element')
                    unwrapWordMoveRevisions(context, node, revisionIds);
            }
            index += replacement.length - 1;
            continue;
        }
        unwrapWordMoveRevisions(context, child, revisionIds);
    }
}

function retainedWordMoveChildren(context, member) {
    return member.children.map(node => restoreRejectedDeletionText(context, cloneOoxmlNode(node), member.name.localName, true));
}

function resolveWordCrossParagraphMove(context, range, removesRange) {
    removeNode(context.root, range.start);
    removeNode(context.root, range.end);
    for (const { node } of [...range.members].reverse()) {
        const parent = findParent(context.root, node);
        if (!parent) continue;
        if (removesRange && isWord(parent, 'rPr')) {
            const properties = findParent(context.root, parent);
            const paragraph = properties && findParent(context.root, properties);
            if (properties && paragraph && isWord(properties, 'pPr') && isWord(paragraph, 'p')) {
                mergeWordParagraphMark(paragraph, properties, findParent(context.root, paragraph));
            }
        }
        const index = parent.children.indexOf(node);
        parent.children.splice(index, 1, ...(removesRange ? [] : retainedWordMoveChildren(context, node)));
    }
}

function collectWordMoveRanges(context) {
    return collectMoveRanges(context.body);
}

function pairedWordMoveRevision(context, revisionId, projection = false) {
    const ranges = collectWordMoveRanges(context);
    const pairRanges = completeWordMovePairs(ranges).find(group => group.some(range => range.revisionIds.includes(revisionId)));
    if (pairRanges) return { revisionIds: new Set(pairRanges.flatMap(range => range.revisionIds)), ranges: pairRanges };
    if (ranges.some(range => range.revisionIds.includes(revisionId))
        || !projection && ['moveFrom', 'moveTo'].some(kind => findOoxmlElements(context.body, context.wordNamespace, kind)
            .some(item => getOoxmlAttribute(item, context.wordNamespace, 'id') === revisionId))) {
        throw new Error(`DOCX move revision has no conforming source/destination pair: ${revisionId}`);
    }
    return undefined;
}

function wordPropertyRevisionKind(element) {
    if (!wordNamespaces.has(element.name.namespaceUri))
        return undefined;
    if (element.name.localName === 'pPrChange'
        || element.name.localName === 'rPrChange'
        || element.name.localName === 'tblPrChange'
        || element.name.localName === 'tblPrExChange'
        || element.name.localName === 'tblGridChange'
        || element.name.localName === 'trPrChange'
        || element.name.localName === 'tcPrChange'
        || element.name.localName === 'sectPrChange')
        return element.name.localName;
    return undefined;
}

function resolveWordPropertyRevision(parent, index, revision, resolution) {
    if (resolution === 'accept') {
        parent.children.splice(index, 1);
        return;
    }
    if (parent.kind !== 'element')
        throw new Error('DOCX property revision has no property parent');
    const snapshot = childOoxmlElements(revision).find((element) => element.name.namespaceUri === parent.name.namespaceUri
        && element.name.localName === parent.name.localName);
    if (!snapshot)
        throw new Error(`DOCX ${revision.name.localName} snapshot is missing`);
    const otherPropertyRevisions = parent.children.filter((node) => node !== revision
        && node.kind === 'element'
        && wordPropertyRevisionKind(node) !== undefined);
    // These extension children are not owned by the corresponding *Base
    // snapshots. Keep the live references, marks and section boundaries in
    // schema order. Older producers sometimes duplicate them in the snapshot.
    const retained = isWord(parent, 'sectPr') ? ['headerReference', 'footerReference']
        : isWord(parent, 'pPr') ? ['rPr', 'sectPr']
        : isWord(parent, 'trPr') ? ['ins', 'del'] : [];
    const independent = node => node.kind === 'element' && retained.some(name => isWord(node, name));
    const live = parent.children.filter(independent);
    const previous = snapshot.children.filter(node => !independent(node)).map(cloneOoxmlNode);
    parent.attributes = snapshot.attributes.map(({ name, value }) => ({ name, value }));
    parent.children = [
        ...(isWord(parent, 'sectPr') ? [...live, ...previous] : [...previous, ...live]),
        ...otherPropertyRevisions,
    ];
}

function wordTrackChangesEnabled(entries, documentPartPath, parts) {
    const partPath = wordSettingsPartPath(entries, documentPartPath, parts);
    if (!partPath)
        return false;
    const settings = parts?.inspect(partPath) ?? parseOoxmlXml(readArchiveText(entries, partPath), partPath);
    const root = settings.children.find((node) => node.kind === 'element' && node.name.localName === 'settings');
    // Forced recording is independent of the user's ordinary tracking preference.
    const protection = root && directWordChild(root, 'documentProtection');
    if (protection && getOoxmlAttribute(protection, protection.name.namespaceUri, 'edit') === 'trackedChanges'
        && ['true','1','on'].includes(getOoxmlAttribute(protection, protection.name.namespaceUri, 'enforcement')?.toLowerCase())) return true;
    const tracking = root && directWordChild(root, 'trackRevisions');
    if (!tracking)
        return false;
    const value = getOoxmlAttribute(tracking, tracking.name.namespaceUri, 'val')?.toLowerCase();
    return value === undefined || (value !== '0' && value !== 'false' && value !== 'off');
}

function setWordTrackChanges(entries, documentPartPath, context, enabled) {
    const settings = enabled
        ? ensureWordSettingsPart(entries, documentPartPath, context)
        : openWordSettingsPart(entries, documentPartPath, context);
    if (!settings) return;
    const { root } = settings;
    const tracking = directWordChild(root, 'trackRevisions');
    if (tracking) removeNode(root, tracking);
    if (enabled) insertWordSetting(root, wordElement(wordSettingsContext(context, root), 'trackRevisions'));
    writeWordSettingsPart(entries, context, settings);
}

function setWordDocumentProtection(entries, documentPartPath, context, protection) {
    if (protection === null) {
        const settings = openWordSettingsPart(entries, documentPartPath, context);
        if (!settings)
            return;
        const existing = childOoxmlElements(settings.root).find((element) => (
            wordNamespaces.has(element.name.namespaceUri)
            && element.name.localName === 'documentProtection'
        ));
        if (!existing)
            return;
        removeNode(settings.root, existing);
        writeWordSettingsPart(entries, context, settings);
        return;
    }
    if (!protection || typeof protection !== 'object' || Array.isArray(protection))
        throw new TypeError('DOCX document protection must be an object or null');
    const editModes = new Set(['comments', 'forms', 'none', 'readOnly', 'trackedChanges']);
    if (!editModes.has(protection.edit))
        throw new TypeError(`DOCX document protection edit mode is invalid: ${protection.edit}`);
    if (typeof protection.enforcement !== 'boolean' || typeof protection.formatting !== 'boolean')
        throw new TypeError('DOCX document protection enforcement and formatting must be booleans');
    const settings = ensureWordSettingsPart(entries, documentPartPath, context);
    const current = wordSettingsContext(context, settings.root);
    let target = childOoxmlElements(settings.root).find((element) => (
        wordNamespaces.has(element.name.namespaceUri)
        && element.name.localName === 'documentProtection'
    ));
    if (!target) {
        target = wordElement(current, 'documentProtection');
        insertWordSetting(settings.root, target);
    }
    const strict = current.wordNamespace === OOXML_NAMESPACE.strictWordprocessingml;
    const lexical = value => strict ? String(value) : value ? '1' : '0';
    setOoxmlAttribute(target, wordAttribute(current, 'edit', '').name, protection.edit);
    setOoxmlAttribute(target, wordAttribute(current, 'enforcement', '').name, lexical(protection.enforcement));
    setOoxmlAttribute(target, wordAttribute(current, 'formatting', '').name, lexical(protection.formatting));
    writeWordSettingsPart(entries, context, settings);
}

function wordSettingsContext(context, root) {
    const prefix = root.name.prefix || existingNamespacePrefix(root, context.wordNamespace) || stableNamespacePrefix(context.wordNamespace);
    ensureNamespace(root, prefix, context.wordNamespace);
    return { ...context, wordPrefix: prefix };
}

function writeWordSettingsPart(entries, context, { partPath, document }) {
    if (context.partChanges) context.partChanges.write(partPath, document);
    else writeArchiveText(entries, partPath, serializeOoxmlXml(document));
}

function wordSettingsPartPath(entries, documentPartPath, parts) {
    // Match the same owner as the parser, not a similarly named opaque part.
    return findRelatedWordPart(entries, documentPartPath, {
        test: type => type === OOXML_NAMESPACE.relationshipAttributes + '/settings'
            || type === OOXML_NAMESPACE.strictRelationshipAttributes + '/settings',
    }, parts);
}

function openWordSettingsPart(entries, documentPartPath, context) {
    const partPath = wordSettingsPartPath(entries, documentPartPath, context.partChanges);
    if (!partPath)
        return undefined;
    const document = context.partChanges?.read(partPath) ?? parseOoxmlXml(readArchiveText(entries, partPath), partPath);
    const root = document.children.find((node) => (node.kind === 'element'
        && node.name.namespaceUri === context.wordNamespace
        && node.name.localName === 'settings'));
    if (!root)
        throw new Error(`DOCX settings root is missing: ${partPath}`);
    return { partPath, document, root };
}

function ensureWordSettingsPart(entries, documentPartPath, context) {
    const existing = openWordSettingsPart(entries, documentPartPath, context);
    const partPath = existing?.partPath
        ?? uniquePartPath(context.partChanges ?? entries, path.posix.dirname(documentPartPath), 'settings.xml');
    const document = existing?.document ?? newWordPart(context.wordNamespace, 'settings', context.wordPrefix);
    const root = existing?.root ?? document.children.find((node) => (node.kind === 'element'
        && node.name.namespaceUri === context.wordNamespace
        && node.name.localName === 'settings'));
    if (!root)
        throw new Error(`DOCX settings root could not be created: ${partPath}`);
    // The existing binding may use a package-absolute target, a different
    // relative spelling, or an explicit TargetMode. Keep its ID and spelling.
    if (!existing) ensurePartRelationship(entries, documentPartPath, context.wordNamespace === OOXML_NAMESPACE.strictWordprocessingml
        ? 'http://purl.oclc.org/ooxml/officeDocument/relationships/settings'
        : 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings', path.posix.relative(path.posix.dirname(documentPartPath), partPath), undefined, context.partChanges);
    ensureContentTypeOverride(entries, `/${partPath}`, 'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml', context.partChanges);
    return { partPath, document, root };
}

function wordRevisionContainerKind(element) {
    if (!wordNamespaces.has(element.name.namespaceUri))
        return undefined;
    if (element.name.localName === 'ins'
        || element.name.localName === 'del'
        || element.name.localName === 'moveFrom'
        || element.name.localName === 'moveTo')
        return element.name.localName;
    return undefined;
}

function restoreRejectedDeletionText(context, node, revisionKind, preserveNested = false) {
    if (node.kind !== 'element')
        return node;
    if (preserveNested && wordRevisionContainerKind(node)) return node;
    const restoresDeletedContent = revisionKind === 'del' || revisionKind === 'moveFrom';
    const restoredLocalName = restoresDeletedContent && isWord(node, 'delText')
        ? 't'
        : restoresDeletedContent && isWord(node, 'delInstrText')
            ? 'instrText'
            : node.name.localName;
    return {
        ...node,
        name: restoredLocalName === node.name.localName
            ? node.name
            : ooxmlName(node.name.prefix || context.wordPrefix, restoredLocalName, context.wordNamespace),
        children: node.children.map((child) => restoreRejectedDeletionText(context, child, revisionKind, preserveNested)),
    };
}

function parseWordAst(xml, partPath, entries) {
    const document = typeof xml === 'string' ? parseOoxmlXml(xml, partPath) : xml;
    const root = document.children.find((node) => node.kind === 'element' && wordNamespaces.has(node.name.namespaceUri) && node.name.localName === 'document');
    if (!root)
        throw new Error(`DOCX document root is missing: ${partPath}`);
    const body = childOoxmlElements(root).find((element) => isWord(element, 'body'));
    if (!body)
        throw new Error(`DOCX body element is missing: ${partPath}`);
    return {
        entries,
        partPath,
        document,
        root,
        body,
        wordNamespace: root.name.namespaceUri,
        wordPrefix: root.name.prefix || 'w',
    };
}

function wordParagraphs(context) {
    return findOoxmlElements(context.document, context.wordNamespace, 'p');
}

export function activeWordElements(context) {
    const elements = new Set();
    const locked = [];
    processMarkupCompatibility(context.document, new Set([...SUPPORTED_DOCX_NAMESPACES,...modelNamespaces]), {
        onElement: source => {
            const {namespaceUri, localName} = source.name;
            if (namespaceUri === context.wordNamespace) elements.add(source);
            if (localName === 'lockedCanvas' && (namespaceUri === OOXML_NAMESPACE.lockedCanvas
                || namespaceUri === OOXML_NAMESPACE.strictLockedCanvas)) locked.push(source);
        },
    });
    // Word-looking payloads in a locked canvas are not editable story nodes.
    // A body edit must not stamp paragraph or table IDs inside this drawing.
    for (const canvas of locked) visit(canvas, child => elements.delete(child));
    return elements;
}

function requireParagraph(context, id) {
    const paragraphs = wordParagraphs(context);
    const normalized = id.toLowerCase();
    const candidates = paragraphs.filter((element, index) => paragraphId(element, index).toLowerCase() === normalized);
    const active = candidates.length > 1 && activeWordElements(context);
    const visible = active ? candidates.filter(element=>active.has(element)) : candidates;
    if (visible.length > 1) throw Object.assign(new Error('Ambiguous DOCX paragraph ID'),{code:'docx-ambiguous-reference'});
    const paragraph = visible[0];
    if (!paragraph)
        throw new Error(`DOCX paragraph was not found: ${id}`);
    return paragraph;
}

function requireTable(context, id) {
    const normalized = id.toLowerCase();
    const candidates = findOoxmlElements(context.document, context.wordNamespace, 'tbl').filter(element => {
        const nativeId = getOoxmlAttribute(element, OOXML_NAMESPACE.mokrewWordIdentifiers, 'id');
        return nativeId !== undefined && `word:table:${nativeId}`.toLowerCase() === normalized;
    });
    const active = candidates.length > 1 && activeWordElements(context);
    const table = active ? candidates.find(element => active.has(element)) : candidates[0];
    if (!table)
        throw new Error(`DOCX table was not found: ${id}`);
    return table;
}

function structuralWordNodeId(kind, element) {
    const id = getOoxmlAttribute(element, OOXML_NAMESPACE.mokrewWordIdentifiers, 'id');
    if (!id)
        throw new Error(`DOCX ${kind} is missing its persistent identity`);
    return `word:${kind}:${id}`;
}

function tableMemberOwner(root, node) {
    let owner = findParent(root, node);
    while (owner && ['customXml', 'sdt', 'sdtContent'].some(kind => isWord(owner, kind))) {
        owner = findParent(root, owner);
    }
    return owner;
}

function tableRows(table) {
    return wordTableMembers(table, 'tr');
}

function requireTableRowIndex(table, rowId) {
    const normalized = rowId.toLowerCase();
    const index = tableRows(table).findIndex((row) => structuralWordNodeId('row', row).toLowerCase() === normalized);
    if (index < 0)
        throw new Error(`DOCX table row was not found: ${rowId}`);
    return index;
}

function requireTableCellPosition(table, cellId) {
    const normalized = cellId.toLowerCase();
    const grid = directWordChild(table, 'tblGrid');
    const columns = grid && childOoxmlElements(grid).filter(element => isWord(element, 'gridCol')).length;
    for (const [rowIndex, row] of tableRows(table).entries()) {
        const { before, cells } = wordTableRowGrid(row, columns || undefined);
        let gridColumnIndex = before;
        for (const [cellIndex, cell] of cells.entries()) {
            if (structuralWordNodeId('cell', cell).toLowerCase() === normalized) {
                return { rowIndex, cellIndex, gridColumnIndex, cell };
            }
            gridColumnIndex += tableCellGridSpan(cell);
        }
    }
    throw new Error(`DOCX table cell was not found: ${cellId}`);
}

function replaceWordText(context, command) {
    if (!command.search || command.search.length > 100_000) {
        throw new TypeError('DOCX search text must contain between 1 and 100,000 characters');
    }
    if (command.search.includes('\uFFFC')) {
        throw new Error('DOCX protected dynamic blocks cannot be replaced as ordinary text');
    }
    if (command.replacement.length > 5_000_000) {
        throw new TypeError('DOCX replacement text is too large');
    }
    let replacementCount = 0;
    const active = activeWordElements(context);
    for (const paragraph of wordParagraphs(context)) {
        if (!active.has(paragraph)) continue;
        const oldNodes = paragraph.children.filter((node) => (isEditableTextContainer(node)
            || isWordNoteReferenceContainer(context, node)
            || isWordDynamicBlockContainer(node)
            || isWordLastRenderedPageBreakContainer(node)));
        const source = oldNodes.map(wordVisibleTextValue).join('');
        const matches = literalTextMatches(source, command.search, {
            matchCase: command.matchCase ?? false,
            wholeWord: command.wholeWord ?? false,
            all: command.all ?? false,
        });
        if (matches.length === 0)
            continue;
        let replacementNodes = oldNodes;
        for (const start of [...matches].reverse()) {
            const prefix = splitWordChildrenAtOffset(context, replacementNodes, start);
            const matched = splitWordChildrenAtOffset(context, prefix.after, command.search.length);
            const template = revisionRuns(matched.before)[0];
            const inserted = command.replacement
                ? [createReplacementRun(context, command.replacement, template)]
                : [];
            replacementNodes = [...prefix.before, ...inserted, ...matched.after];
            replacementCount += 1;
        }
        replaceEditableParagraphNodes(context, paragraph, replacementNodes, {
            replaceNoteReferences: true,
            replaceDynamicBlocks: true,
            replaceLastRenderedPageBreaks: true,
        });
        if (!command.all)
            break;
    }
    if (replacementCount === 0)
        throw new Error(`DOCX search text was not found: ${command.search}`);
}

function setWordLastRenderedPageBreaks(context, requested) {
    if (requested.length > 100_000) {
        throw new TypeError('DOCX pagination metadata cannot exceed 100,000 page breaks');
    }
    const seen = new Set();
    const targets = requested.map(({ paragraphId: requestedId, offset: requestedOffset }) => {
        const paragraph = requireParagraph(context, requestedId);
        const offset = validatedTextOffset(requestedOffset, wordVisibleTextLength(paragraph), 'offset');
        const key = `${requestedId.toLowerCase()}:${offset}`;
        if (seen.has(key))
            throw new TypeError('DOCX pagination metadata contains a duplicate page break');
        seen.add(key);
        return { paragraph, offset };
    });
    for (const [index, paragraph] of wordParagraphs(context).entries()) {
        paragraph.children = paragraph.children.flatMap((node) => {
            const stripped = stripWordLastRenderedPageBreaks(node);
            return stripped ? [stripped] : [];
        });
    }
    const byParagraph = new Map();
    for (const { paragraph, offset } of targets) {
        const offsets = byParagraph.get(paragraph) ?? [];
        offsets.push(offset);
        byParagraph.set(paragraph, offsets);
    }
    for (const [paragraph, offsets] of byParagraph) {
        for (const offset of offsets.sort((left, right) => right - left)) {
            const split = splitWordChildrenAtOffset(context, paragraph.children, offset);
            paragraph.children = [
                ...split.before,
                createEditableRunNode(context, { text: '', lastRenderedPageBreak: true }),
                ...split.after,
            ];
        }
    }
}

function stripWordLastRenderedPageBreaks(node) {
    if (node.kind !== 'element')
        return node;
    if (isWord(node, 'lastRenderedPageBreak'))
        return undefined;
    node.children = node.children.flatMap((child) => {
        const stripped = stripWordLastRenderedPageBreaks(child);
        return stripped ? [stripped] : [];
    });
    if (isWord(node, 'r')) {
        const hasContent = node.children.some((child) => child.kind !== 'element' || !isWord(child, 'rPr'));
        if (!hasContent)
            return undefined;
    }
    if ((isWord(node, 'hyperlink') || isWord(node, 'ins') || isWord(node, 'del')
        || isWord(node, 'moveFrom') || isWord(node, 'moveTo'))
        && node.children.length === 0)
        return undefined;
    return node;
}

function literalTextMatches(source, search, options) {
    const output = [];
    for (let index = 0; index <= source.length - search.length;) {
        const candidate = source.slice(index, index + search.length);
        const matches = options.matchCase
            ? candidate === search
            : candidate.toLocaleLowerCase() === search.toLocaleLowerCase();
        if (matches && (!options.wholeWord || wholeWordMatch(source, index, index + search.length))) {
            output.push(index);
            if (!options.all)
                break;
            index += search.length;
        }
        else {
            index += 1;
        }
    }
    return output;
}

function wholeWordMatch(source, start, end) {
    return !isWordCharacter([...source.slice(0, start)].at(-1) ?? '')
        && !isWordCharacter([...source.slice(end)][0] ?? '');
}

function isWordCharacter(value) {
    return /[\p{L}\p{M}\p{N}_]/u.test(value);
}

function createReplacementRun(context, text, template) {
    const run = createRun(context, { text });
    const properties = template && childOoxmlElements(template).find((element) => isWord(element, 'rPr'));
    if (!properties)
        return run;
    run.children = [
        cloneOoxmlNode(properties),
        ...run.children.filter((node) => !(node.kind === 'element' && isWord(node, 'rPr'))),
    ];
    return run;
}

function paragraphId(element, index) {
    const nativeId = storedWordParagraphId(element);
    return `word:para:${nativeId ?? syntheticWordParagraphId(index)}`;
}

function ensureStableParagraphIdentifiers(context) {
    const active = activeWordElements(context);
    ensureIgnorableNamespace(context.root, 'w14', OOXML_NAMESPACE.word2010);
    const seen = new Set();
    const native = ooxmlName('w14', 'paraId', OOXML_NAMESPACE.word2010);
    const version = ooxmlName('w14', 'textId', OOXML_NAMESPACE.word2010);
    const privateId = ooxmlName('eink', 'id', OOXML_NAMESPACE.mokrewWordIdentifiers);
    ensureIgnorableNamespace(context.root, privateId.prefix, privateId.namespaceUri);
    for (const [index, paragraph] of wordParagraphs(context).entries()) {
        if (!active.has(paragraph)) continue;
        const current = storedWordParagraphId(paragraph)?.toUpperCase();
        if (current && /^[0-9A-F]{8}$/u.test(current) && !seen.has(current)) {
            const authored = getOoxmlAttribute(paragraph, native.namespaceUri, native.localName);
            const stamp = getOoxmlAttribute(paragraph, version.namespaceUri, version.localName);
            if (authored && !nativeWordIdentifier(authored)) {
                setOoxmlAttribute(paragraph, native, undefined);
                setOoxmlAttribute(paragraph, privateId, authored);
            }
            if (stamp !== undefined && (!nativeWordIdentifier(authored) || !nativeWordIdentifier(stamp)))
                setOoxmlAttribute(paragraph, version, undefined);
            seen.add(current);
            continue;
        }
        let id = syntheticWordParagraphId(index);
        if (seen.has(id)) id = nextDocumentIdentifierBytes(4).toString('hex').toUpperCase();
        seen.add(id);
        setOoxmlAttribute(paragraph, native, nativeWordIdentifier(id) ? id : undefined);
        setOoxmlAttribute(paragraph, privateId, nativeWordIdentifier(id) ? undefined : id);
        setOoxmlAttribute(paragraph, version, undefined);
    }
    // Rows share the part's paragraph ID domain. Give priority to existing
    // paragraph references and leave unselected MC branches untouched.
    for (const row of findOoxmlElements(context.document, context.wordNamespace, 'tr')) {
        if (!active.has(row)) continue;
        const current = getOoxmlAttribute(row, OOXML_NAMESPACE.word2010, 'paraId')?.toUpperCase();
        const text = getOoxmlAttribute(row, OOXML_NAMESPACE.word2010, 'textId');
        if (current === undefined && text === undefined) continue;
        if (!nativeWordIdentifier(current) || seen.has(current)) {
            const id = nextDocumentIdentifierBytes(4).toString('hex').toUpperCase();
            setOoxmlAttribute(row, native, id);
            seen.add(id);
        } else seen.add(current);
        if (text !== undefined && !nativeWordIdentifier(text)) setOoxmlAttribute(row, version, undefined);
    }
    return active;
}

function ensureStableContextStructuralIdentifiers(context, active = activeWordElements(context)) {
    ensureIgnorableNamespace(context.root, 'eink', OOXML_NAMESPACE.mokrewWordIdentifiers);
    const seen = new Set();
    for (const [localName, kind] of [['tbl', 'table'], ['tr', 'row'], ['tc', 'cell']]) {
        for (const [index, element] of findOoxmlElements(context.document, context.wordNamespace, localName).entries()) {
            if (!active.has(element)) continue;
            const current = getOoxmlAttribute(element, OOXML_NAMESPACE.mokrewWordIdentifiers, 'id');
            const key = current ? `${kind}:${current.toLowerCase()}` : '';
            if (current && !seen.has(key)) {
                seen.add(key);
                continue;
            }
            let id = syntheticWordStructuralId(context.partPath, kind, index);
            if (seen.has(`${kind}:${id}`)) id = nextDocumentIdentifierBytes(16).toString('hex');
            seen.add(`${kind}:${id}`);
            setOoxmlAttribute(element, ooxmlName('eink', 'id', OOXML_NAMESPACE.mokrewWordIdentifiers), id);
        }
    }
}

function replaceEditableParagraphContent(context, paragraph, runs, options = {}) {
    if (runs.length > 10_000)
        throw new TypeError('DOCX paragraph run count exceeds 10,000');
    if (!options.noteReferencesValidated)
        assertWordNoteReferencesPreserved(context, [paragraph], runs);
    if (!options.dynamicBlocksValidated)
        assertWordDynamicBlocksPreserved([paragraph], runs);
    if (!options.lastRenderedPageBreaksValidated) {
        assertWordLastRenderedPageBreaksPreserved([paragraph], runs);
    }
    replaceEditableParagraphNodes(context, paragraph, runs.map((run) => createEditableRunNode(context, run)), {
        replaceNoteReferences: true,
        replaceDynamicBlocks: true,
        replaceLastRenderedPageBreaks: true,
    });
}

// Range boundaries and standalone comment references are not text runs.
// Keep them between their original neighbors during a tracked rewrite.
function trackedAnchor(node) {
    if (node.kind !== 'element') return false;
    if (['commentRangeStart','commentRangeEnd','bookmarkStart','bookmarkEnd','proofErr'].some(name=>isWord(node,name))) return true;
    return isWord(node,'r') && !!directWordChild(node,'commentReference')
        && childOoxmlElements(node).every(child=>isWord(child,'rPr') || isWord(child,'commentReference'));
}

function trackedAnchors(paragraph, oldNodes) {
    const markers = [];
    if (!paragraph.children.some(trackedAnchor)) return markers;
    const content = new Set(oldNodes);
    let offset = 0;
    for (const node of paragraph.children) {
        if (content.has(node)) offset += wordVisibleTextValue(node).length;
        else if (trackedAnchor(node)) markers.push({offset,node});
    }
    return markers;
}

// Split the source before wrapping deleted text. Splitting a finished
// w:del or w:ins would duplicate its revision ID and swallow inner anchors.
function anchoredSegments(context, nodes, markers, start, wrap = segment => segment) {
    const result = [];
    for (const {offset,node} of markers) {
        const split = splitWordChildrenAtOffset(context, nodes, offset - start);
        result.push(...wrap(split.before),node);
        nodes = split.after;
        start = offset;
    }
    return [...result,...wrap(nodes)];
}

// Preserve earlier authors' native revision wrappers when typing beside them.
// Only the unmarked interval may be changed. In particular, never split a
// prior change into two elements with the same revision ID.
function editBesideTrackedText(context, paragraph, runs, metadata) {
    const properties = directWordChild(paragraph, 'pPr');
    const nodes = childOoxmlElements(paragraph).filter(node => node !== properties);
    const marked = node => isWord(node,'ins') || isWord(node,'del');
    const simple = node => isWord(node,'r') && childOoxmlElements(node).every(child =>
        ['rPr','t','delText','tab','br','cr','noBreakHyphen','softHyphen'].some(name => isWord(child,name)));
    if (!nodes.some(marked) || !nodes.every(node => trackedAnchor(node) || simple(node) || marked(node) && childOoxmlElements(node).every(simple))
        || findOoxmlElements(paragraph, context.wordNamespace, 'rPrChange').length
        || findOoxmlElements(paragraph, context.wordNamespace, 'pPrChange').length) return false;
    const source = nodes.map(wordVisibleTextValue).join('');
    const target = runs.map(run => run.text).join('');
    if (source === target) return false;
    const {prefix,suffix} = commonTextAffixes(source,target);
    const end = source.length-suffix;
    let cursor = 0;
    for (const node of nodes) {
        const limit = cursor+wordVisibleTextValue(node).length;
        if (marked(node) && prefix < limit && end > cursor) return false;
        cursor = limit;
    }
    const {before,after} = splitWordChildrenAtOffset(context,nodes,prefix);
    const tail = splitWordChildrenAtOffset(context,after,end-prefix);
    if (tail.before.some(marked) || tail.before.some(trackedAnchor)) return false;
    const {author,date} = validatedRevisionMetadata(metadata);
    const used = usedWordRevisionIds(context);
    const output = [...(properties ? [properties] : []), ...before];
    const record = (kind,content) => {
        if (!content.length) return;
        const id = nextNumericId(used,0);
        used.add(id);
        output.push(wordRevisionElement(context,kind,id,author,date,content));
    };
    const inserted = sliceWordTextRunEdits(runs,prefix,target.length-suffix).map(run=>createEditableRunNode(context,run));
    const prior = before.at(-1);
    if (prefix === end && inserted.length && metadata.adjacentInsertionId && prior && isWord(prior, 'ins')
        && getOoxmlAttribute(prior, context.wordNamespace, 'id') === metadata.adjacentInsertionId
        && getOoxmlAttribute(prior, context.wordNamespace, 'author') === author) {
        // Keep author, timestamp and revision identity, but retain separate
        // run properties and one independent history entry per operation.
        prior.children.push(...inserted);
        return true;
    }
    record('del',revisionRuns(tail.before).map(run=>deletedWordRun(context,run)));
    record('ins',inserted);
    paragraph.children = [...output,...tail.after];
    return true;
}

function replaceTrackedParagraphContent(context, paragraph, runs, metadata, options = {}) {
    if (runs.length > 10_000)
        throw new TypeError('DOCX paragraph run count exceeds 10,000');
    if (!options.noteReferencesValidated)
        assertWordNoteReferencesPreserved(context, [paragraph], runs);
    if (!options.dynamicBlocksValidated)
        assertWordDynamicBlocksPreserved([paragraph], runs);
    if (!options.lastRenderedPageBreaksValidated) {
        assertWordLastRenderedPageBreaksPreserved([paragraph], runs);
    }
    const protectedRuns = runs.filter((run) => (run.noteReference || run.storyReferenceMark || run.noteSeparatorMark || run.lastRenderedPageBreak));
    const textRuns = runs.filter((run) => (!run.noteReference && !run.storyReferenceMark && !run.noteSeparatorMark && !run.lastRenderedPageBreak));
    const oldNodes = paragraph.children.filter((node) => (isEditableTextContainer(node) || isWordDynamicBlockContainer(node)));
    if (!protectedRuns.length && childOoxmlElements(paragraph).some(node=>isWord(node,'ins') || isWord(node,'del'))) {
        if (editBesideTrackedText(context,paragraph,textRuns,metadata)) return;
        throw new Error('DOCX paragraph contains unresolved revisions; accept or reject them before editing tracked text');
    }
    const oldText = oldNodes.map(wordVisibleTextValue).join('');
    const newText = textRuns.map(({ text }) => text).join('');
    if (oldText === newText) {
        replaceTrackedRunFormatting(context, paragraph, oldNodes, textRuns, metadata);
        repositionWordProtectedZeroWidthRuns(context, paragraph, runs, protectedRuns);
        return;
    }
    if (findOoxmlElements(paragraph, context.wordNamespace, 'ins').length > 0
        || findOoxmlElements(paragraph, context.wordNamespace, 'del').length > 0
        || findOoxmlElements(paragraph, context.wordNamespace, 'moveFrom').length > 0
        || findOoxmlElements(paragraph, context.wordNamespace, 'moveTo').length > 0) {
        throw new Error('DOCX paragraph contains unresolved revisions; accept or reject them before editing tracked text');
    }
    const { author, date } = validatedRevisionMetadata(metadata);
    const { prefix, suffix } = commonTextAffixes(oldText, newText);
    const oldMiddleLength = oldText.length - prefix - suffix;
    const newMiddleLength = newText.length - prefix - suffix;
    const oldAfterPrefix = splitWordChildrenAtOffset(context, oldNodes, prefix).after;
    const oldMiddle = splitWordChildrenAtOffset(context, oldAfterPrefix, oldMiddleLength).before;
    const prefixRuns = sliceWordTextRunEdits(textRuns, 0, prefix);
    const insertedRuns = sliceWordTextRunEdits(textRuns, prefix, prefix + newMiddleLength);
    const suffixRuns = sliceWordTextRunEdits(textRuns, newText.length - suffix, newText.length);
    const revisionIds = usedWordRevisionIds(context);
    const nextRevisionId = () => {
        const id = nextNumericId(revisionIds, 0);
        revisionIds.add(id);
        return id;
    };
    const markers = trackedAnchors(paragraph, oldNodes);
    const boundary = prefix + oldMiddleLength;
    const replacement = anchoredSegments(context, prefixRuns.map(run => createEditableRunNode(context,run)),
        markers.filter(m => m.offset <= prefix), 0);
    replacement.push(...anchoredSegments(context, oldMiddle,
        markers.filter(m => prefix < m.offset && m.offset < boundary), prefix, segment => {
            const deleted = revisionRuns(segment).map(run => deletedWordRun(context,run));
            return deleted.length ? [wordRevisionElement(context,'del',nextRevisionId(),author,date,deleted)] : [];
        }));
    if (insertedRuns.length > 0) {
        replacement.push(wordRevisionElement(context, 'ins', nextRevisionId(), author, date, insertedRuns.map((run) => createEditableRunNode(context, run))));
    }
    replacement.push(...anchoredSegments(context, suffixRuns.map(run => createEditableRunNode(context,run)),
        markers.filter(m => m.offset > prefix && m.offset >= boundary), boundary));
    replaceEditableParagraphNodes(context, paragraph, replacement, { replaceDynamicBlocks: true, replaceAnchors: markers.length > 0 });
    repositionWordProtectedZeroWidthRuns(context, paragraph, runs, protectedRuns);
}

function replaceTrackedRunFormatting(context, paragraph, oldNodes, edits, metadata) {
    if (findOoxmlElements(paragraph, context.wordNamespace, 'rPrChange').length > 0) {
        throw new Error('DOCX paragraph contains an unresolved run format revision');
    }
    const oldRuns = revisionRuns(oldNodes).filter((run) => wordVisibleTextValue(run).length > 0);
    const totalLength = edits.reduce((total, edit) => total + edit.text.length, 0);
    const boundaries = new Set([0, totalLength]);
    let cursor = 0;
    for (const run of oldRuns) {
        cursor += wordVisibleTextValue(run).length;
        boundaries.add(cursor);
    }
    cursor = 0;
    for (const edit of edits) {
        cursor += edit.text.length;
        boundaries.add(cursor);
    }
    const ordered = [...boundaries].filter((value) => value >= 0 && value <= totalLength).sort((a, b) => a - b);
    const oldRunEnds = [];
    cursor = 0;
    for (const run of oldRuns) {
        cursor += wordVisibleTextValue(run).length;
        oldRunEnds.push(cursor);
    }
    const revisionIds = usedWordRevisionIds(context);
    let validatedMetadata;
    const replacement = [];
    for (let index = 0; index < ordered.length - 1; index += 1) {
        const start = ordered[index] ?? 0;
        const end = ordered[index + 1] ?? start;
        if (start >= end)
            continue;
        const segment = sliceWordTextRunEdits(edits, start, end)[0];
        const oldRunIndex = oldRunEnds.findIndex((runEnd) => runEnd > start);
        const oldRun = oldRuns[oldRunIndex];
        if (!segment || !oldRun)
            throw new Error('DOCX run formatting boundaries are inconsistent');
        const nextNode = createEditableRunNode(context, segment);
        const nextRun = isWord(nextNode, 'r')
            ? nextNode
            : childOoxmlElements(nextNode).find((node) => isWord(node, 'r'));
        if (!nextRun)
            throw new Error('DOCX editable run node does not contain a run');
        const oldProperties = childOoxmlElements(oldRun).find((node) => isWord(node, 'rPr'));
        const nextProperties = childOoxmlElements(nextRun).find((node) => isWord(node, 'rPr'));
        if (wordPropertyState(oldProperties) !== wordPropertyState(nextProperties)) {
            validatedMetadata ??= validatedRevisionMetadata(metadata);
            const properties = nextProperties ?? ensureWordChild(context, nextRun, 'rPr', 0);
            const snapshot = oldProperties
                ? cloneWordElement(oldProperties, oldProperties.children.map(cloneOoxmlNode))
                : wordElement(context, 'rPr');
            const id = nextNumericId(revisionIds, 0);
            revisionIds.add(id);
            properties.children.push(wordElement(context, 'rPrChange', [
                wordAttribute(context, 'id', id),
                wordAttribute(context, 'author', validatedMetadata.author),
                wordAttribute(context, 'date', validatedMetadata.date),
            ], [snapshot]));
        }
        replacement.push(nextNode);
    }
    const markers = trackedAnchors(paragraph, oldNodes);
    replaceEditableParagraphNodes(context, paragraph, anchoredSegments(context,replacement,markers,0),
        { replaceDynamicBlocks: true, replaceAnchors: markers.length > 0 });
}

function replaceEditableParagraphNodes(context, paragraph, replacement, options = {}) {
    const next = [];
    let inserted = false;
    for (const child of paragraph.children) {
        if (child.kind === 'element' && isWord(child, 'pPr')) {
            next.push(child);
            continue;
        }
        if (isEditableTextContainer(child)
            || (options.replaceAnchors && trackedAnchor(child))
            || (options.replaceNoteReferences && isWordNoteReferenceContainer(context, child))
            || (options.replaceDynamicBlocks && isWordDynamicBlockContainer(child))
            || (options.replaceLastRenderedPageBreaks
                && isWordLastRenderedPageBreakContainer(child))) {
            if (!inserted) {
                next.push(...replacement);
                inserted = true;
            }
            continue;
        }
        next.push(child);
    }
    if (!inserted) {
        const propertiesIndex = next.findIndex((child) => child.kind === 'element' && isWord(child, 'pPr'));
        next.splice(propertiesIndex >= 0 ? propertiesIndex + 1 : 0, 0, ...replacement);
    }
    paragraph.children = next;
}

function assertWordNoteReferencesPreserved(context, paragraphs, runs) {
    const existing = paragraphs.flatMap((paragraph) => wordNoteReferenceKeysFromNode(context, paragraph)).sort();
    const requested = runs.flatMap((run) => wordNoteReferenceKeysFromEdit(context, run)).sort();
    if (existing.length !== requested.length
        || existing.some((key, index) => key !== requested[index])) {
        throw new Error('DOCX paragraph edits must preserve every protected note reference exactly once');
    }
}

function assertWordDynamicBlocksPreserved(paragraphs, runs) {
    const existing = paragraphs.flatMap(wordDynamicBlockKeysFromNode).sort();
    const requested = runs.flatMap(wordDynamicBlockKeysFromEdit).sort();
    if (existing.length !== requested.length
        || existing.some((key, index) => key !== requested[index])) {
        throw new Error('DOCX paragraph edits must preserve every protected dynamic block exactly once');
    }
}

function assertWordLastRenderedPageBreaksPreserved(paragraphs, runs) {
    const existing = paragraphs.reduce((total, paragraph) => total + wordLastRenderedPageBreakCount(paragraph), 0);
    const requested = runs.reduce((total, run) => total + wordLastRenderedPageBreakCountFromEdit(run), 0);
    if (existing !== requested) {
        throw new Error('DOCX paragraph edits must preserve every last-rendered page break exactly once');
    }
}

function wordLastRenderedPageBreakCountFromEdit(run) {
    return (run.lastRenderedPageBreak ? 1 : 0)
        + (run.ruby?.annotationRuns.reduce((total, nested) => total + wordLastRenderedPageBreakCountFromEdit(nested), 0) ?? 0)
        + (run.ruby?.baseRuns.reduce((total, nested) => total + wordLastRenderedPageBreakCountFromEdit(nested), 0) ?? 0);
}

function wordLastRenderedPageBreakCount(node) {
    if (node.kind === 'element' && isWord(node, 'lastRenderedPageBreak'))
        return 1;
    if (node.kind !== 'element' && node.kind !== 'document')
        return 0;
    return node.children.reduce((total, child) => total + wordLastRenderedPageBreakCount(child), 0);
}

function isWordLastRenderedPageBreakContainer(node) {
    return node.kind === 'element'
        && wordNamespaces.has(node.name.namespaceUri)
        && (node.name.localName === 'r' || node.name.localName === 'hyperlink')
        && wordLastRenderedPageBreakCount(node) > 0;
}

function wordDynamicBlockKeysFromEdit(run) {
    return [
        ...(run.dynamicBlock ? [run.dynamicBlock.kind] : []),
        ...(run.ruby?.annotationRuns.flatMap(wordDynamicBlockKeysFromEdit) ?? []),
        ...(run.ruby?.baseRuns.flatMap(wordDynamicBlockKeysFromEdit) ?? []),
    ];
}

function wordDynamicBlockKeysFromNode(node) {
    if (node.kind === 'element' && wordNamespaces.has(node.name.namespaceUri)) {
        const kind = wordDynamicBlockKindFromElementName(node.name.localName);
        if (kind)
            return [kind];
    }
    if (node.kind !== 'element' && node.kind !== 'document')
        return [];
    return node.children.flatMap(wordDynamicBlockKeysFromNode);
}

function isWordDynamicBlockContainer(node) {
    return node.kind === 'element'
        && wordNamespaces.has(node.name.namespaceUri)
        && (node.name.localName === 'r' || node.name.localName === 'hyperlink')
        && wordDynamicBlockKeysFromNode(node).length > 0;
}

function wordDynamicBlockKindFromElementName(name) {
    const kinds = {
        dayShort: 'day-short',
        dayLong: 'day-long',
        monthShort: 'month-short',
        monthLong: 'month-long',
        yearShort: 'year-short',
        yearLong: 'year-long',
        pgNum: 'page-number',
    };
    return kinds[name];
}

function wordNoteReferenceKeysFromEdit(context, run) {
    return [
        ...(run.noteReference ? [validatedWordNoteReferenceKey(context, run)] : []),
        ...(run.ruby?.annotationRuns.flatMap((nested) => wordNoteReferenceKeysFromEdit(context, nested)) ?? []),
        ...(run.ruby?.baseRuns.flatMap((nested) => wordNoteReferenceKeysFromEdit(context, nested)) ?? []),
    ];
}

function validatedWordNoteReferenceKey(context, run) {
    const reference = run.noteReference;
    if (!reference)
        throw new TypeError('DOCX note reference is missing');
    if (run.text !== '')
        throw new TypeError('DOCX note reference run text must be empty');
    if (run.href)
        throw new TypeError('DOCX note reference run cannot also be a hyperlink');
    if (reference.noteType !== 'footnote' && reference.noteType !== 'endnote') {
        throw new TypeError('DOCX note reference type must be footnote or endnote');
    }
    const notes = openWordNotesPart(context.entries, context.partPath, context, reference.noteType);
    if (!notes)
        throw new Error(`DOCX ${reference.noteType} part does not exist`);
    requireWordNote(notes.root, context, reference.noteType, reference.noteId);
    return `${reference.noteType}:${reference.noteId}`;
}

function wordNoteReferenceKeysFromNode(context, node) {
    if (node.kind === 'element'
        && wordNamespaces.has(node.name.namespaceUri)
        && (node.name.localName === 'footnoteReference' || node.name.localName === 'endnoteReference')) {
        const noteId = getOoxmlAttribute(node, context.wordNamespace, 'id');
        if (!noteId)
            throw new Error(`DOCX ${node.name.localName} is missing its note id`);
        return [`${node.name.localName === 'footnoteReference' ? 'footnote' : 'endnote'}:${noteId}`];
    }
    if (node.kind !== 'element' && node.kind !== 'document')
        return [];
    return node.children.flatMap((child) => wordNoteReferenceKeysFromNode(context, child));
}

function isWordNoteReferenceContainer(context, node) {
    return node.kind === 'element'
        && wordNamespaces.has(node.name.namespaceUri)
        && (node.name.localName === 'r' || node.name.localName === 'hyperlink')
        && wordNoteReferenceKeysFromNode(context, node).length > 0;
}
export { replaceMovedParagraphKind, resolveWordRevision, resolveWordTableStructureRevision, unwrapWordMoveRange, unwrapWordMoveRevisions, collectWordMoveRanges, pairedWordMoveRevision, wordPropertyRevisionKind, resolveWordPropertyRevision, wordTrackChangesEnabled, setWordTrackChanges, setWordDocumentProtection, openWordSettingsPart, ensureWordSettingsPart, wordSettingsContext, writeWordSettingsPart, wordRevisionContainerKind, restoreRejectedDeletionText, parseWordAst, wordParagraphs, requireParagraph, requireTable, structuralWordNodeId, tableRows, requireTableRowIndex, requireTableCellPosition, replaceWordText, setWordLastRenderedPageBreaks, stripWordLastRenderedPageBreaks, literalTextMatches, wholeWordMatch, isWordCharacter, createReplacementRun, paragraphId, ensureStableParagraphIdentifiers, ensureStableContextStructuralIdentifiers, replaceEditableParagraphContent, replaceTrackedParagraphContent, replaceTrackedRunFormatting, replaceEditableParagraphNodes, assertWordNoteReferencesPreserved, assertWordDynamicBlocksPreserved, assertWordLastRenderedPageBreaksPreserved, wordLastRenderedPageBreakCountFromEdit, wordLastRenderedPageBreakCount, isWordLastRenderedPageBreakContainer, wordDynamicBlockKeysFromEdit, wordDynamicBlockKeysFromNode, isWordDynamicBlockContainer, wordDynamicBlockKindFromElementName, wordNoteReferenceKeysFromEdit, validatedWordNoteReferenceKey, wordNoteReferenceKeysFromNode, isWordNoteReferenceContainer };
