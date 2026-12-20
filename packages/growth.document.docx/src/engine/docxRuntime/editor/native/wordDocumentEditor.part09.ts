// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.docx/src/docxRuntime/engine/wordDocumentEditor.part09.mjs
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { nextDocumentIdentifierBytes } from './wordIdentifiers.js';
import { insertWordSetting } from './wordSettingsOrder.js';
import { wordSettingsContext, writeWordSettingsPart } from './wordDocumentEditor.part04.js';
import * as path from 'node:path';
import { resolveOfficeDocumentPart } from '@mokrew/document/opc/projection/xml';
import { OOXML_NAMESPACE, childOoxmlElements, findOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/index';
import { createOoxmlPartLookup, opcPartComparisonKey, officePackageFromArchive, readArchiveText, writeArchiveText, } from '@mokrew/document/opc/opc/package';
import { syntheticWordParagraphId } from '../../wordIdentifiers.js';
import { findWordCustomXmlParent, parseWordCustomXmlStores, resolveWordCustomXmlBinding, setWordCustomXmlSelectionValue, } from '../../parser/customXmlBinding.js';
import { parseWordAltChunkSource, } from '../../parser/wordAltChunk.js';
import { wordNamespaces, applyWordDocumentCommand, materializeWordAltChunk, deleteWordAltChunk, createAltChunkMaterializedBlock, altChunkRunEdit, requireWordAltChunkTarget, updateWordContentControl, insertWordRepeatingSectionItem, deleteWordRepeatingSectionItem, openWordContentControl, wordContentControlType, assertWordContentControlEditable, parseContentControlBoolean, patchWordCheckbox, setExistingOrWordAttribute, replaceWordContentControlText, wordDataBinding, repeatingSectionItemIndex, requireWordRepeatingSection, wordRepeatingSectionItems, assertRepeatingSectionItemMutationAllowed, assertArrayIndex, resolveRepeatingSectionBinding, renumberClonedContentControls, clearClonedRepeatingSectionItem, clearCustomXmlLeafValues } from './wordDocumentEditor.part01.js';
import { pasteWordParagraphs, addWordComment, deleteWordComment, replyWordComment, setWordCommentResolved, validateWordCommentTextAndAuthor, createWordCommentParagraph, commentParagraphIdentifier, ensureCommentParagraphIdentifier, openCommentsExtended, ensureCommentsExtended, ensureCommentExtension, createWordCommentTask, updateWordCommentTask, undoWordCommentTaskEvent, ensureWordCommentDurableId, openCommentsIdsPart, ensureCommentsIdsPart, openDocumentTasksPart, ensureDocumentTasksPart, deleteWordCommentTaskMetadata, findDocumentTask, directChildByLocalName, evaluateDocumentTaskState, undoneDocumentTaskEventIds, validWordTaskHistory, currentDocumentTaskAnchor, commentAnchorSignedId, DOCUMENT_TASK_ACTIONS, commentTaskEvent, commentTaskAnchor, taskElement, taskAttribute, taskUserAttributes, validateCommentTaskUser, validateCommentTaskUsers, validateCommentTaskTitle, validateCommentTaskSchedule, validateCommentTaskPriority, validateCommentTaskProgress, commentTaskTimestamp, randomTaskGuid, normalizeDurableId, randomPositiveDurableId, durableIdToSignedDecimal, signedDecimalToDurableId, insertCommentBoundary, splitWordChildrenAtOffset, splitWordNodeAtOffset } from './wordDocumentEditor.part02.js';
import { protectedComplexFieldBoundary, descendantFieldControlTypes, insertWordField, updateWordField, deleteWordField, createComplexFieldNodes, fieldControlRun, fieldTextRun, enumerateWordFieldTargets, requireWordFieldTarget, insertBeforeComplexFieldBoundary, topLevelFieldChild, containsNode, setFieldText, setOptionalWordBooleanAttribute, validatedFieldInstruction, validatedFieldResult, insertWordSymbol, updateWordSymbol, deleteWordSymbol, createWordSymbolRun, setWordSymbolRunFont, requireWordSymbolAtOffset, validatedWordSymbol, wordSymbolCharacter, insertWordMath, updateWordMath, deleteWordMath, requireWordMathTarget, enumerateWordMathTargets, createWordMathExpression, validatedMathMatrix, validateMathDelimiterPair, mathTextRun, mathElement, mathAttribute, wordMathNamespace, validatedMathText, cloneWordElement, cloneOoxmlNode, wordVisibleTextLength, isMathRoot, isMathTextElement, isWordTextElement, removeWordCommentAnchors, findRelatedWordPart, validatedTextOffset, moveWordText, moveWordParagraphs, wordParagraphHasUnresolvedTextRevision, markMovedParagraph } from './wordDocumentEditor.part03.js';
import { replaceMovedParagraphKind, resolveWordRevision, resolveWordTableStructureRevision, unwrapWordMoveRange, unwrapWordMoveRevisions, collectWordMoveRanges, pairedWordMoveRevision, wordPropertyRevisionKind, resolveWordPropertyRevision, wordTrackChangesEnabled, setWordTrackChanges, openWordSettingsPart, ensureWordSettingsPart, wordRevisionContainerKind, restoreRejectedDeletionText, parseWordAst, wordParagraphs, requireParagraph, requireTable, structuralWordNodeId, tableRows, requireTableRowIndex, requireTableCellPosition, replaceWordText, setWordLastRenderedPageBreaks, stripWordLastRenderedPageBreaks, literalTextMatches, wholeWordMatch, isWordCharacter, createReplacementRun, paragraphId, ensureStableParagraphIdentifiers, ensureStableContextStructuralIdentifiers, replaceEditableParagraphContent, replaceTrackedParagraphContent, replaceTrackedRunFormatting, replaceEditableParagraphNodes, assertWordNoteReferencesPreserved, assertWordDynamicBlocksPreserved, assertWordLastRenderedPageBreaksPreserved, wordLastRenderedPageBreakCountFromEdit, wordLastRenderedPageBreakCount, isWordLastRenderedPageBreakContainer, wordDynamicBlockKeysFromEdit, wordDynamicBlockKeysFromNode, isWordDynamicBlockContainer, wordDynamicBlockKindFromElementName, wordNoteReferenceKeysFromEdit, validatedWordNoteReferenceKey, wordNoteReferenceKeysFromNode, isWordNoteReferenceContainer } from './wordDocumentEditor.part04.js';
import { repositionWordProtectedZeroWidthRuns, stripWordProtectedZeroWidthRuns, splitWordCurrentNodesAtOffset, wordCurrentTextLength, commonTextAffixes, isLowSurrogate, isHighSurrogate, sliceWordTextRunEdits, wordVisibleTextValue, revisionRuns, deletedWordRun, usedWordRevisionIds, wordRevisionElement, validatedRevisionMetadata, isEditableTextContainer, containsProtectedRunContent, patchParagraphFormat, patchTabStops, patchTrackedParagraphFormat, wordPropertyState, requireListNumberingId, requireParagraphListNumberingId, ensureWordListDefinitions, ensureWordCustomListDefinition, validateWordListDefinition, findMatchingListDefinition, addNumberingPictureBullet, pruneGeneratedWordListDefinitions, referencedWordNumberingIds, isGeneratedListId, collectPictureRelationshipIds, hasInternalRelationshipTarget, findCompatibleNumbering, createListAbstract, nextNumericId, createParagraph, createEditableRunNode, validateWordStructuredInlineElementExclusivity, validateWordStoryReferenceMark, wordStoryReferenceMarkElementName, validateWordNoteSeparatorMark, wordNoteSeparatorMarkElementName, createWordMathAstExpression } from './wordDocumentEditor.part05.js';
import { importWordMathAstNode, importedMathQualifiedName, existingNamespacePrefix, stableNamespacePrefix, validXmlLocalName, validatedWordHyperlink, createRun, validateWordLastRenderedPageBreakEdit, validateWordDynamicBlockEdit, wordDynamicBlockElementName, validateWordHyphenEdit, validateWordPositionalTabEdit, validateWordRubyEdit, createWordRuby, validateWordBreakEdit, createTable, setWordTableProperties, setWordTableRowProperties, setWordTableCellProperties, patchTrackedWordProperties, patchWordTableProperties, patchWordTableRowProperties, patchWordTableCellProperties, patchWordPropertyValue, patchWordPropertyToggle, patchWordTableWidth, patchWordPointMeasure, patchWordShading, patchWordBorders, patchWordCellMargins, validatedPointValue, validatedShortToken, validatedOoxmlColor, validateWordTableTextDirection, insertWordPropertyChild, insertWordTableRow, deleteWordTableRow, insertWordTableColumn, deleteWordTableColumn, nextWordStructuralRevision, markWordTableRowRevision, markWordTableCellRevision, markWordTableColumnDeletion, mergeWordTableCells, splitWordTableCell } from './wordDocumentEditor.part06.js';
import { tableCellsForExactGridRange, tableCellAtGridColumn, setTableCellVerticalMerge, tableCellVerticalMerge, ensureWordTableGrid, tableRowGridColumnCount, tableCellGridSpan, setTableCellGridSpan, insertWordTableCellAtGridColumn, deleteWordTableCellAtGridColumn, createTableCell, validatedStructureIndex, createPageBreak, insertBodyBlock, patchSectionLayout, insertWordSectionBreak, deleteWordSectionBreak, setWordHeaderFooter, wordPageNumberField, deleteWordHeaderFooter, wordStoryReferenceInsertionIndex, insertWordNote, updateWordNote, updateWordNoteSpecialStory, nextWordSpecialNoteId, deleteWordNote, openWordNotesPart, ensureWordNotesPart, ensureWordSpecialNoteSettings, createWordNoteElement, createWordSpecialNote, requireWordNote, directWordChildrenInEngine, validatedWordNoteText, validatedWordSectionIndex, validatedPageLength, addWordImage, patchWordImageProperties, updateWordChart, updateWordChartEx } from './wordDocumentEditor.part07.js';
import { patchChartExSeriesName, ensureChartExSeriesData, patchChartExDimension, replaceChartExLevelPoints, insertBeforeDrawingChildren, updateWordDiagram, WORDPROCESSING_INK_URI, INKML_NAMESPACE, insertWordInk, updateWordInk, deleteWordInkDrawing, requireWordInkTarget, findWordInkTargets, validateWordInkEdit, createInkMlPart, patchInkMlBrush, patchInkMlTraces, inkBrushProperties, inkTraceFormatChannels, inkChannelsForTraces, inkTraceText, formatInkNumber, validatedOptionalDrawingText, updateWordLegacyDrawing, deleteWordLegacyDrawing, requireWordLegacyDrawing, patchVmlShapeStyle, vmlParentGroupCoordinateSpace, vmlGroupCoordinateSpace, parseVmlStyleDeclarations, engineVmlLayoutLength, roundVmlCoordinate, patchVmlTextBoxProperties, patchVmlTextBoxText, patchVmlWrap, patchVmlStyleAttribute, replaceWordOlePart, replaceWordOleLinkTarget, replaceWordOlePreview, replacePartRelationshipTarget, removeRelationshipAndUnusedPart, removePartIfUnreferenced, archivePartIsReferenced, sourcePartPathFromRelationships, getRelationshipId, closestAncestor, closestAncestorByLocalName, pruneEmptyLegacyContainers, validatedDrawingLength, validatedDrawingOffset, validatedDrawingRotation, validatedDrawingColor, validatedMimeType, decodeBinaryPart } from './wordDocumentEditor.part08.js';

function safePartExtension(fileName, fallback) {
    const extension = path.posix.extname(path.posix.basename(fileName)).slice(1).toLowerCase();
    return /^[a-z0-9]{1,16}$/u.test(extension) ? extension : fallback;
}

function sanitizePartFileName(value, fallback) {
    const name = path.posix.basename(value).replace(/[^A-Za-z0-9._-]/gu, '-').replace(/^\.+/u, '');
    return name || fallback;
}

const CHART_PLOT_LOCAL_NAMES = new Set([
    'areaChart', 'area3DChart', 'barChart', 'bar3DChart', 'bubbleChart', 'doughnutChart',
    'lineChart', 'line3DChart', 'ofPieChart', 'pieChart', 'pie3DChart', 'radarChart',
    'scatterChart', 'stockChart', 'surfaceChart', 'surface3DChart',
]);

function requireWordDrawing(context, drawingId, requiredDescendant, selectedRelationship) {
    if (!drawingId || drawingId.length > 512)
        throw new TypeError('DOCX drawingId is invalid');
    const placements = descendantElementsByLocalName(context.root, 'docPr')
        .filter((element) => getOoxmlAttribute(element, undefined, 'id') === drawingId)
        .map((element) => findParent(context.root, element))
        .filter((element) => Boolean(element))
        .filter((element) => descendantElementsByLocalName(element, requiredDescendant).some(node =>
            !selectedRelationship || node.attributes.some(a => a.name.localName==='id' && a.value===selectedRelationship &&
                [OOXML_NAMESPACE.relationshipAttributes, OOXML_NAMESPACE.strictRelationshipAttributes].includes(a.name.namespaceUri))));
    if (placements.length !== 1) {
        throw new Error(placements.length === 0
            ? `DOCX drawing was not found: ${drawingId}`
            : `DOCX drawingId is not unique: ${drawingId}`);
    }
    return placements[0];
}

function patchChartSeriesName(series, name, prefix, namespaceUri) {
    validateDrawingText(name, 'chart series name');
    const text = ensureDrawingChild(series, prefix, namespaceUri, 'tx');
    const stringReference = directDrawingChild(text, 'strRef');
    if (stringReference) {
        let cache = directDrawingChild(stringReference, 'strCache');
        if (!cache) {
            cache = chartElement(prefix, namespaceUri, 'strCache');
            insertBeforeDrawingChildren(stringReference, cache, new Set(['extLst']));
        }
        replaceChartCachePoints(cache, [name], false, prefix, namespaceUri);
        return;
    }
    let value = directDrawingChild(text, 'v');
    if (!value) {
        value = chartElement(prefix, namespaceUri, 'v');
        text.children.push(value);
    }
    setElementText(value, name);
}

function patchChartSeriesValues(series, localName, values, numeric, prefix, namespaceUri, preserveGaps = false) {
    if (values.length < 1 || values.length > 1_000_000) {
        throw new TypeError(`DOCX chart ${localName} must contain between 1 and 1,000,000 values`);
    }
    if (numeric && values.some((value) => !(preserveGaps && value === null) && !Number.isFinite(value))) {
        throw new TypeError(`DOCX chart ${localName} contains a non-finite number`);
    }
    if (!numeric && values.some((value) => typeof value !== 'string' || value.length > 32_767)) {
        throw new TypeError(`DOCX chart ${localName} contains an invalid label`);
    }
    const container = ensureDrawingChild(series, prefix, namespaceUri, localName);
    let reference = childOoxmlElements(container).find(({ name }) => (name.localName === 'numRef' || name.localName === 'strRef'
        || name.localName === 'numLit' || name.localName === 'strLit'));
    if (!reference) {
        reference = chartElement(prefix, namespaceUri, numeric ? 'numLit' : 'strLit');
        container.children.push(reference);
    }
    const formula = directDrawingChild(reference, 'f');
    if (formula)
        setElementText(formula, resizeChartFormula(textContentInEngine(formula), values.length));
    const cacheName = numeric ? 'numCache' : 'strCache';
    let cache = directDrawingChild(reference, cacheName);
    if (!cache && (reference.name.localName === 'numRef' || reference.name.localName === 'strRef')) {
        cache = chartElement(prefix, namespaceUri, cacheName);
        insertBeforeDrawingChildren(reference, cache, new Set(['extLst']));
    }
    replaceChartCachePoints(cache ?? reference, values, numeric, prefix, namespaceUri);
}

function replaceChartCachePoints(cache, values, numeric, prefix, namespaceUri) {
    // Per-point number formats belong to the original idx. Cache order is
    // not reliable when the workbook is sparse or the producer sorted points.
    const points = new Map();
    cache.children = cache.children.filter(node => {
        if (node.kind !== 'element' || node.name.namespaceUri !== namespaceUri) return true;
        if (node.name.localName === 'ptCount') return false;
        if (node.name.localName !== 'pt') return true;
        const idx = Number(getOoxmlAttribute(node, undefined, 'idx'));
        if (Number.isSafeInteger(idx) && idx >= 0) points.set(idx, node);
        return false;
    });
    const nodes = [chartElement(prefix, namespaceUri, 'ptCount', [unqualifiedAttribute('val', String(values.length))])];
    values.forEach((value, index) => {
        if (value === null) return;
        const point = points.get(index) ?? chartElement(prefix, namespaceUri, 'pt', [unqualifiedAttribute('idx', String(index))]);
        setElementText(ensureDrawingChild(point, prefix, namespaceUri, 'v'), String(value));
        nodes.push(point);
    });
    const at = cache.children.findIndex(node => node.kind === 'element' && node.name.localName === 'extLst');
    const index = at < 0 ? cache.children.length : at;
    cache.children = cache.children.slice(0, index).concat(nodes, cache.children.slice(index));
}

function resizeChartFormula(formula, length) {
    return formula.replace(/(\$?[A-Z]{1,3}\$?)(\d+):(\$?[A-Z]{1,3}\$?)(\d+)$/u, (_match, startColumn, startRow, endColumn) => (`${startColumn}${startRow}:${endColumn}${Number(startRow) + length - 1}`));
}

function validateDrawingText(value, label) {
    if (value.length > 32_767)
        throw new TypeError(`DOCX ${label} is too large`);
}

function directDrawingChild(parent, localName) {
    return parent && childOoxmlElements(parent).find(({ name }) => name.localName === localName);
}

function ensureDrawingChild(parent, prefix, namespaceUri, localName, before) {
    const existing = directDrawingChild(parent, localName);
    if (existing)
        return existing;
    const child = chartElement(prefix, namespaceUri, localName);
    if (before) insertBeforeDrawingChildren(parent, child, new Set(before));
    else parent.children.push(child);
    return child;
}

function chartElement(prefix, namespaceUri, localName, attributes = [], children = []) {
    return ooxmlElement(ooxmlName(prefix, localName, namespaceUri), attributes, children);
}

function setElementText(element, value) {
    element.children = [textNode(value)];
}

function textNode(value) {
    return { kind: 'text', value };
}

function textContentInEngine(parent) {
    return parent.children.map((node) => node.kind === 'text' || node.kind === 'cdata'
        ? node.value
        : node.kind === 'element' ? textContentInEngine(node) : '').join('');
}

function chartLegendPositionValue(position) {
    if (!['bottom', 'left', 'right', 'top', 'top-right'].includes(position))
        throw new TypeError('Unknown chart legend position');
    return position === 'bottom' ? 'b'
        : position === 'left' ? 'l'
            : position === 'right' ? 'r'
                : position === 'top' ? 't' : 'tr';
}

function patchDrawingPlacementAttributes(placement, kind) {
    if (kind === 'floating') {
        for (const [name, value] of Object.entries({
            distT: '0', distB: '0', distL: '0', distR: '0', simplePos: '0', relativeHeight: '0',
            behindDoc: '0', locked: '0', layoutInCell: '1', allowOverlap: '1',
        }))
            if (!name.startsWith('dist') || getOoxmlAttribute(placement, '', name) === undefined)
                setOoxmlAttribute(placement, ooxmlName('', name, ''), value);
    }
    else {
        for (const name of ['simplePos', 'relativeHeight', 'behindDoc', 'locked', 'layoutInCell', 'allowOverlap']) {
            setOoxmlAttribute(placement, ooxmlName('', name, ''), undefined);
        }
    }
}

function patchDrawingExtent(placement, width, height) {
    if (width === undefined && height === undefined)
        return;
    const extent = childOoxmlElements(placement).find(({ name }) => name.localName === 'extent');
    if (!extent)
        throw new Error('DOCX image extent is missing');
    if (width !== undefined)
        setOoxmlAttribute(extent, ooxmlName('', 'cx', ''), String(pointsToEmu(width)));
    if (height !== undefined)
        setOoxmlAttribute(extent, ooxmlName('', 'cy', ''), String(pointsToEmu(height)));
    const graphicData = descendantElementsByLocalName(placement, 'graphicData')[0];
    // Word canvases clip their local coordinates. Their extent does not
    // transform the shape extents inside the container.
    if (graphicData && childOoxmlElements(graphicData,OOXML_NAMESPACE.wordprocessingCanvas,'wpc').length) return;
    const group = graphicData && childOoxmlElements(graphicData).find(node => node.name.localName === 'wgp');
    const groupTransform = group && childOoxmlElements(group)
        .find(node => node.name.localName === 'grpSpPr');
    // Resizing a group changes its parent viewport, leaving each child's transform and the group's chExt intact.
    const transformExtents = group ? (groupTransform ? descendantElementsByLocalName(groupTransform, 'ext') : [])
        : descendantElementsByLocalName(placement, 'ext');
    for (const transformExtent of transformExtents) {
        if (getOoxmlAttribute(transformExtent, undefined, 'cx') === undefined
            && getOoxmlAttribute(transformExtent, undefined, 'cy') === undefined)
            continue;
        if (width !== undefined)
            setOoxmlAttribute(transformExtent, ooxmlName('', 'cx', ''), String(pointsToEmu(width)));
        if (height !== undefined)
            setOoxmlAttribute(transformExtent, ooxmlName('', 'cy', ''), String(pointsToEmu(height)));
    }
}

function reorderDrawingPlacementChildren(placement, options) {
    const wp = placement.name.namespaceUri;
    const wpPrefix = placement.name.prefix || 'wp';
    const direct = (name) => childOoxmlElements(placement)
        .find((child) => child.name.namespaceUri === wp && child.name.localName === name);
    const extent = direct('extent');
    const effectExtent = direct('effectExtent');
    const docPr = direct('docPr');
    const frameProperties = direct('cNvGraphicFramePr');
    const graphic = childOoxmlElements(placement).find(({ name }) => name.localName === 'graphic');
    if (!extent || !docPr || !graphic)
        throw new Error('DOCX image DrawingML structure is incomplete');
    if (options.placement === 'inline') {
        placement.children = [extent, ...(effectExtent ? [effectExtent] : []), docPr,
            ...(frameProperties ? [frameProperties] : []), graphic];
        return;
    }
    const currentHorizontal = drawingOffsetFromPlacement(placement, 'positionH');
    const currentVertical = drawingOffsetFromPlacement(placement, 'positionV');
    const currentWrapKind = drawingWrapFromPlacement(placement);
    const currentWrap = childOoxmlElements(placement, wp).find(({ name }) => (['wrapNone', 'wrapSquare', 'wrapTight', 'wrapThrough', 'wrapTopAndBottom'].includes(name.localName)));
    const simplePosition = ooxmlElement(ooxmlName(wpPrefix, 'simplePos', wp), [
        unqualifiedAttribute('x', '0'), unqualifiedAttribute('y', '0'),
    ]);
    const position = (name, relativeFrom, points) => ooxmlElement(ooxmlName(wpPrefix, name, wp), [unqualifiedAttribute('relativeFrom', relativeFrom)], [
        ooxmlElement(ooxmlName(wpPrefix, 'posOffset', wp), [], [{ kind: 'text', value: String(pointsToSignedEmu(points)) }]),
    ]);
    const requestedWrap = options.wrap ?? currentWrapKind ?? 'none';
    const wrap = currentWrap && requestedWrap === currentWrapKind
        ? currentWrap
        : drawingWrapElement(requestedWrap, wpPrefix, wp);
    placement.children = [
        simplePosition,
        position('positionH', 'column', options.horizontalOffset ?? currentHorizontal ?? 0),
        position('positionV', 'paragraph', options.verticalOffset ?? currentVertical ?? 0),
        extent,
        ...(effectExtent ? [effectExtent] : []),
        wrap,
        docPr,
        ...(frameProperties ? [frameProperties] : []),
        graphic,
    ];
}

function drawingWrapElement(wrap, prefix, namespaceUri) {
    const localName = wrap === 'top-bottom' ? 'wrapTopAndBottom'
        : wrap === 'none' ? 'wrapNone'
            : wrap === 'square' ? 'wrapSquare'
                : wrap === 'tight' ? 'wrapTight' : 'wrapThrough';
    if (wrap === 'tight' || wrap === 'through') {
        const point = (localName, x, y) => ooxmlElement(ooxmlName(prefix, localName, namespaceUri), [unqualifiedAttribute('x', String(x)), unqualifiedAttribute('y', String(y))]);
        return ooxmlElement(ooxmlName(prefix, localName, namespaceUri), [unqualifiedAttribute('wrapText', 'bothSides')], [ooxmlElement(ooxmlName(prefix, 'wrapPolygon', namespaceUri), [unqualifiedAttribute('edited', '0')], [
                point('start', 0, 0),
                point('lineTo', 0, 21600),
                point('lineTo', 21600, 21600),
                point('lineTo', 21600, 0),
                point('lineTo', 0, 0),
            ])]);
    }
    return ooxmlElement(ooxmlName(prefix, localName, namespaceUri), wrap === 'square' ? [unqualifiedAttribute('wrapText', 'bothSides')] : []);
}

function drawingWrapFromPlacement(placement) {
    const names = new Map([
        ['wrapNone', 'none'], ['wrapSquare', 'square'], ['wrapTight', 'tight'],
        ['wrapThrough', 'through'], ['wrapTopAndBottom', 'top-bottom'],
    ]);
    for (const child of childOoxmlElements(placement, placement.name.namespaceUri)) {
        const value = names.get(child.name.localName);
        if (value)
            return value;
    }
    return undefined;
}

function drawingOffsetFromPlacement(placement, name) {
    const position = childOoxmlElements(placement, placement.name.namespaceUri, name)[0];
    const offset = position && childOoxmlElements(position, placement.name.namespaceUri, 'posOffset')[0];
    const text = offset?.children.find((node) => node.kind === 'text');
    const value = text?.kind === 'text' ? text.value : undefined;
    const parsed = value === undefined ? Number.NaN : Number(value);
    return Number.isFinite(parsed) ? parsed / 12_700 : undefined;
}

function addImageRelationship(entries, sourcePartPath, target, wordNamespace, partChanges?) {
    return ensurePartRelationship(entries, sourcePartPath, wordNamespace === OOXML_NAMESPACE.strictWordprocessingml
        ? 'http://purl.oclc.org/ooxml/officeDocument/relationships/image'
        : 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image', target, undefined, partChanges);
}

function ensurePartRelationship(entries, sourcePartPath, type, target, targetMode, partChanges?) {
    const relationshipsPath = relationshipPartPath(sourcePartPath);
    const document = (partChanges ?? entries).has(relationshipsPath)
        ? partChanges?.read(relationshipsPath) ?? parseOoxmlXml(readArchiveText(entries, relationshipsPath), relationshipsPath)
        : { kind: 'document', children: [ooxmlElement(ooxmlName('', 'Relationships', OOXML_NAMESPACE.relationships), [
            { name: ooxmlName('', 'xmlns', 'http://www.w3.org/2000/xmlns/'), value: OOXML_NAMESPACE.relationships },
        ])] };
    const root = document.children.find((node) => node.kind === 'element' && node.name.localName === 'Relationships');
    if (!root)
        throw new Error(`DOCX relationships root is missing: ${relationshipsPath}`);
    const existing = childOoxmlElements(root).filter((element) => element.name.localName === 'Relationship');
    const matching = existing.find((element) => getOoxmlAttribute(element, undefined, 'Type') === type
        && getOoxmlAttribute(element, undefined, 'Target') === target
        && (getOoxmlAttribute(element, undefined, 'TargetMode') ?? 'Internal') === (targetMode ?? 'Internal'));
    const matchingId = getOoxmlAttribute(matching, undefined, 'Id');
    if (matchingId)
        return matchingId;
    let suffix = 1;
    const ids = new Set(existing.map((element) => getOoxmlAttribute(element, undefined, 'Id')));
    while (ids.has(`rId${suffix}`))
        suffix += 1;
    const id = `rId${suffix}`;
    root.children.push(ooxmlElement(ooxmlName(root.name.prefix, 'Relationship', root.name.namespaceUri), [
        unqualifiedAttribute('Id', id),
        unqualifiedAttribute('Type', type),
        unqualifiedAttribute('Target', target),
        ...(targetMode ? [unqualifiedAttribute('TargetMode', targetMode)] : []),
    ]));
    if (partChanges) partChanges.write(relationshipsPath, document);
    else writeArchiveText(entries, relationshipsPath, serializeOoxmlXml(document));
    return id;
}

function relationshipTargetById(entries, sourcePartPath, relationshipId, partChanges?) {
    const relationship = partRelationshipById(entries, sourcePartPath, relationshipId, false, partChanges);
    const target = relationship?.target;
    if (!target || relationship?.targetMode === 'External')
        return undefined;
    return target.startsWith('/')
        ? target.slice(1)
        : path.posix.normalize(path.posix.join(path.posix.dirname(sourcePartPath), target));
}

function partRelationshipById(entries, sourcePartPath, relationshipId, allowExternal = false, partChanges?) {
    const relationshipsPath = relationshipPartPath(sourcePartPath);
    if (!(partChanges ?? entries).has(relationshipsPath))
        return undefined;
    const document = partChanges?.inspect(relationshipsPath) ?? parseOoxmlXml(readArchiveText(entries, relationshipsPath), relationshipsPath);
    const root = document.children.find((node) => (node.kind === 'element' && node.name.localName === 'Relationships'));
    const relationship = root && childOoxmlElements(root).find((element) => (element.name.localName === 'Relationship'
        && getOoxmlAttribute(element, undefined, 'Id') === relationshipId
        && (allowExternal || getOoxmlAttribute(element, undefined, 'TargetMode') !== 'External')));
    const target = getOoxmlAttribute(relationship, undefined, 'Target');
    const type = getOoxmlAttribute(relationship, undefined, 'Type');
    if (!target || !type)
        return undefined;
    const targetMode = getOoxmlAttribute(relationship, undefined, 'TargetMode');
    return { type, target, ...(targetMode ? { targetMode } : {}) };
}

function removePartRelationship(entries, sourcePartPath, relationshipId, partChanges?) {
    const relationshipsPath = relationshipPartPath(sourcePartPath);
    if (!(partChanges ?? entries).has(relationshipsPath))
        return;
    const document = partChanges?.read(relationshipsPath) ?? parseOoxmlXml(readArchiveText(entries, relationshipsPath), relationshipsPath);
    const root = document.children.find((node) => (node.kind === 'element' && node.name.localName === 'Relationships'));
    const relationship = root && childOoxmlElements(root).find((element) => (element.name.localName === 'Relationship'
        && getOoxmlAttribute(element, undefined, 'Id') === relationshipId));
    if (!root || !relationship)
        throw new Error(`DOCX relationship does not exist: ${relationshipId}`);
    removeNode(root, relationship);
    if (partChanges) partChanges.write(relationshipsPath, document);
    else writeArchiveText(entries, relationshipsPath, serializeOoxmlXml(document));
}

function nextWordStoryPartPath(entries, documentPartPath, story) {
    const directory = path.posix.dirname(documentPartPath);
    const lookup = createOoxmlPartLookup(entries);
    let suffix = 1;
    while (lookup(path.posix.join(directory, `${story}${suffix}.xml`)))
        suffix += 1;
    return path.posix.join(directory, `${story}${suffix}.xml`);
}

function ensureWordDocumentSetting(entries, documentPartPath, context, localName) {
    const settings = ensureWordSettingsPart(entries, documentPartPath, context);
    if (!directWordChild(settings.root, localName)) {
        insertWordSetting(settings.root, wordElement(wordSettingsContext(context, settings.root), localName));
    }
    writeWordSettingsPart(entries, context, settings);
}

function removeWordDocumentSetting(entries, documentPartPath, context, localName) {
    const settings = openWordSettingsPart(entries, documentPartPath, context);
    if (!settings)
        return;
    const setting = directWordChild(settings.root, localName);
    if (!setting)
        return;
    removeNode(settings.root, setting);
    writeWordSettingsPart(entries, context, settings);
}

function findContentTypeOverride(root, partName) {
    const key = opcPartComparisonKey(partName.slice(1));
    return childOoxmlElements(root, OOXML_NAMESPACE.contentTypes, 'Override').find(element => {
        const name = getOoxmlAttribute(element, undefined, 'PartName');
        return name && opcPartComparisonKey(name.slice(1)) === key;
    });
}

function ensureContentTypeOverride(entries, partName, contentType, partChanges?) {
    const partPath = '[Content_Types].xml';
    const document = partChanges?.read(partPath) ?? parseOoxmlXml(readArchiveText(entries, partPath), partPath);
    const root = document.children.find((node) => node.kind === 'element' && node.name.localName === 'Types');
    if (!root)
        throw new Error('OOXML content types root is missing');
    const existing = findContentTypeOverride(root, partName);
    if (existing) {
        if (getOoxmlAttribute(existing, undefined, 'ContentType') === contentType)
            return;
        setOoxmlAttribute(existing, ooxmlName('', 'ContentType', ''), contentType);
    }
    else {
        root.children.push(ooxmlElement(ooxmlName(root.name.prefix, 'Override', root.name.namespaceUri), [
            unqualifiedAttribute('PartName', partName),
            unqualifiedAttribute('ContentType', contentType),
        ]));
    }
    if (partChanges) partChanges.write(partPath, document);
    else writeArchiveText(entries, partPath, serializeOoxmlXml(document));
}

function removeContentTypeOverride(entries, partName, partChanges?) {
    const partPath = '[Content_Types].xml';
    const document = partChanges?.read(partPath) ?? parseOoxmlXml(readArchiveText(entries, partPath), partPath);
    const root = document.children.find((node) => (node.kind === 'element' && node.name.localName === 'Types'));
    if (!root)
        throw new Error('OOXML content types root is missing');
    const override = findContentTypeOverride(root, partName);
    if (!override) return;
    removeNode(root, override);
    if (partChanges) partChanges.write(partPath, document);
    else writeArchiveText(entries, partPath, serializeOoxmlXml(document));
}

// Drawing identities, names and geometry belong to the individual instance.
// Only share an OPC part when its bytes and effective declared media type match.
export function reusableWordPicture(entries, directory, mimeType, bytes, partChanges?) {
    let types;
    for (const file of entries.keys()) {
        if (path.posix.dirname(file) !== directory || !/^[a-z0-9_][a-z0-9_.-]*[.](png|gif|jpe?g|svg)$/iu.test(path.posix.basename(file))) continue;
        const data = entries.get(file);
        if (data?.byteLength !== bytes.byteLength || Buffer.compare(data, bytes) !== 0) continue;
        if (!types) {
            const manifest = '[Content_Types].xml';
            const document = partChanges?.read(manifest) ?? parseOoxmlXml(readArchiveText(entries, manifest), manifest);
            types = document.children.find(node => node.kind === 'element' && node.name.localName === 'Types');
            if (!types) break;
        }
        const key = opcPartComparisonKey(file);
        let declarations = childOoxmlElements(types, OOXML_NAMESPACE.contentTypes, 'Override').filter(node => {
            const name = getOoxmlAttribute(node, undefined, 'PartName');
            return name?.startsWith('/') && opcPartComparisonKey(name.slice(1)) === key;
        });
        if (!declarations.length) {
            const extension = path.posix.extname(file).slice(1).toLowerCase();
            declarations = childOoxmlElements(types, OOXML_NAMESPACE.contentTypes, 'Default')
                .filter(node => getOoxmlAttribute(node, undefined, 'Extension')?.toLowerCase() === extension);
        }
        if (declarations.length === 1 && getOoxmlAttribute(declarations[0], undefined, 'ContentType') === mimeType) return file;
    }
}

function ensureImageContentType(entries, extension, mimeType, imagePath, partChanges?) {
    const partPath = '[Content_Types].xml';
    const document = partChanges?.read(partPath) ?? parseOoxmlXml(readArchiveText(entries, partPath), partPath);
    const root = document.children.find((node) => node.kind === 'element' && node.name.localName === 'Types');
    if (!root)
        throw new Error('OOXML content types root is missing');
    const defaults = childOoxmlElements(root, OOXML_NAMESPACE.contentTypes, 'Default');
    const existing = defaults.find((element) => getOoxmlAttribute(element, undefined, 'Extension')?.toLowerCase() === extension);
    // A default belongs to every part with that extension. Never change an
    // existing resource's type just to register a single new drawing.
    const name = '/' + imagePath;
    if (findContentTypeOverride(root, name) || existing && getOoxmlAttribute(existing, undefined, 'ContentType') !== mimeType) {
        return ensureContentTypeOverride(entries, name, mimeType, partChanges);
    }
    if (existing) return;
    root.children.push(ooxmlElement(ooxmlName(root.name.prefix, 'Default', root.name.namespaceUri), [
        unqualifiedAttribute('Extension', extension),
        unqualifiedAttribute('ContentType', mimeType),
    ]));
    if (partChanges) partChanges.write(partPath, document);
    else writeArchiveText(entries, partPath, serializeOoxmlXml(document));
}

function patchValChild(context, parent, localName, value) {
    if (value === undefined)
        return;
    const child = directWordChild(parent, localName);
    if (value === null) {
        if (child)
            removeNode(parent, child);
        return;
    }
    const target = child ?? ensureWordChild(context, parent, localName);
    setOoxmlAttribute(target, wordName(context, 'val'), value);
}

function patchToggleChild(context, parent, localName, value) {
    if (value === undefined)
        return;
    const child = directWordChild(parent, localName);
    if (value === null) {
        if (child)
            removeNode(parent, child);
        return;
    }
    const target = child ?? ensureWordChild(context, parent, localName);
    setOoxmlAttribute(target, wordName(context, 'val'), value ? undefined : '0');
}

function patchNumericProperty(context, parent, localName, values) {
    if (!Object.values(values).some((value) => value !== undefined))
        return;
    const child = directWordChild(parent, localName) ?? ensureWordChild(context, parent, localName);
    for (const [name, value] of Object.entries(values)) {
        if (value !== undefined)
            setOoxmlAttribute(child, wordName(context, name), value === null ? undefined : value);
    }
    if (child.attributes.length === 0 && child.children.length === 0)
        removeNode(parent, child);
}

function ensureWordChild(context, parent, localName, index) {
    const existing = directWordChild(parent, localName);
    if (existing)
        return existing;
    const child = wordElement(context, localName);
    // A paste can introduce spacing, alignment and pagination together.
    // Insert each missing paragraph property in CT_PPr order, preserving
    // existing properties (including revision or section tails) in place.
    if (index === undefined && isWord(parent, 'pPr')) {
        insertWordPropertyChild(context, parent, child);
        return child;
    }
    // CT_Row permits tblPrEx only before trPr. Preserve its position even
    // when whitespace or comments separate the row's property elements.
    if (localName === 'trPr' && isWord(parent, 'tr')) {
        const exception = directWordChild(parent, 'tblPrEx');
        index = exception ? parent.children.indexOf(exception) + 1 : 0;
    }
    parent.children.splice(index ?? parent.children.length, 0, child);
    return child;
}

function directWordChild(parent, localName) {
    return parent.children.find((node) => node.kind === 'element' && isWord(node, localName));
}

function removeDirectWordChild(parent, localName) {
    const child = directWordChild(parent, localName);
    if (child)
        removeNode(parent, child);
}

function wordElement(context, localName, attributes = [], children = []) {
    return ooxmlElement(ooxmlName(context.wordPrefix, localName, context.wordNamespace), attributes, children);
}

function wordValElement(context, localName, value) {
    return wordElement(context, localName, [wordAttribute(context, 'val', value)]);
}

function wordAttribute(context, localName, value) {
    return attribute(wordName(context, localName), value);
}

function wordName(context, localName) {
    return ooxmlName(context.wordPrefix, localName, context.wordNamespace);
}

function attribute(name, value) {
    return { name, value };
}

function unqualifiedAttribute(localName, value) {
    return attribute(ooxmlName('', localName, ''), value);
}

function wordRelationshipNamespace(context) {
    return context.wordNamespace === OOXML_NAMESPACE.strictWordprocessingml
        ? OOXML_NAMESPACE.strictRelationshipAttributes
        : OOXML_NAMESPACE.relationshipAttributes;
}

function ensureIgnorableNamespace(root, prefix, namespaceUri) {
    let changed = false;
    if (getOoxmlAttribute(root, OOXML_NAMESPACE.xmlns, prefix) !== namespaceUri) {
        ensureNamespace(root, prefix, namespaceUri);
        changed = true;
    }
    if (getOoxmlAttribute(root, OOXML_NAMESPACE.xmlns, 'mc')
        !== OOXML_NAMESPACE.markupCompatibility) {
        ensureNamespace(root, 'mc', OOXML_NAMESPACE.markupCompatibility);
        changed = true;
    }
    const ignorable = getOoxmlAttribute(root, OOXML_NAMESPACE.markupCompatibility, 'Ignorable')?.split(/\s+/u).filter(Boolean) ?? [];
    if (!ignorable.includes(prefix)) {
        setOoxmlAttribute(root, ooxmlName('mc', 'Ignorable', OOXML_NAMESPACE.markupCompatibility), [...ignorable, prefix].join(' '));
        changed = true;
    }
    return changed;
}

function ensureNamespace(element, prefix, namespaceUri) {
    const name = {
        qualifiedName: `xmlns:${prefix}`,
        prefix: 'xmlns',
        localName: prefix,
        namespaceUri: OOXML_NAMESPACE.xmlns,
    };
    setOoxmlAttribute(element, name, namespaceUri);
}

function isWord(element, localName) {
    return wordNamespaces.has(element.name.namespaceUri) && element.name.localName === localName;
}

function insertAfter(root, target, node) {
    const parent = findParent(root, target);
    if (!parent)
        throw new Error(`DOCX AST parent is missing for ${target.name.qualifiedName}`);
    const index = parent.children.indexOf(target);
    parent.children.splice(index + 1, 0, node);
}

function removeNode(root, target) {
    if (root === target)
        throw new Error('Cannot remove the DOCX document root');
    const parent = findParent(root, target);
    if (!parent)
        throw new Error('DOCX AST node parent is missing');
    parent.children.splice(parent.children.indexOf(target), 1);
}

function findParent(parent, target) {
    if (parent.children.includes(target))
        return parent;
    for (const child of parent.children) {
        if (child.kind !== 'element')
            continue;
        const nested = findParent(child, target);
        if (nested)
            return nested;
    }
    return undefined;
}

function findAncestor(root, target, predicate) {
    const path = [];
    const visit = (element) => {
        for (const child of element.children) {
            if (child === target)
                return true;
            if (child.kind !== 'element')
                continue;
            path.push(child);
            if (visit(child))
                return true;
            path.pop();
        }
        return false;
    };
    if (!visit(root))
        return undefined;
    return [...path].reverse().find(predicate);
}

function visit(parent, visitor) {
    for (const child of parent.children) {
        if (child.kind !== 'element')
            continue;
        visitor(child);
        visit(child, visitor);
    }
}

function descendantElementsByLocalName(parent, localName) {
    const output = [];
    visit(parent, (element) => {
        if (element.name.localName === localName)
            output.push(element);
    });
    return output;
}

function decodeImage(base64) {
    if (!base64 || base64.length > 80_000_000)
        throw new TypeError('DOCX image payload is empty or too large');
    const buffer = Buffer.from(base64, 'base64');
    if (buffer.byteLength === 0)
        throw new TypeError('DOCX image payload is invalid');
    return new Uint8Array(buffer);
}

function sanitizeImageName(value, extension) {
    const fallback = `image-${nextDocumentIdentifierBytes(4).toString('hex')}.${extension}`;
    if (!value)
        return fallback;
    const base = path.posix.basename(value).replace(/[^A-Za-z0-9._-]/gu, '-').replace(/^\.+/u, '');
    if (!base)
        return fallback;
    return base.toLowerCase().endsWith(`.${extension}`) ? base : `${base.replace(/\.[^.]+$/u, '')}.${extension}`;
}

function uniquePartPath(entries, directory, fileName) {
    const lookup = createOoxmlPartLookup(entries);
    let candidate = path.posix.join(directory, fileName);
    if (!lookup(candidate))
        return candidate;
    const extension = path.posix.extname(fileName);
    const base = fileName.slice(0, -extension.length);
    let suffix = 2;
    while (lookup(candidate))
        candidate = path.posix.join(directory, `${base}-${suffix++}${extension}`);
    return candidate;
}

function relationshipPartPath(sourcePartPath) {
    return path.posix.join(path.posix.dirname(sourcePartPath), '_rels', `${path.posix.basename(sourcePartPath)}.rels`);
}

function assertGridSize(rows, columns) {
    if (!Number.isInteger(rows) || !Number.isInteger(columns) || rows < 1 || columns < 1 || rows > 1_000 || columns > 63) {
        throw new TypeError('DOCX table dimensions must be 1-1000 rows and 1-63 columns');
    }
}

function randomWordId() {
    return nextDocumentIdentifierBytes(4).toString('hex').toUpperCase();
}

function deterministicWordIdentifier(partPath, kind, index, length, attempt) {
    return sha256Hex([
        'echo-ink-word-node-id',
        partPath,
        kind,
        String(index),
        String(attempt),
    ].join('\u0000'))
        .slice(0, length);
}

function pointUpdate(value) {
    return value === null ? null : value === undefined ? undefined : String(pointsToTwips(value));
}

function pointsToTwips(value) {
    if (!Number.isFinite(value) || value < 0 || value > 100_000)
        throw new TypeError('DOCX point value is outside the supported range');
    return Math.round(value * 20);
}

function pointsToEmu(value) {
    return Math.round(positiveDimension(value, 1) * 12_700);
}

function pointsToSignedEmu(value) {
    const emu = Math.round(value * 12_700);
    if (!Number.isFinite(value) || emu < -2147483648 || emu > 2147483647) {
        throw new TypeError('DOCX drawing position is outside the supported range');
    }
    return emu;
}

function numberValue(value) {
    const parsed = value === undefined ? Number.NaN : Number(value);
    return Number.isFinite(parsed) ? parsed : undefined;
}

function normalizeColor(value) {
    if (!value)
        return undefined;
    const normalized = value.replace(/^#/u, '').toUpperCase();
    if (!/^[0-9A-F]{6}$/u.test(normalized))
        throw new TypeError(`Invalid DOCX color: ${value}`);
    return normalized;
}

function positiveDimension(value, fallback) {
    if (value === undefined)
        return fallback;
    if (!Number.isFinite(value) || value <= 0 || value > 10_000)
        throw new TypeError('DOCX image dimension is invalid');
    return value;
}

function escapeXml(value) {
    return value.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;').replaceAll('"', '&quot;');
}
export { safePartExtension, sanitizePartFileName, CHART_PLOT_LOCAL_NAMES, requireWordDrawing, patchChartSeriesName, patchChartSeriesValues, replaceChartCachePoints, resizeChartFormula, validateDrawingText, directDrawingChild, ensureDrawingChild, chartElement, setElementText, textNode, textContentInEngine, chartLegendPositionValue, patchDrawingPlacementAttributes, patchDrawingExtent, reorderDrawingPlacementChildren, drawingWrapElement, drawingWrapFromPlacement, drawingOffsetFromPlacement, addImageRelationship, ensurePartRelationship, relationshipTargetById, partRelationshipById, removePartRelationship, nextWordStoryPartPath, ensureWordDocumentSetting, removeWordDocumentSetting, ensureContentTypeOverride, removeContentTypeOverride, ensureImageContentType, patchValChild, patchToggleChild, patchNumericProperty, ensureWordChild, directWordChild, removeDirectWordChild, wordElement, wordValElement, wordAttribute, wordName, attribute, unqualifiedAttribute, wordRelationshipNamespace, ensureIgnorableNamespace, ensureNamespace, isWord, insertAfter, removeNode, findParent, findAncestor, visit, descendantElementsByLocalName, decodeImage, sanitizeImageName, uniquePartPath, relationshipPartPath, assertGridSize, randomWordId, deterministicWordIdentifier, pointUpdate, pointsToTwips, pointsToEmu, pointsToSignedEmu, numberValue, normalizeColor, positiveDimension, escapeXml };
