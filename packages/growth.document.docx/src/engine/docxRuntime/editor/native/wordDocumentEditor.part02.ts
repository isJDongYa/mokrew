// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.docx/src/docxRuntime/engine/wordDocumentEditor.part02.mjs
import { nextDocumentGuid, nextDocumentIdentifierBytes } from '@mokrew/document/opc/opc/documentIdentifier';
import * as path from 'node:path';
import { resolveOfficeDocumentPart } from '@mokrew/document/opc/projection/xml';
import { OOXML_NAMESPACE, childOoxmlElements, findOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/index';
import { officePackageFromArchive, readArchiveText, writeArchiveText, } from '@mokrew/document/opc/opc/package';
import { syntheticWordParagraphId } from '../../wordIdentifiers.js';
import { findWordCustomXmlParent, parseWordCustomXmlStores, resolveWordCustomXmlBinding, setWordCustomXmlSelectionValue, } from '../../parser/customXmlBinding.js';
import { parseWordAltChunkSource, } from '../../parser/wordAltChunk.js';
import { wordNamespaces, applyWordDocumentCommand, materializeWordAltChunk, deleteWordAltChunk, createAltChunkMaterializedBlock, altChunkRunEdit, requireWordAltChunkTarget, updateWordContentControl, insertWordRepeatingSectionItem, deleteWordRepeatingSectionItem, openWordContentControl, wordContentControlType, assertWordContentControlEditable, parseContentControlBoolean, patchWordCheckbox, setExistingOrWordAttribute, replaceWordContentControlText, wordDataBinding, repeatingSectionItemIndex, requireWordRepeatingSection, wordRepeatingSectionItems, assertRepeatingSectionItemMutationAllowed, assertArrayIndex, resolveRepeatingSectionBinding, renumberClonedContentControls, clearClonedRepeatingSectionItem, clearCustomXmlLeafValues } from './wordDocumentEditor.part01.js';
import { protectedComplexFieldBoundary, descendantFieldControlTypes, insertWordField, updateWordField, deleteWordField, createComplexFieldNodes, fieldControlRun, fieldTextRun, enumerateWordFieldTargets, requireWordFieldTarget, insertBeforeComplexFieldBoundary, topLevelFieldChild, containsNode, setFieldText, setOptionalWordBooleanAttribute, validatedFieldInstruction, validatedFieldResult, insertWordSymbol, updateWordSymbol, deleteWordSymbol, createWordSymbolRun, setWordSymbolRunFont, requireWordSymbolAtOffset, validatedWordSymbol, wordSymbolCharacter, insertWordMath, updateWordMath, deleteWordMath, requireWordMathTarget, enumerateWordMathTargets, createWordMathExpression, validatedMathMatrix, validateMathDelimiterPair, mathTextRun, mathElement, mathAttribute, wordMathNamespace, validatedMathText, cloneWordElement, cloneOoxmlNode, wordVisibleTextLength, isMathRoot, isMathTextElement, isWordTextElement, removeWordCommentAnchors, findRelatedWordPart, validatedTextOffset, moveWordText, moveWordParagraphs, wordParagraphHasUnresolvedTextRevision, markMovedParagraph } from './wordDocumentEditor.part03.js';
import { replaceMovedParagraphKind, resolveWordRevision, resolveWordTableStructureRevision, unwrapWordMoveRange, unwrapWordMoveRevisions, collectWordMoveRanges, pairedWordMoveRevision, wordPropertyRevisionKind, resolveWordPropertyRevision, wordTrackChangesEnabled, setWordTrackChanges, openWordSettingsPart, ensureWordSettingsPart, wordRevisionContainerKind, restoreRejectedDeletionText, parseWordAst, wordParagraphs, requireParagraph, requireTable, structuralWordNodeId, tableRows, requireTableRowIndex, requireTableCellPosition, replaceWordText, setWordLastRenderedPageBreaks, stripWordLastRenderedPageBreaks, literalTextMatches, wholeWordMatch, isWordCharacter, createReplacementRun, paragraphId, ensureStableParagraphIdentifiers, ensureStableContextStructuralIdentifiers, replaceEditableParagraphContent, replaceTrackedParagraphContent, replaceTrackedRunFormatting, replaceEditableParagraphNodes, assertWordNoteReferencesPreserved, assertWordDynamicBlocksPreserved, assertWordLastRenderedPageBreaksPreserved, wordLastRenderedPageBreakCountFromEdit, wordLastRenderedPageBreakCount, isWordLastRenderedPageBreakContainer, wordDynamicBlockKeysFromEdit, wordDynamicBlockKeysFromNode, isWordDynamicBlockContainer, wordDynamicBlockKindFromElementName, wordNoteReferenceKeysFromEdit, validatedWordNoteReferenceKey, wordNoteReferenceKeysFromNode, isWordNoteReferenceContainer } from './wordDocumentEditor.part04.js';
import { repositionWordProtectedZeroWidthRuns, stripWordProtectedZeroWidthRuns, splitWordCurrentNodesAtOffset, wordCurrentTextLength, commonTextAffixes, isLowSurrogate, isHighSurrogate, sliceWordTextRunEdits, wordVisibleTextValue, revisionRuns, deletedWordRun, usedWordRevisionIds, wordRevisionElement, validatedRevisionMetadata, isEditableTextContainer, containsProtectedRunContent, patchParagraphFormat, patchTabStops, patchTrackedParagraphFormat, wordPropertyState, requireListNumberingId, requireParagraphListNumberingId, ensureWordListDefinitions, ensureWordCustomListDefinition, validateWordListDefinition, findMatchingListDefinition, addNumberingPictureBullet, pruneGeneratedWordListDefinitions, referencedWordNumberingIds, isGeneratedListId, collectPictureRelationshipIds, hasInternalRelationshipTarget, findCompatibleNumbering, createListAbstract, nextNumericId, createParagraph, createEditableRunNode, validateWordStructuredInlineElementExclusivity, validateWordStoryReferenceMark, wordStoryReferenceMarkElementName, validateWordNoteSeparatorMark, wordNoteSeparatorMarkElementName, createWordMathAstExpression } from './wordDocumentEditor.part05.js';
import { importWordMathAstNode, importedMathQualifiedName, existingNamespacePrefix, stableNamespacePrefix, validXmlLocalName, validatedWordHyperlink, createRun, validateWordLastRenderedPageBreakEdit, validateWordDynamicBlockEdit, wordDynamicBlockElementName, validateWordHyphenEdit, validateWordPositionalTabEdit, validateWordRubyEdit, createWordRuby, validateWordBreakEdit, createTable, setWordTableProperties, setWordTableRowProperties, setWordTableCellProperties, patchTrackedWordProperties, patchWordTableProperties, patchWordTableRowProperties, patchWordTableCellProperties, patchWordPropertyValue, patchWordPropertyToggle, patchWordTableWidth, patchWordPointMeasure, patchWordShading, patchWordBorders, patchWordCellMargins, validatedPointValue, validatedShortToken, validatedOoxmlColor, validateWordTableTextDirection, insertWordPropertyChild, insertWordTableRow, deleteWordTableRow, insertWordTableColumn, deleteWordTableColumn, nextWordStructuralRevision, markWordTableRowRevision, markWordTableCellRevision, markWordTableColumnDeletion, mergeWordTableCells, splitWordTableCell } from './wordDocumentEditor.part06.js';
import { tableCellsForExactGridRange, tableCellAtGridColumn, setTableCellVerticalMerge, tableCellVerticalMerge, ensureWordTableGrid, tableRowGridColumnCount, tableCellGridSpan, setTableCellGridSpan, insertWordTableCellAtGridColumn, deleteWordTableCellAtGridColumn, createTableCell, validatedStructureIndex, createPageBreak, insertBodyBlock, patchSectionLayout, insertWordSectionBreak, deleteWordSectionBreak, setWordHeaderFooter, wordPageNumberField, deleteWordHeaderFooter, wordStoryReferenceInsertionIndex, insertWordNote, updateWordNote, updateWordNoteSpecialStory, nextWordSpecialNoteId, deleteWordNote, openWordNotesPart, ensureWordNotesPart, ensureWordSpecialNoteSettings, createWordNoteElement, createWordSpecialNote, requireWordNote, directWordChildrenInEngine, validatedWordNoteText, validatedWordSectionIndex, validatedPageLength, addWordImage, patchWordImageProperties, updateWordChart, updateWordChartEx } from './wordDocumentEditor.part07.js';
import { patchChartExSeriesName, ensureChartExSeriesData, patchChartExDimension, replaceChartExLevelPoints, insertBeforeDrawingChildren, updateWordDiagram, WORDPROCESSING_INK_URI, INKML_NAMESPACE, insertWordInk, updateWordInk, deleteWordInkDrawing, requireWordInkTarget, findWordInkTargets, validateWordInkEdit, createInkMlPart, patchInkMlBrush, patchInkMlTraces, inkBrushProperties, inkTraceFormatChannels, inkChannelsForTraces, inkTraceText, formatInkNumber, validatedOptionalDrawingText, updateWordLegacyDrawing, deleteWordLegacyDrawing, requireWordLegacyDrawing, patchVmlShapeStyle, vmlParentGroupCoordinateSpace, vmlGroupCoordinateSpace, parseVmlStyleDeclarations, engineVmlLayoutLength, roundVmlCoordinate, patchVmlTextBoxProperties, patchVmlTextBoxText, patchVmlWrap, patchVmlStyleAttribute, replaceWordOlePart, replaceWordOleLinkTarget, replaceWordOlePreview, replacePartRelationshipTarget, removeRelationshipAndUnusedPart, removePartIfUnreferenced, archivePartIsReferenced, sourcePartPathFromRelationships, getRelationshipId, closestAncestor, closestAncestorByLocalName, pruneEmptyLegacyContainers, validatedDrawingLength, validatedDrawingOffset, validatedDrawingRotation, validatedDrawingColor, validatedMimeType, decodeBinaryPart } from './wordDocumentEditor.part08.js';
import { safePartExtension, sanitizePartFileName, CHART_PLOT_LOCAL_NAMES, requireWordDrawing, patchChartSeriesName, patchChartSeriesValues, replaceChartCachePoints, resizeChartFormula, validateDrawingText, directDrawingChild, ensureDrawingChild, chartElement, setElementText, textNode, textContentInEngine, chartLegendPositionValue, patchDrawingPlacementAttributes, patchDrawingExtent, reorderDrawingPlacementChildren, drawingWrapElement, drawingWrapFromPlacement, drawingOffsetFromPlacement, addImageRelationship, ensurePartRelationship, relationshipTargetById, partRelationshipById, removePartRelationship, nextWordStoryPartPath, ensureWordDocumentSetting, removeWordDocumentSetting, ensureContentTypeOverride, removeContentTypeOverride, ensureImageContentType, patchValChild, patchToggleChild, patchNumericProperty, ensureWordChild, directWordChild, removeDirectWordChild, wordElement, wordValElement, wordAttribute, wordName, attribute, unqualifiedAttribute, wordRelationshipNamespace, ensureIgnorableNamespace, ensureNamespace, isWord, insertAfter, removeNode, findParent, findAncestor, visit, descendantElementsByLocalName, decodeImage, sanitizeImageName, uniquePartPath, relationshipPartPath, assertGridSize, randomWordId, deterministicWordIdentifier, pointUpdate, pointsToTwips, pointsToEmu, pointsToSignedEmu, numberValue, normalizeColor, positiveDimension, escapeXml } from './wordDocumentEditor.part09.js';

function pasteWordParagraphs(context, entries, partPath, command) {
    if (command.paragraphs.length === 0 || command.paragraphs.length > 10_000) {
        throw new TypeError('DOCX rich paste must contain between 1 and 10,000 paragraphs');
    }
    const paragraph = requireParagraph(context, command.paragraphId);
    const removalTargets = (command.removeParagraphIds ?? []).map((id) => requireParagraph(context, id));
    if (removalTargets.length > 10_000)
        throw new TypeError('DOCX rich paste removal exceeds 10,000 paragraphs');
    if (removalTargets.length > 0) {
        const parent = findParent(context.root, paragraph);
        if (!parent || removalTargets.some((target) => findParent(context.root, target) !== parent)) {
            throw new Error('DOCX rich paste selection paragraphs must share one parent');
        }
        const startIndex = parent.children.indexOf(paragraph);
        const targetSet = new Set(removalTargets);
        let lastIndex = startIndex;
        for (const target of removalTargets) {
            const targetIndex = parent.children.indexOf(target);
            if (targetIndex <= lastIndex) {
                throw new Error('DOCX rich paste removal paragraphs must follow the selection start in document order');
            }
            const obstructed = parent.children.slice(lastIndex + 1, targetIndex).some((node) => node.kind === 'element' ? !targetSet.has(node) : Boolean(node.value.trim()));
            if (obstructed)
                throw new Error('DOCX rich paste selection cannot cross non-paragraph blocks');
            lastIndex = targetIndex;
        }
        for (const target of removalTargets)
            removeNode(context.root, target);
    }
    const first = command.paragraphs[0];
    if (!first)
        throw new TypeError('DOCX rich paste must contain content');
    const firstRuns = command.paragraphs.length === 1
        ? [...command.beforeRuns, ...first.runs, ...command.afterRuns]
        : [...command.beforeRuns, ...first.runs];
    const replacementRuns = command.paragraphs.flatMap((item, index) => [
        ...(index === 0 ? command.beforeRuns : []),
        ...item.runs,
        ...(index === command.paragraphs.length - 1 ? command.afterRuns : []),
    ]);
    assertWordNoteReferencesPreserved(context, [paragraph, ...removalTargets], replacementRuns);
    assertWordDynamicBlocksPreserved([paragraph, ...removalTargets], replacementRuns);
    assertWordLastRenderedPageBreaksPreserved([paragraph, ...removalTargets], replacementRuns);
    if (wordTrackChangesEnabled(entries, partPath)) {
        replaceTrackedParagraphContent(context, paragraph, firstRuns, {
            author: command.revisionAuthor,
            date: command.revisionDate,
        }, {
            noteReferencesValidated: true,
            dynamicBlocksValidated: true,
            lastRenderedPageBreaksValidated: true,
        });
    }
    else {
        replaceEditableParagraphContent(context, paragraph, firstRuns, {
            noteReferencesValidated: true,
            dynamicBlocksValidated: true,
            lastRenderedPageBreaksValidated: true,
        });
    }
    if (first.paragraphFormat)
        patchParagraphFormat(context, paragraph, first.paragraphFormat);
    if (command.paragraphs.length === 1)
        return;
    let previous = paragraph;
    for (let index = 1; index < command.paragraphs.length; index += 1) {
        const pasted = command.paragraphs[index];
        if (!pasted)
            continue;
        const runs = index === command.paragraphs.length - 1
            ? [...pasted.runs, ...command.afterRuns]
            : pasted.runs;
        const next = createParagraph(context, runs, pasted.paragraphFormat);
        insertAfter(context.root, previous, next);
        previous = next;
    }
}

function addWordComment(entries, documentPartPath, context, command, clock) {
    let startParagraph = requireParagraph(context, command.startParagraphId);
    let endParagraph = requireParagraph(context, command.endParagraphId);
    const paragraphs = wordParagraphs(context);
    const startParagraphIndex = paragraphs.indexOf(startParagraph);
    const endParagraphIndex = paragraphs.indexOf(endParagraph);
    let start = validatedTextOffset(command.startOffset, wordVisibleTextLength(startParagraph), 'startOffset');
    let end = validatedTextOffset(command.endOffset, wordVisibleTextLength(endParagraph), 'endOffset');
    if (startParagraphIndex > endParagraphIndex
        || (startParagraphIndex === endParagraphIndex && start > end)) {
        [startParagraph, endParagraph] = [endParagraph, startParagraph];
        [start, end] = [end, start];
    }
    const commentText = command.text.trim();
    const author = command.author.trim();
    validateWordCommentTextAndAuthor(commentText, author, command.initials, command.date);
    const commentsPartPath = findRelatedWordPart(entries, documentPartPath, /\/comments$/u) ?? path.posix.join(path.posix.dirname(documentPartPath), 'comments.xml');
    const commentsDocument = entries.has(commentsPartPath)
        ? parseOoxmlXml(readArchiveText(entries, commentsPartPath), commentsPartPath)
        : parseOoxmlXml(`<w:comments xmlns:w="${context.wordNamespace}" xmlns:w14="${OOXML_NAMESPACE.word2010}"/>`, commentsPartPath);
    const commentsRoot = commentsDocument.children.find((node) => node.kind === 'element' && wordNamespaces.has(node.name.namespaceUri) && node.name.localName === 'comments');
    if (!commentsRoot)
        throw new Error(`DOCX comments root is missing: ${commentsPartPath}`);
    const existingIds = childOoxmlElements(commentsRoot)
        .filter((element) => wordNamespaces.has(element.name.namespaceUri) && element.name.localName === 'comment')
        .map((element) => Number(getOoxmlAttribute(element, context.wordNamespace, 'id')))
        .filter((value) => Number.isSafeInteger(value) && value >= 0);
    const id = String(existingIds.length > 0 ? Math.max(...existingIds) + 1 : 0);
    const commentContext = {
        ...context,
        document: commentsDocument,
        root: commentsRoot,
        body: commentsRoot,
    };
    const commentParagraph = createWordCommentParagraph(commentContext, commentText);
    const comment = wordElement(commentContext, 'comment', [
        wordAttribute(commentContext, 'id', id),
        wordAttribute(commentContext, 'author', author),
        ...(command.initials ? [wordAttribute(commentContext, 'initials', command.initials)] : []),
        wordAttribute(commentContext, 'date', command.date ?? requireDocumentClock(clock).now().toISOString()),
    ], [commentParagraph]);
    commentsRoot.children.push(comment);
    writeArchiveText(entries, commentsPartPath, serializeOoxmlXml(commentsDocument));
    insertCommentBoundary(context, startParagraph, start, wordElement(context, 'commentRangeStart', [
        wordAttribute(context, 'id', id),
    ]));
    const rangeEndMarker = wordElement(context, 'commentRangeEnd', [wordAttribute(context, 'id', id)]);
    insertCommentBoundary(context, endParagraph, end, rangeEndMarker);
    const rangeEndIndex = endParagraph.children.indexOf(rangeEndMarker);
    endParagraph.children.splice(rangeEndIndex + 1, 0, wordElement(context, 'r', [], [
        wordElement(context, 'commentReference', [wordAttribute(context, 'id', id)]),
    ]));
    ensurePartRelationship(entries, documentPartPath, context.wordNamespace === OOXML_NAMESPACE.strictWordprocessingml
        ? 'http://purl.oclc.org/ooxml/officeDocument/relationships/comments'
        : 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments', path.posix.relative(path.posix.dirname(documentPartPath), commentsPartPath));
    ensureContentTypeOverride(entries, `/${commentsPartPath}`, 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml');
    if (openCommentsIdsPart(entries, documentPartPath)) {
        ensureWordCommentDurableId(entries, documentPartPath, context, id);
    }
}

function insertWordBookmark(context, command) {
    let startParagraph = requireParagraph(context, command.startParagraphId);
    let endParagraph = requireParagraph(context, command.endParagraphId);
    const paragraphs = wordParagraphs(context);
    const startParagraphIndex = paragraphs.indexOf(startParagraph);
    const endParagraphIndex = paragraphs.indexOf(endParagraph);
    let start = validatedTextOffset(command.startOffset, wordVisibleTextLength(startParagraph), 'startOffset');
    let end = validatedTextOffset(command.endOffset, wordVisibleTextLength(endParagraph), 'endOffset');
    if (startParagraphIndex > endParagraphIndex
        || (startParagraphIndex === endParagraphIndex && start > end)) {
        [startParagraph, endParagraph] = [endParagraph, startParagraph];
        [start, end] = [end, start];
    }
    const name = validatedWordBookmarkName(command.name);
    const bookmarkStarts = descendantElementsByLocalName(context.root, 'bookmarkStart')
        .filter((element) => isWord(element, 'bookmarkStart'));
    if (bookmarkStarts.some((element) => (getOoxmlAttribute(element, context.wordNamespace, 'name') ?? '').toLowerCase() === name.toLowerCase())) {
        throw new Error(`DOCX bookmark name already exists: ${name}`);
    }
    const usedIds = new Set(bookmarkStarts
        .map((element) => getOoxmlAttribute(element, context.wordNamespace, 'id'))
        .filter(Boolean));
    const id = command.bookmarkId ?? nextNumericId(usedIds, 0);
    if (typeof id !== 'string' || !/^\d+$/u.test(id) || usedIds.has(id) || Number(id) > 2_147_483_647) {
        throw new TypeError('DOCX bookmark id is invalid or already in use');
    }
    const startMarker = wordElement(context, 'bookmarkStart', [
        wordAttribute(context, 'id', id),
        wordAttribute(context, 'name', name),
    ]);
    const endMarker = wordElement(context, 'bookmarkEnd', [wordAttribute(context, 'id', id)]);
    if (startParagraph === endParagraph && start === end) {
        insertCommentBoundary(context, startParagraph, start, startMarker);
        insertCommentBoundary(context, endParagraph, end, endMarker);
        return;
    }
    insertCommentBoundary(context, endParagraph, end, endMarker);
    insertCommentBoundary(context, startParagraph, start, startMarker);
}

function deleteWordBookmark(context, bookmarkId) {
    const id = bookmarkId.trim();
    if (!/^\d+$/u.test(id))
        throw new TypeError('DOCX bookmark id must be a non-negative decimal number');
    const markers = descendantElementsByLocalName(context.root, 'bookmarkStart')
        .concat(descendantElementsByLocalName(context.root, 'bookmarkEnd'))
        .filter((element) => wordNamespaces.has(element.name.namespaceUri)
            && getOoxmlAttribute(element, context.wordNamespace, 'id') === id);
    const starts = markers.filter((element) => element.name.localName === 'bookmarkStart');
    const ends = markers.filter((element) => element.name.localName === 'bookmarkEnd');
    if (starts.length !== 1 || ends.length !== 1) {
        throw new Error(`DOCX bookmark range is missing or malformed: ${id}`);
    }
    for (const marker of markers)
        removeNode(context.root, marker);
}

function validatedWordBookmarkName(value) {
    const name = value.trim();
    if (!/^[\p{L}_][\p{L}\p{N}_]{0,39}$/u.test(name)) {
        throw new TypeError('DOCX bookmark name must contain 1 to 40 letters, digits, or underscores and cannot start with a digit');
    }
    return name;
}

function updateWordComment(entries, documentPartPath, context, command) {
    const id = command.commentId.trim();
    if (!id)
        throw new TypeError('DOCX comment id must not be empty');
    const changedFields = ['text', 'author', 'initials', 'date']
        .filter((field) => command[field] !== undefined);
    if (changedFields.length === 0)
        throw new TypeError('DOCX comment update must contain at least one change');
    const commentsPartPath = findRelatedWordPart(entries, documentPartPath, /\/comments$/u)
        ?? (entries.has(path.posix.join(path.posix.dirname(documentPartPath), 'comments.xml'))
            ? path.posix.join(path.posix.dirname(documentPartPath), 'comments.xml')
            : undefined);
    if (!commentsPartPath)
        throw new Error(`DOCX comment was not found: ${id}`);
    const commentsDocument = parseOoxmlXml(readArchiveText(entries, commentsPartPath), commentsPartPath);
    const commentsRoot = commentsDocument.children.find((node) => node.kind === 'element'
        && wordNamespaces.has(node.name.namespaceUri) && node.name.localName === 'comments');
    const comment = commentsRoot && childOoxmlElements(commentsRoot).find((node) => wordNamespaces.has(node.name.namespaceUri)
        && node.name.localName === 'comment'
        && getOoxmlAttribute(node, context.wordNamespace, 'id') === id);
    if (!commentsRoot || !comment)
        throw new Error(`DOCX comment was not found: ${id}`);
    const currentAuthor = getOoxmlAttribute(comment, context.wordNamespace, 'author') ?? '';
    const currentInitials = getOoxmlAttribute(comment, context.wordNamespace, 'initials');
    const currentDate = getOoxmlAttribute(comment, context.wordNamespace, 'date');
    const nextText = command.text === undefined ? undefined : command.text.trim();
    const nextAuthor = command.author === undefined ? currentAuthor : command.author.trim();
    const nextInitials = command.initials === undefined ? currentInitials : command.initials ?? undefined;
    const nextDate = command.date === undefined ? currentDate : command.date ?? undefined;
    validateWordCommentTextAndAuthor(nextText ?? 'preserved', nextAuthor, nextInitials, nextDate);
    if (nextText !== undefined) {
        const paragraphId = ensureCommentParagraphIdentifier(commentsRoot, comment);
        const commentContext = {
            ...context,
            document: commentsDocument,
            root: commentsRoot,
            body: commentsRoot,
        };
        const replacement = createWordCommentParagraph(commentContext, nextText);
        ensureNamespace(commentsRoot, 'w14', OOXML_NAMESPACE.word2010);
        setOoxmlAttribute(replacement, ooxmlName('w14', 'paraId', OOXML_NAMESPACE.word2010), paragraphId);
        comment.children = [replacement];
    }
    if (command.author !== undefined)
        setOoxmlAttribute(comment, wordName(context, 'author'), nextAuthor);
    if (command.initials !== undefined)
        setOoxmlAttribute(comment, wordName(context, 'initials'), nextInitials);
    if (command.date !== undefined)
        setOoxmlAttribute(comment, wordName(context, 'date'), nextDate);
    writeArchiveText(entries, commentsPartPath, serializeOoxmlXml(commentsDocument));
}

function deleteWordComment(entries, documentPartPath, context, commentId) {
    const id = commentId.trim();
    if (!id)
        throw new TypeError('DOCX comment id must not be empty');
    const commentsPartPath = findRelatedWordPart(entries, documentPartPath, /\/comments$/u)
        ?? (entries.has(path.posix.join(path.posix.dirname(documentPartPath), 'comments.xml'))
            ? path.posix.join(path.posix.dirname(documentPartPath), 'comments.xml')
            : undefined);
    if (!commentsPartPath)
        throw new Error(`DOCX comment was not found: ${id}`);
    const commentsDocument = parseOoxmlXml(readArchiveText(entries, commentsPartPath), commentsPartPath);
    const commentsRoot = commentsDocument.children.find((node) => node.kind === 'element' && wordNamespaces.has(node.name.namespaceUri) && node.name.localName === 'comments');
    if (!commentsRoot)
        throw new Error(`DOCX comments root is missing: ${commentsPartPath}`);
    const comments = childOoxmlElements(commentsRoot).filter((node) => wordNamespaces.has(node.name.namespaceUri) && node.name.localName === 'comment');
    const paragraphIdByCommentId = new Map(comments.flatMap((comment) => {
        const commentIdentifier = getOoxmlAttribute(comment, context.wordNamespace, 'id');
        const paragraphIdentifier = commentParagraphIdentifier(comment);
        return commentIdentifier && paragraphIdentifier
            ? [[commentIdentifier, paragraphIdentifier.toUpperCase()]]
            : [];
    }));
    if (!comments.some((comment) => getOoxmlAttribute(comment, context.wordNamespace, 'id') === id)) {
        throw new Error(`DOCX comment was not found: ${id}`);
    }
    const extended = openCommentsExtended(entries, documentPartPath);
    const parentByParagraphId = new Map();
    if (extended) {
        for (const extension of childOoxmlElements(extended.root)) {
            const paragraphId = getOoxmlAttribute(extension, undefined, 'paraId');
            const parentParagraphId = getOoxmlAttribute(extension, undefined, 'paraIdParent');
            if (paragraphId && parentParagraphId)
                parentByParagraphId.set(paragraphId.toUpperCase(), parentParagraphId.toUpperCase());
        }
    }
    const deletedIds = new Set([id]);
    let expanded = true;
    while (expanded) {
        expanded = false;
        for (const [candidateId, paragraphId] of paragraphIdByCommentId) {
            const parentParagraphId = parentByParagraphId.get(paragraphId);
            const parentCommentId = parentParagraphId
                ? [...paragraphIdByCommentId].find(([, value]) => value === parentParagraphId)?.[0]
                : undefined;
            if (parentCommentId && deletedIds.has(parentCommentId) && !deletedIds.has(candidateId)) {
                deletedIds.add(candidateId);
                expanded = true;
            }
        }
    }
    commentsRoot.children = commentsRoot.children.filter((node) => !(node.kind === 'element'
        && wordNamespaces.has(node.name.namespaceUri)
        && node.name.localName === 'comment'
        && deletedIds.has(getOoxmlAttribute(node, context.wordNamespace, 'id') ?? '')));
    for (const deletedId of deletedIds) {
        removeWordCommentAnchors(context.document, context.wordNamespace, deletedId);
    }
    const deletedParagraphIds = new Set([...deletedIds].flatMap((deletedId) => {
        const paragraphId = paragraphIdByCommentId.get(deletedId);
        return paragraphId ? [paragraphId.toUpperCase()] : [];
    }));
    if (extended) {
        extended.root.children = extended.root.children.filter((node) => !(node.kind === 'element'
            && deletedParagraphIds.has((getOoxmlAttribute(node, undefined, 'paraId') ?? '').toUpperCase())));
        writeArchiveText(entries, extended.partPath, serializeOoxmlXml(extended.document));
    }
    deleteWordCommentTaskMetadata(entries, documentPartPath, deletedParagraphIds);
    writeArchiveText(entries, commentsPartPath, serializeOoxmlXml(commentsDocument));
}

function replyWordComment(entries, documentPartPath, context, command, clock) {
    const parentId = command.commentId.trim();
    const text = command.text.trim();
    const author = command.author.trim();
    if (!parentId)
        throw new TypeError('DOCX parent comment id must not be empty');
    validateWordCommentTextAndAuthor(text, author, command.initials, command.date);
    const commentsPartPath = findRelatedWordPart(entries, documentPartPath, /\/comments$/u)
        ?? path.posix.join(path.posix.dirname(documentPartPath), 'comments.xml');
    if (!entries.has(commentsPartPath))
        throw new Error(`DOCX comment was not found: ${parentId}`);
    const commentsDocument = parseOoxmlXml(readArchiveText(entries, commentsPartPath), commentsPartPath);
    const commentsRoot = commentsDocument.children.find((node) => node.kind === 'element' && wordNamespaces.has(node.name.namespaceUri) && node.name.localName === 'comments');
    if (!commentsRoot)
        throw new Error(`DOCX comments root is missing: ${commentsPartPath}`);
    const comments = childOoxmlElements(commentsRoot).filter((node) => wordNamespaces.has(node.name.namespaceUri) && node.name.localName === 'comment');
    const parent = comments.find((comment) => getOoxmlAttribute(comment, context.wordNamespace, 'id') === parentId);
    if (!parent)
        throw new Error(`DOCX comment was not found: ${parentId}`);
    const parentParagraphId = ensureCommentParagraphIdentifier(commentsRoot, parent);
    const usedIds = comments.map((comment) => Number(getOoxmlAttribute(comment, context.wordNamespace, 'id')))
        .filter((value) => Number.isSafeInteger(value) && value >= 0);
    const id = String(usedIds.length > 0 ? Math.max(...usedIds) + 1 : 0);
    const commentContext = {
        ...context,
        document: commentsDocument,
        root: commentsRoot,
        body: commentsRoot,
    };
    const replyParagraph = createWordCommentParagraph(commentContext, text);
    const replyParagraphId = commentParagraphIdentifier(replyParagraph);
    if (!replyParagraphId)
        throw new Error('DOCX reply paragraph identifier was not generated');
    commentsRoot.children.push(wordElement(commentContext, 'comment', [
        wordAttribute(commentContext, 'id', id),
        wordAttribute(commentContext, 'author', author),
        ...(command.initials ? [wordAttribute(commentContext, 'initials', command.initials)] : []),
        wordAttribute(commentContext, 'date', command.date ?? requireDocumentClock(clock).now().toISOString()),
    ], [replyParagraph]));
    writeArchiveText(entries, commentsPartPath, serializeOoxmlXml(commentsDocument));
    const extended = ensureCommentsExtended(entries, documentPartPath);
    ensureCommentExtension(extended.root, parentParagraphId);
    const replyExtension = ensureCommentExtension(extended.root, replyParagraphId);
    setOoxmlAttribute(replyExtension, ooxmlName('w15', 'paraIdParent', OOXML_NAMESPACE.word2012), parentParagraphId);
    writeArchiveText(entries, extended.partPath, serializeOoxmlXml(extended.document));
    mirrorWordCommentAnchors(context, parentId, id);
    if (openCommentsIdsPart(entries, documentPartPath)) {
        ensureWordCommentDurableId(entries, documentPartPath, context, id);
    }
}

function mirrorWordCommentAnchors(context, parentId, replyId) {
    const isMarker = (node, kind) => node.kind === 'element' && isWord(node, kind)
        && getOoxmlAttribute(node, context.wordNamespace, 'id') === parentId;
    const alias = (marker) => {
        const copy = cloneOoxmlNode(marker);
        setOoxmlAttribute(copy, wordAttribute(context, 'id', replyId).name, replyId);
        return copy;
    };
    const visit = (parent) => {
        parent.children = parent.children.flatMap((node) => {
            if (node.kind !== 'element') return [node];
            if (isMarker(node, 'commentRangeStart') || isMarker(node, 'commentRangeEnd') || isMarker(node, 'commentReference')) {
                return [node, alias(node)];
            }
            if (isWord(node, 'r')) {
                const reference = node.children.find((child) => isMarker(child, 'commentReference'));
                if (reference && node.children.every((child) => child === reference || child.kind === 'element' && isWord(child, 'rPr'))) {
                    return [node, cloneWordElement(node, node.children.map((child) => child === reference ? alias(child) : cloneOoxmlNode(child)))];
                }
            }
            visit(node);
            return [node];
        });
    };
    visit(context.body);
}

function setWordCommentResolved(entries, documentPartPath, context, commentId, resolved) {
    const id = commentId.trim();
    if (!id)
        throw new TypeError('DOCX comment id must not be empty');
    const commentsPartPath = findRelatedWordPart(entries, documentPartPath, /\/comments$/u)
        ?? path.posix.join(path.posix.dirname(documentPartPath), 'comments.xml');
    if (!entries.has(commentsPartPath))
        throw new Error(`DOCX comment was not found: ${id}`);
    const commentsDocument = parseOoxmlXml(readArchiveText(entries, commentsPartPath), commentsPartPath);
    const commentsRoot = commentsDocument.children.find((node) => node.kind === 'element' && wordNamespaces.has(node.name.namespaceUri) && node.name.localName === 'comments');
    const comment = commentsRoot && childOoxmlElements(commentsRoot).find((node) => wordNamespaces.has(node.name.namespaceUri)
        && node.name.localName === 'comment'
        && getOoxmlAttribute(node, context.wordNamespace, 'id') === id);
    if (!commentsRoot || !comment)
        throw new Error(`DOCX comment was not found: ${id}`);
    const paragraphId = ensureCommentParagraphIdentifier(commentsRoot, comment);
    writeArchiveText(entries, commentsPartPath, serializeOoxmlXml(commentsDocument));
    const extended = ensureCommentsExtended(entries, documentPartPath);
    const extension = ensureCommentExtension(extended.root, paragraphId);
    setOoxmlAttribute(extension, ooxmlName('w15', 'done', OOXML_NAMESPACE.word2012), resolved ? '1' : '0');
    writeArchiveText(entries, extended.partPath, serializeOoxmlXml(extended.document));
}

function validateWordCommentTextAndAuthor(text, author, initials, date) {
    if (!text || text.length > 100_000) {
        throw new TypeError('DOCX comment text must contain between 1 and 100,000 characters');
    }
    if (!author || author.length > 255) {
        throw new TypeError('DOCX comment author must contain between 1 and 255 characters');
    }
    if (initials !== undefined && initials.length > 32) {
        throw new TypeError('DOCX comment initials must not exceed 32 characters');
    }
    if (date !== undefined && Number.isNaN(Date.parse(date))) {
        throw new TypeError('DOCX comment date must be an ISO-compatible date');
    }
}

function createWordCommentParagraph(context, text) {
    return createParagraph(context, [
        {
            text: '',
            styleId: 'CommentReference',
            storyReferenceMark: { kind: 'annotation' },
        },
        { text },
    ], { styleId: 'CommentText' });
}

function commentParagraphIdentifier(comment) {
    const paragraph = findOoxmlElements(comment, comment.name.namespaceUri, 'p').at(-1)
        ?? (isWord(comment, 'p') ? comment : undefined);
    return paragraph?.attributes.find(({ name }) => name.localName === 'paraId')?.value;
}

function ensureCommentParagraphIdentifier(commentsRoot, comment) {
    const paragraph = findOoxmlElements(comment, comment.name.namespaceUri, 'p').at(-1);
    if (!paragraph)
        throw new Error('DOCX comment paragraph is missing');
    const existing = paragraph.attributes.find(({ name }) => name.localName === 'paraId')?.value;
    if (existing)
        return existing;
    const id = randomWordId();
    ensureNamespace(commentsRoot, 'w14', OOXML_NAMESPACE.word2010);
    setOoxmlAttribute(paragraph, ooxmlName('w14', 'paraId', OOXML_NAMESPACE.word2010), id);
    return id;
}

function openCommentsExtended(entries, documentPartPath) {
    const partPath = findRelatedWordPart(entries, documentPartPath, /\/commentsExtended$/u)
        ?? (entries.has(path.posix.join(path.posix.dirname(documentPartPath), 'commentsExtended.xml'))
            ? path.posix.join(path.posix.dirname(documentPartPath), 'commentsExtended.xml')
            : undefined);
    if (!partPath)
        return undefined;
    const document = parseOoxmlXml(readArchiveText(entries, partPath), partPath);
    const root = document.children.find((node) => node.kind === 'element' && node.name.localName === 'commentsEx');
    if (!root)
        throw new Error(`DOCX commentsExtended root is missing: ${partPath}`);
    return { partPath, document, root };
}

function ensureCommentsExtended(entries, documentPartPath) {
    const existing = openCommentsExtended(entries, documentPartPath);
    const partPath = existing?.partPath ?? path.posix.join(path.posix.dirname(documentPartPath), 'commentsExtended.xml');
    const document = existing?.document ?? parseOoxmlXml(`<w15:commentsEx xmlns:w15="${OOXML_NAMESPACE.word2012}"/>`, partPath);
    const root = existing?.root ?? document.children.find((node) => node.kind === 'element' && node.name.localName === 'commentsEx');
    if (!root)
        throw new Error('DOCX commentsExtended root could not be created');
    ensurePartRelationship(entries, documentPartPath, 'http://schemas.microsoft.com/office/2011/relationships/commentsExtended', path.posix.relative(path.posix.dirname(documentPartPath), partPath));
    ensureContentTypeOverride(entries, `/${partPath}`, 'application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml');
    return { partPath, document, root };
}

function ensureCommentExtension(root, paragraphId) {
    const existing = childOoxmlElements(root).find((element) => element.name.localName === 'commentEx'
        && getOoxmlAttribute(element, undefined, 'paraId')?.toUpperCase() === paragraphId.toUpperCase());
    if (existing)
        return existing;
    ensureNamespace(root, 'w15', OOXML_NAMESPACE.word2012);
    const extension = ooxmlElement(ooxmlName('w15', 'commentEx', OOXML_NAMESPACE.word2012), [
        attribute(ooxmlName('w15', 'paraId', OOXML_NAMESPACE.word2012), paragraphId),
    ]);
    root.children.push(extension);
    return extension;
}

function createWordCommentTask(entries, documentPartPath, context, command, clock) {
    validateCommentTaskUser(command.actor, 'actor');
    validateCommentTaskTitle(command.title);
    validateCommentTaskSchedule(command.startDate, command.dueDate);
    validateCommentTaskPriority(command.priority);
    const assignees = validateCommentTaskUsers(command.assignees ?? []);
    const timestamp = commentTaskTimestamp(command.time, clock);
    const durableId = ensureWordCommentDurableId(entries, documentPartPath, context, command.commentId);
    const signedCommentId = durableIdToSignedDecimal(durableId);
    const part = ensureDocumentTasksPart(entries, documentPartPath);
    const taskId = randomTaskGuid();
    const task = taskElement('Task', [taskAttribute('id', taskId)]);
    task.children.push(commentTaskAnchor(signedCommentId));
    const history = taskElement('History');
    task.children.push(history);
    history.children.push(commentTaskEvent(command.actor, timestamp, 'Create', undefined, signedCommentId));
    if (command.title !== undefined) {
        history.children.push(commentTaskEvent(command.actor, timestamp, 'SetTitle', [
            taskAttribute('title', command.title),
        ]));
    }
    for (const assignee of assignees) {
        history.children.push(commentTaskEvent(command.actor, timestamp, 'Assign', taskUserAttributes(assignee)));
    }
    if (command.startDate !== undefined || command.dueDate !== undefined) {
        history.children.push(commentTaskEvent(command.actor, timestamp, 'Schedule', [
            ...(command.startDate !== undefined ? [taskAttribute('startDate', command.startDate)] : []),
            ...(command.dueDate !== undefined ? [taskAttribute('dueDate', command.dueDate)] : []),
        ]));
    }
    if (command.priority !== undefined) {
        history.children.push(commentTaskEvent(command.actor, timestamp, 'Priority', [
            taskAttribute('value', String(command.priority)),
        ]));
    }
    part.root.children.push(task);
    writeArchiveText(entries, part.partPath, serializeOoxmlXml(part.document));
}

function updateWordCommentTask(entries, documentPartPath, command, clock) {
    validateCommentTaskUser(command.actor, 'actor');
    validateCommentTaskTitle(command.title);
    validateCommentTaskPriority(command.priority);
    validateCommentTaskProgress(command.percentComplete);
    const assignees = command.assignees === undefined
        ? undefined
        : validateCommentTaskUsers(command.assignees);
    const part = openDocumentTasksPart(entries, documentPartPath);
    if (!part)
        throw new Error(`DOCX comment task was not found: ${command.taskId}`);
    const task = findDocumentTask(part.root, command.taskId);
    if (!task)
        throw new Error(`DOCX comment task was not found: ${command.taskId}`);
    const history = directChildByLocalName(task, 'History');
    if (!history)
        throw new Error(`DOCX comment task history is missing: ${command.taskId}`);
    const current = evaluateDocumentTaskState(task);
    const nextStartDate = command.startDate === undefined
        ? current.startDate
        : command.startDate ?? undefined;
    const nextDueDate = command.dueDate === undefined
        ? current.dueDate
        : command.dueDate ?? undefined;
    if (command.startDate !== undefined || command.dueDate !== undefined) {
        validateCommentTaskSchedule(nextStartDate, nextDueDate);
    }
    const timestamp = commentTaskTimestamp(command.time, clock);
    let changed = false;
    const append = (name, attributes) => {
        history.children.push(commentTaskEvent(command.actor, timestamp, name, attributes));
        changed = true;
    };
    if (command.title !== undefined)
        append('SetTitle', [taskAttribute('title', command.title)]);
    if (assignees !== undefined) {
        append('UnassignAll');
        for (const assignee of assignees)
            append('Assign', taskUserAttributes(assignee));
    }
    if (command.startDate !== undefined || command.dueDate !== undefined) {
        append('Schedule', [
            ...(nextStartDate !== undefined ? [taskAttribute('startDate', nextStartDate)] : []),
            ...(nextDueDate !== undefined ? [taskAttribute('dueDate', nextDueDate)] : []),
        ]);
    }
    if (command.percentComplete !== undefined) {
        append('Progress', [taskAttribute('percentComplete', String(command.percentComplete))]);
    }
    if (command.priority !== undefined)
        append('Priority', [taskAttribute('value', String(command.priority))]);
    if (command.deleted !== undefined && command.deleted !== current.deleted) {
        append(command.deleted ? 'Delete' : 'Undelete');
    }
    if (!changed)
        throw new TypeError('DOCX comment task update must contain at least one change');
    writeArchiveText(entries, part.partPath, serializeOoxmlXml(part.document));
}

function undoWordCommentTaskEvent(entries, documentPartPath, command, clock) {
    validateCommentTaskUser(command.actor, 'actor');
    const part = openDocumentTasksPart(entries, documentPartPath);
    const task = part && findDocumentTask(part.root, command.taskId);
    if (!part || !task)
        throw new Error(`DOCX comment task was not found: ${command.taskId}`);
    const history = directChildByLocalName(task, 'History');
    if (!history)
        throw new Error(`DOCX comment task history is missing: ${command.taskId}`);
    const events = childOoxmlElements(history).filter(({ name }) => name.localName === 'Event');
    if (!events.some((event) => getOoxmlAttribute(event, undefined, 'id') === command.eventId)) {
        throw new Error(`DOCX comment task event was not found: ${command.eventId}`);
    }
    const undo = commentTaskEvent(command.actor, commentTaskTimestamp(command.time, clock), 'Undo', [
        taskAttribute('id', command.eventId),
    ]);
    history.children.push(undo);
    if (!validWordTaskHistory(history)) {
        history.children.pop();
        throw new Error('DOCX comment task undo would leave an invalid task history');
    }
    writeArchiveText(entries, part.partPath, serializeOoxmlXml(part.document));
}

function ensureWordCommentDurableId(entries, documentPartPath, context, commentId) {
    const id = commentId.trim();
    if (!id)
        throw new TypeError('DOCX comment id must not be empty');
    const commentsPartPath = findRelatedWordPart(entries, documentPartPath, /\/comments$/u)
        ?? path.posix.join(path.posix.dirname(documentPartPath), 'comments.xml');
    if (!entries.has(commentsPartPath))
        throw new Error(`DOCX comment was not found: ${id}`);
    const commentsDocument = parseOoxmlXml(readArchiveText(entries, commentsPartPath), commentsPartPath);
    const commentsRoot = commentsDocument.children.find((node) => node.kind === 'element' && wordNamespaces.has(node.name.namespaceUri) && node.name.localName === 'comments');
    const comment = commentsRoot && childOoxmlElements(commentsRoot).find((node) => wordNamespaces.has(node.name.namespaceUri)
        && node.name.localName === 'comment'
        && getOoxmlAttribute(node, context.wordNamespace, 'id') === id);
    if (!commentsRoot || !comment)
        throw new Error(`DOCX comment was not found: ${id}`);
    const paragraphId = ensureCommentParagraphIdentifier(commentsRoot, comment).toUpperCase();
    writeArchiveText(entries, commentsPartPath, serializeOoxmlXml(commentsDocument));
    const ids = ensureCommentsIdsPart(entries, documentPartPath);
    const existing = childOoxmlElements(ids.root).find((element) => element.name.localName === 'commentId'
        && getOoxmlAttribute(element, undefined, 'paraId')?.toUpperCase() === paragraphId);
    const existingDurableId = normalizeDurableId(getOoxmlAttribute(existing, undefined, 'durableId'));
    if (existingDurableId)
        return existingDurableId;
    const used = new Set(childOoxmlElements(ids.root).flatMap((element) => {
        const durableId = normalizeDurableId(getOoxmlAttribute(element, undefined, 'durableId'));
        return durableId ? [durableId] : [];
    }));
    const durableId = randomPositiveDurableId(used);
    if (existing) {
        setOoxmlAttribute(existing, ooxmlName('w16cid', 'durableId', OOXML_NAMESPACE.word2016Cid), durableId);
    }
    else {
        ids.root.children.push(ooxmlElement(ooxmlName('w16cid', 'commentId', OOXML_NAMESPACE.word2016Cid), [
            attribute(ooxmlName('w16cid', 'paraId', OOXML_NAMESPACE.word2016Cid), paragraphId),
            attribute(ooxmlName('w16cid', 'durableId', OOXML_NAMESPACE.word2016Cid), durableId),
        ]));
    }
    writeArchiveText(entries, ids.partPath, serializeOoxmlXml(ids.document));
    return durableId;
}

function openCommentsIdsPart(entries, documentPartPath) {
    const partPath = findRelatedWordPart(entries, documentPartPath, /\/commentsIds$/u)
        ?? (entries.has(path.posix.join(path.posix.dirname(documentPartPath), 'commentsIds.xml'))
            ? path.posix.join(path.posix.dirname(documentPartPath), 'commentsIds.xml')
            : undefined);
    if (!partPath)
        return undefined;
    const document = parseOoxmlXml(readArchiveText(entries, partPath), partPath);
    const root = document.children.find((node) => node.kind === 'element' && node.name.localName === 'commentsIds');
    if (!root)
        throw new Error(`DOCX commentsIds root is missing: ${partPath}`);
    return { partPath, document, root };
}

function ensureCommentsIdsPart(entries, documentPartPath) {
    const existing = openCommentsIdsPart(entries, documentPartPath);
    if (existing)
        return existing;
    const partPath = path.posix.join(path.posix.dirname(documentPartPath), 'commentsIds.xml');
    const document = parseOoxmlXml(`<w16cid:commentsIds xmlns:w16cid="${OOXML_NAMESPACE.word2016Cid}"/>`, partPath);
    const root = document.children.find((node) => node.kind === 'element' && node.name.localName === 'commentsIds');
    if (!root)
        throw new Error('DOCX commentsIds root could not be created');
    ensurePartRelationship(entries, documentPartPath, 'http://schemas.microsoft.com/office/2016/09/relationships/commentsIds', path.posix.relative(path.posix.dirname(documentPartPath), partPath));
    ensureContentTypeOverride(entries, `/${partPath}`, 'application/vnd.openxmlformats-officedocument.wordprocessingml.commentsIds+xml');
    return { partPath, document, root };
}

function openDocumentTasksPart(entries, documentPartPath) {
    const partPath = findRelatedWordPart(entries, documentPartPath, /\/documenttasks$/u)
        ?? (entries.has(path.posix.join(path.posix.dirname(documentPartPath), 'tasks.xml'))
            ? path.posix.join(path.posix.dirname(documentPartPath), 'tasks.xml')
            : undefined);
    if (!partPath)
        return undefined;
    const document = parseOoxmlXml(readArchiveText(entries, partPath), partPath);
    const root = document.children.find((node) => node.kind === 'element' && node.name.localName === 'Tasks');
    if (!root)
        throw new Error(`DOCX document tasks root is missing: ${partPath}`);
    return { partPath, document, root };
}

function ensureDocumentTasksPart(entries, documentPartPath) {
    const existing = openDocumentTasksPart(entries, documentPartPath);
    if (existing)
        return existing;
    const partPath = path.posix.join(path.posix.dirname(documentPartPath), 'tasks.xml');
    const document = parseOoxmlXml(`<t:Tasks xmlns:t="${OOXML_NAMESPACE.documentTasks}"/>`, partPath);
    const root = document.children.find((node) => node.kind === 'element' && node.name.localName === 'Tasks');
    if (!root)
        throw new Error('DOCX document tasks root could not be created');
    ensurePartRelationship(entries, documentPartPath, 'http://schemas.microsoft.com/office/2019/05/relationships/documenttasks', path.posix.relative(path.posix.dirname(documentPartPath), partPath));
    ensureContentTypeOverride(entries, `/${partPath}`, 'application/vnd.ms-office.documenttasks+xml');
    return { partPath, document, root };
}

function deleteWordCommentTaskMetadata(entries, documentPartPath, paragraphIds) {
    const commentsIds = openCommentsIdsPart(entries, documentPartPath);
    if (!commentsIds)
        return;
    const durableIds = new Set();
    commentsIds.root.children = commentsIds.root.children.filter((node) => {
        if (node.kind !== 'element' || node.name.localName !== 'commentId')
            return true;
        const paragraphId = getOoxmlAttribute(node, undefined, 'paraId')?.toUpperCase();
        if (!paragraphId || !paragraphIds.has(paragraphId))
            return true;
        const durableId = normalizeDurableId(getOoxmlAttribute(node, undefined, 'durableId'));
        if (durableId)
            durableIds.add(durableId);
        return false;
    });
    writeArchiveText(entries, commentsIds.partPath, serializeOoxmlXml(commentsIds.document));
    if (durableIds.size === 0)
        return;
    const tasks = openDocumentTasksPart(entries, documentPartPath);
    if (!tasks)
        return;
    tasks.root.children = tasks.root.children.filter((node) => {
        if (node.kind !== 'element' || node.name.localName !== 'Task')
            return true;
        const anchor = currentDocumentTaskAnchor(node);
        return !anchor || !durableIds.has(signedDecimalToDurableId(anchor));
    });
    writeArchiveText(entries, tasks.partPath, serializeOoxmlXml(tasks.document));
}

function findDocumentTask(root, taskId) {
    return childOoxmlElements(root).find((element) => element.name.localName === 'Task'
        && getOoxmlAttribute(element, undefined, 'id') === taskId);
}

function directChildByLocalName(parent, localName) {
    return childOoxmlElements(parent).find(({ name }) => name.localName === localName);
}

function evaluateDocumentTaskState(task) {
    const history = directChildByLocalName(task, 'History');
    const events = history
        ? childOoxmlElements(history).filter(({ name }) => name.localName === 'Event')
        : [];
    const undone = undoneDocumentTaskEventIds(events);
    let startDate;
    let dueDate;
    let deleted = false;
    for (const event of events) {
        const id = getOoxmlAttribute(event, undefined, 'id');
        if (!id || undone.has(id))
            continue;
        const action = childOoxmlElements(event).find(({ name }) => DOCUMENT_TASK_ACTIONS.has(name.localName));
        if (!action || action.name.localName === 'Undo')
            continue;
        if (action.name.localName === 'Create') {
            startDate = undefined;
            dueDate = undefined;
            deleted = false;
        }
        else if (action.name.localName === 'Schedule') {
            startDate = getOoxmlAttribute(action, undefined, 'startDate');
            dueDate = getOoxmlAttribute(action, undefined, 'dueDate');
        }
        else if (action.name.localName === 'Delete')
            deleted = true;
        else if (action.name.localName === 'Undelete')
            deleted = false;
    }
    return { startDate, dueDate, deleted };
}

function undoneDocumentTaskEventIds(events) {
    const undone = new Set();
    for (let index = events.length - 1; index >= 0; index -= 1) {
        const event = events[index];
        const id = getOoxmlAttribute(event, undefined, 'id');
        if (!id || undone.has(id))
            continue;
        const undo = childOoxmlElements(event).find(({ name }) => name.localName === 'Undo');
        const targetId = getOoxmlAttribute(undo, undefined, 'id');
        if (targetId)
            undone.add(targetId);
    }
    return undone;
}

function validWordTaskHistory(history) {
    const events = childOoxmlElements(history).filter(({ name }) => name.localName === 'Event');
    const undone = undoneDocumentTaskEventIds(events);
    const firstActiveAction = events.flatMap((event) => {
        const id = getOoxmlAttribute(event, undefined, 'id');
        if (!id || undone.has(id))
            return [];
        const action = childOoxmlElements(event).find(({ name }) => DOCUMENT_TASK_ACTIONS.has(name.localName));
        return action && action.name.localName !== 'Undo' ? [action.name.localName] : [];
    }).at(0);
    return firstActiveAction === 'Create';
}

function currentDocumentTaskAnchor(task) {
    const directAnchor = directChildByLocalName(task, 'Anchor');
    const direct = commentAnchorSignedId(directAnchor);
    if (direct)
        return direct;
    const history = directChildByLocalName(task, 'History');
    const events = history
        ? childOoxmlElements(history).filter(({ name }) => name.localName === 'Event')
        : [];
    const undone = undoneDocumentTaskEventIds(events);
    let current;
    for (const event of events) {
        const id = getOoxmlAttribute(event, undefined, 'id');
        if (!id || undone.has(id))
            continue;
        const anchor = childOoxmlElements(event).find(({ name }) => name.localName === 'Anchor');
        current = commentAnchorSignedId(anchor) ?? current;
    }
    return current;
}

function commentAnchorSignedId(anchor) {
    const comment = anchor && childOoxmlElements(anchor).find(({ name }) => name.localName === 'Comment');
    return getOoxmlAttribute(comment, undefined, 'id');
}

const DOCUMENT_TASK_ACTIONS = new Set([
    'Create', 'Assign', 'Unassign', 'UnassignAll', 'SetTitle', 'Schedule', 'Progress',
    'Priority', 'Delete', 'Undelete', 'Undo',
]);

function commentTaskEvent(actor, time, actionName, actionAttributes, signedCommentId) {
    return taskElement('Event', [taskAttribute('id', randomTaskGuid()), taskAttribute('time', time)], [
        taskElement('Attribution', taskUserAttributes(actor)),
        ...(signedCommentId ? [commentTaskAnchor(signedCommentId)] : []),
        taskElement(actionName, actionAttributes ?? []),
    ]);
}

function commentTaskAnchor(signedCommentId) {
    return taskElement('Anchor', [], [taskElement('Comment', [taskAttribute('id', signedCommentId)])]);
}

function taskElement(localName, attributes = [], children = []) {
    return ooxmlElement(ooxmlName('t', localName, OOXML_NAMESPACE.documentTasks), [...attributes], [...children]);
}

function taskAttribute(localName, value) {
    return attribute(ooxmlName('', localName, ''), value);
}

function taskUserAttributes(user) {
    return [
        taskAttribute('userId', user.userId),
        taskAttribute('userName', user.userName),
        taskAttribute('userProvider', user.userProvider),
    ];
}

function validateCommentTaskUser(user, field) {
    if (!user || typeof user !== 'object')
        throw new TypeError(`DOCX comment task ${field} is required`);
    for (const [name, value] of Object.entries(user)) {
        if (typeof value !== 'string' || !value.trim() || value.length > 1_024) {
            throw new TypeError(`DOCX comment task ${field}.${name} must contain between 1 and 1,024 characters`);
        }
    }
}

function validateCommentTaskUsers(users) {
    if (!Array.isArray(users) || users.length > 1_000) {
        throw new TypeError('DOCX comment task assignees must be an array with at most 1,000 entries');
    }
    const unique = new Map();
    for (const user of users) {
        validateCommentTaskUser(user, 'assignee');
        unique.set(`${user.userProvider}\u0000${user.userId}`, user);
    }
    return [...unique.values()];
}

function validateCommentTaskTitle(title) {
    if (title !== undefined && (typeof title !== 'string' || title.length > 10_000)) {
        throw new TypeError('DOCX comment task title must not exceed 10,000 characters');
    }
}

function validateCommentTaskSchedule(startDate, dueDate) {
    if (startDate !== undefined && Number.isNaN(Date.parse(startDate))) {
        throw new TypeError('DOCX comment task start date must be an ISO-compatible date');
    }
    if (dueDate !== undefined && Number.isNaN(Date.parse(dueDate))) {
        throw new TypeError('DOCX comment task due date must be an ISO-compatible date');
    }
    if (startDate !== undefined && dueDate !== undefined && Date.parse(dueDate) < Date.parse(startDate)) {
        throw new TypeError('DOCX comment task due date must not be earlier than the start date');
    }
}

function validateCommentTaskPriority(priority) {
    if (priority !== undefined && (!Number.isInteger(priority) || priority < 0 || priority > 10)) {
        throw new TypeError('DOCX comment task priority must be an integer from 0 to 10');
    }
}

function validateCommentTaskProgress(progress) {
    if (progress !== undefined && (!Number.isInteger(progress) || progress < 0 || progress > 100)) {
        throw new TypeError('DOCX comment task progress must be an integer from 0 to 100');
    }
}

function commentTaskTimestamp(value, clock) {
    const timestamp = value ?? requireDocumentClock(clock).now().toISOString();
    if (typeof timestamp !== 'string' || !timestamp.trim() || Number.isNaN(Date.parse(timestamp))) {
        throw new TypeError('DOCX comment task time must be an ISO-compatible date');
    }
    return timestamp;
}

function requireDocumentClock(clock) {
    if (typeof clock?.now !== 'function') {
        throw new TypeError('DOCX generated timestamps require a Soil clock Bond endpoint');
    }
    return clock;
}

function randomTaskGuid() {
    return nextDocumentGuid();
}

function normalizeDurableId(value) {
    return value && /^[0-9a-f]{8}$/iu.test(value) ? value.toUpperCase() : undefined;
}

function randomPositiveDurableId(used) {
    for (let attempt = 0; attempt < 1_000; attempt += 1) {
        const value = nextDocumentIdentifierBytes(4).readUInt32BE(0) & 0x7fffffff;
        if (value === 0)
            continue;
        const id = value.toString(16).toUpperCase().padStart(8, '0');
        if (!used.has(id))
            return id;
    }
    throw new Error('DOCX comment durable identifier space is exhausted');
}

function durableIdToSignedDecimal(durableId) {
    return BigInt.asIntN(32, BigInt(`0x${durableId}`)).toString(10);
}

function signedDecimalToDurableId(value) {
    if (!/^-?\d+$/u.test(value))
        return '';
    const parsed = BigInt(value);
    if (parsed < -2147483648n || parsed > 2147483647n)
        return '';
    return BigInt.asUintN(32, parsed).toString(16).toUpperCase().padStart(8, '0');
}

function insertCommentBoundary(context, paragraph, offset, marker) {
    const split = splitWordChildrenAtOffset(context, paragraph.children, offset);
    paragraph.children = [...split.before, marker, ...split.after];
}

function splitWordChildrenAtOffset(context, children, offset) {
    const protectedBoundary = protectedComplexFieldBoundary(context, children, offset);
    if (protectedBoundary !== undefined) {
        return {
            before: children.slice(0, protectedBoundary),
            after: children.slice(protectedBoundary),
        };
    }
    const before = [];
    const after = [];
    let remaining = offset;
    let boundaryReached = false;
    for (const child of children) {
        const length = wordVisibleTextLength(child);
        if (boundaryReached) {
            after.push(child);
            continue;
        }
        if (length === 0) {
            before.push(child);
            continue;
        }
        if (remaining === 0) {
            boundaryReached = true;
            after.push(child);
            continue;
        }
        if (remaining >= length) {
            before.push(child);
            remaining -= length;
            continue;
        }
        const split = splitWordNodeAtOffset(context, child, remaining);
        if (split.before)
            before.push(split.before);
        if (split.after)
            after.push(split.after);
        boundaryReached = true;
        remaining = 0;
    }
    if (remaining !== 0)
        throw new Error('DOCX comment boundary exceeds paragraph text');
    return { before, after };
}

function splitWordNodeAtOffset(context, node, offset) {
    const length = wordVisibleTextLength(node);
    if (offset <= 0)
        return { after: node };
    if (offset >= length)
        return { before: node };
    if (node.kind !== 'element')
        throw new Error('DOCX text boundary is not inside a Word element');
    if (isMathRoot(node)) {
        throw new Error('DOCX equations are atomic; update the equation instead of splitting it');
    }
    if (isWord(node, 'ruby')) {
        throw new Error('DOCX phonetic guides are atomic; update the ruby guide instead of splitting it');
    }
    if (isWord(node, 'fldSimple')) {
        throw new Error('DOCX field results are atomic; update the field instead of splitting its result');
    }
    if (isWordTextElement(node)) {
        const value = node.children.map((child) => child.kind === 'text' || child.kind === 'cdata' ? child.value : '').join('');
        if (isHighSurrogate(value.charCodeAt(offset - 1)) && isLowSurrogate(value.charCodeAt(offset))) {
            throw new Error('DOCX text cannot be split inside a Unicode character');
        }
        const textNode = (text) => {
            const element = cloneWordElement(node, [{ kind: 'text', value: text }]);
            if (/^\s|\s$/u.test(text)) setOoxmlAttribute(element, ooxmlName('xml', 'space', OOXML_NAMESPACE.xml), 'preserve');
            return element;
        };
        return {
            before: textNode(value.slice(0, offset)),
            after: textNode(value.slice(offset)),
        };
    }
    const split = splitWordChildrenAtOffset(context, node.children, offset);
    if (isWord(node, 'r')) {
        const properties = node.children.find((child) => child.kind === 'element' && isWord(child, 'rPr'));
        if (properties && !split.after.some((child) => child.kind === 'element' && isWord(child, 'rPr'))) {
            split.after.unshift(cloneOoxmlNode(properties));
        }
    }
    return {
        ...(split.before.length > 0 ? { before: cloneWordElement(node, split.before) } : {}),
        ...(split.after.length > 0 ? { after: cloneWordElement(node, split.after) } : {}),
    };
}
export { pasteWordParagraphs, addWordComment, insertWordBookmark, deleteWordBookmark, validatedWordBookmarkName, updateWordComment, deleteWordComment, replyWordComment, setWordCommentResolved, validateWordCommentTextAndAuthor, createWordCommentParagraph, commentParagraphIdentifier, ensureCommentParagraphIdentifier, openCommentsExtended, ensureCommentsExtended, ensureCommentExtension, createWordCommentTask, updateWordCommentTask, undoWordCommentTaskEvent, ensureWordCommentDurableId, openCommentsIdsPart, ensureCommentsIdsPart, openDocumentTasksPart, ensureDocumentTasksPart, deleteWordCommentTaskMetadata, findDocumentTask, directChildByLocalName, evaluateDocumentTaskState, undoneDocumentTaskEventIds, validWordTaskHistory, currentDocumentTaskAnchor, commentAnchorSignedId, DOCUMENT_TASK_ACTIONS, commentTaskEvent, commentTaskAnchor, taskElement, taskAttribute, taskUserAttributes, validateCommentTaskUser, validateCommentTaskUsers, validateCommentTaskTitle, validateCommentTaskSchedule, validateCommentTaskPriority, validateCommentTaskProgress, commentTaskTimestamp, randomTaskGuid, normalizeDurableId, randomPositiveDurableId, durableIdToSignedDecimal, signedDecimalToDurableId, insertCommentBoundary, splitWordChildrenAtOffset, splitWordNodeAtOffset };
