// @ts-nocheck
import { nextDocumentIdentifierBytes, reidentifyWordText } from './wordIdentifiers.js';
import { bindingChecksumNamespace } from '../../wordBindingChecksum.js';
import { controlFormattingPermission, wordRepeatedSection } from '../../parser/wordOfficeFeatures.js';
import { sliceWordPages } from './wordPageSlice.js';
import { removeControlLinks } from '../../wordControlLinks.js';
import { reidentifyWordDrawing, remapCopiedDrawingExtensions } from './wordNativeVersions.js';
import { wordControlBinding } from '../../wordControlBinding.js';
import {writeLocalWordDiagram} from './wordDocumentEditor.part08.js';
import { wordSettingsContext, writeWordSettingsPart } from './wordDocumentEditor.part04.js';
import { insertWordSetting } from './wordSettingsOrder.js';
import { writeWordPermissionRange } from './writeWordPermissionRange.js';
import { wordBoolean } from '../../parser/wordSchemaValues.js';
import { wordHardBreaks } from '../../wordHardBreaks.js';
import { wordTableMembers } from '../../wordTableGrid.js';
import { moveWordChapter } from './wordChapterEditing.js';
import { activeWordElements } from './wordDocumentEditor.part04.js';
// Ported from Echo Ink Studio echoink.growth.document.docx/src/docxRuntime/engine/wordDocumentEditor.part01.mjs
import { patchWordPageBackground, patchWordSectionPageBorders, patchWordSectionLineNumbers } from './pageSurfaces.js';
import * as path from 'node:path';
import { parseRelationships, resolveOfficeDocumentPart } from '@mokrew/document/opc/projection/xml';
import { OOXML_NAMESPACE, childOoxmlElements, findOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/index';
import { officePackageFromArchive, readArchiveText, writeArchiveText, } from '@mokrew/document/opc/opc/package';
import { syntheticWordParagraphId, wordAltChunkTargets } from '../../wordIdentifiers.js';
import { findWordCustomXmlParent, inspectWordCustomXmlBinding, parseWordCustomXmlStores, resolveWordCustomXmlBinding, setWordCustomXmlSelectionValue, wordCustomXmlSelectionValue, } from '../../parser/customXmlBinding.js';
import { removeWordMailMergeSettings, writeWordMailMergeSettings } from './wordMailMergeSettings.js';
import { writeWordCaption, writeWordCaptionReference } from './wordCaptions.js';
import { insertWordDocument } from './wordInsertDocument.js';
import { convertWordNote } from './wordNoteConversion.js';
import { writeWordHeadingContents } from './wordContentsNative.js';
import { editWordBibliographyStyle, editBibliographySource } from './wordBibliographyEditing.js';
import { applyWordFieldEdits, flattenWordMailMergeFields } from './wordDocumentEditor.part03.js';
import { formatWordRunRange } from './runFormatting.js';
import { formatWordDate } from '../../wordFieldEvaluation.js';
import { deleteWordDrawingPlacement } from './wordDocumentEditor.part08.js';
import { setWordParagraphColumnBreak } from './paragraphSurface.js';
import { editWordStyles, isWordStyleEdit } from './wordStyleEditing.js';
import { writeWordListEdits } from './wordListEditing.js';
import { isWordTableLayoutEdit, writeWordTableLayoutEdit } from './wordTableLayoutEditing.js';
import { isWordTextSelectionEdit, writeWordTextSelectionEdit, moveWordParagraphRange, checkParagraphRemoval, preserveParagraphBoundary } from './wordTextSelection.js';
import { writeWordHyperlink } from './wordHyperlinkEditing.js';
import { patchWordCellBorderEdges } from './wordDocumentEditor.part06.js';
import { isWordTableContentEdit, writeWordTableContentEdit } from './wordTableContentEditing.js';
import { writeWordPageStory, writeWordSectionWatermarks } from './wordPageStoryEditing.js';
import { writeWordComparisonEdits } from './wordComparisonEditing.js';
import { moveWordPictureAnchor, shiftWordPictureLayer } from './wordAnchorEditing.js';
import { placeInlineImage, collectWordRemoval, replaceWordImage } from './wordDocumentEditor.part07.js';
import { isWordTextBoxCommand, writeWordTextBoxCommand } from './wordTextBoxEditing.js';
import { isWordShapeGroupCommand, writeWordShapeGrouping } from './wordShapeGrouping.js';
import { insertWordChart } from './wordDocumentEditor.part07.js';
import { editWordDiagramTree, refreshWordDiagramDrawing } from './wordDocumentEditor.part08.js';
import { pasteWordParagraphs, addWordComment, insertWordBookmark, deleteWordBookmark, updateWordComment, deleteWordComment, replyWordComment, setWordCommentResolved, validateWordCommentTextAndAuthor, createWordCommentParagraph, commentParagraphIdentifier, ensureCommentParagraphIdentifier, openCommentsExtended, ensureCommentsExtended, ensureCommentExtension, createWordCommentTask, updateWordCommentTask, undoWordCommentTaskEvent, ensureWordCommentDurableId, openCommentsIdsPart, ensureCommentsIdsPart, openDocumentTasksPart, ensureDocumentTasksPart, deleteWordCommentTaskMetadata, findDocumentTask, directChildByLocalName, evaluateDocumentTaskState, undoneDocumentTaskEventIds, validWordTaskHistory, currentDocumentTaskAnchor, commentAnchorSignedId, DOCUMENT_TASK_ACTIONS, commentTaskEvent, commentTaskAnchor, taskElement, taskAttribute, taskUserAttributes, validateCommentTaskUser, validateCommentTaskUsers, validateCommentTaskTitle, validateCommentTaskSchedule, validateCommentTaskPriority, validateCommentTaskProgress, commentTaskTimestamp, randomTaskGuid, normalizeDurableId, randomPositiveDurableId, durableIdToSignedDecimal, signedDecimalToDurableId, insertCommentBoundary, splitWordChildrenAtOffset, splitWordNodeAtOffset } from './wordDocumentEditor.part02.js';
import { protectedComplexFieldBoundary, descendantFieldControlTypes, insertWordField, updateWordField, deleteWordField, createComplexFieldNodes, fieldControlRun, fieldTextRun, enumerateWordFieldTargets, requireWordFieldTarget, insertBeforeComplexFieldBoundary, topLevelFieldChild, containsNode, setFieldText, setOptionalWordBooleanAttribute, validatedFieldInstruction, validatedFieldResult, insertWordSymbol, updateWordSymbol, deleteWordSymbol, createWordSymbolRun, setWordSymbolRunFont, requireWordSymbolAtOffset, validatedWordSymbol, wordSymbolCharacter, insertWordMath, updateWordMath, updateWordMathSlot, updateWordMathLinear, deleteWordMath, requireWordMathTarget, enumerateWordMathTargets, createWordMathExpression, validatedMathMatrix, validateMathDelimiterPair, mathTextRun, mathElement, mathAttribute, wordMathNamespace, validatedMathText, cloneWordElement, cloneOoxmlNode, wordVisibleTextLength, isMathRoot, isMathTextElement, isWordTextElement, removeWordCommentAnchors, findRelatedWordPart, validatedTextOffset, moveWordText, moveWordParagraphs, wordParagraphHasUnresolvedTextRevision, markMovedParagraph } from './wordDocumentEditor.part03.js';
import { replaceMovedParagraphKind, resolveWordRevision, resolveWordTableStructureRevision, unwrapWordMoveRange, unwrapWordMoveRevisions, collectWordMoveRanges, pairedWordMoveRevision, wordPropertyRevisionKind, resolveWordPropertyRevision, wordTrackChangesEnabled, setWordTrackChanges, setWordDocumentProtection, openWordSettingsPart, ensureWordSettingsPart, wordRevisionContainerKind, restoreRejectedDeletionText, parseWordAst, wordParagraphs, requireParagraph, requireTable, structuralWordNodeId, tableRows, requireTableRowIndex, requireTableCellPosition, replaceWordText, setWordLastRenderedPageBreaks, stripWordLastRenderedPageBreaks, literalTextMatches, wholeWordMatch, isWordCharacter, createReplacementRun, paragraphId, ensureStableParagraphIdentifiers, ensureStableContextStructuralIdentifiers, replaceEditableParagraphContent, replaceTrackedParagraphContent, replaceTrackedRunFormatting, replaceEditableParagraphNodes, assertWordNoteReferencesPreserved, assertWordDynamicBlocksPreserved, assertWordLastRenderedPageBreaksPreserved, wordLastRenderedPageBreakCountFromEdit, wordLastRenderedPageBreakCount, isWordLastRenderedPageBreakContainer, wordDynamicBlockKeysFromEdit, wordDynamicBlockKeysFromNode, isWordDynamicBlockContainer, wordDynamicBlockKindFromElementName, wordNoteReferenceKeysFromEdit, validatedWordNoteReferenceKey, wordNoteReferenceKeysFromNode, isWordNoteReferenceContainer } from './wordDocumentEditor.part04.js';
import { repositionWordProtectedZeroWidthRuns, stripWordProtectedZeroWidthRuns, splitWordCurrentNodesAtOffset, wordCurrentTextLength, commonTextAffixes, isLowSurrogate, isHighSurrogate, sliceWordTextRunEdits, wordVisibleTextValue, revisionRuns, deletedWordRun, usedWordRevisionIds, wordRevisionElement, validatedRevisionMetadata, isEditableTextContainer, containsProtectedRunContent, patchParagraphFormat, patchTabStops, patchTrackedParagraphFormat, wordPropertyState, requireListNumberingId, requireParagraphListNumberingId, ensureWordListDefinitions, ensureWordCustomListDefinition, validateWordListDefinition, findMatchingListDefinition, addNumberingPictureBullet, pruneGeneratedWordListDefinitions, referencedWordNumberingIds, isGeneratedListId, collectPictureRelationshipIds, hasInternalRelationshipTarget, findCompatibleNumbering, createListAbstract, nextNumericId, createParagraph, createEditableRunNode, validateWordStructuredInlineElementExclusivity, validateWordStoryReferenceMark, wordStoryReferenceMarkElementName, validateWordNoteSeparatorMark, wordNoteSeparatorMarkElementName, createWordMathAstExpression } from './wordDocumentEditor.part05.js';
import { importWordMathAstNode, importedMathQualifiedName, existingNamespacePrefix, stableNamespacePrefix, validXmlLocalName, validatedWordHyperlink, createRun, validateWordLastRenderedPageBreakEdit, validateWordDynamicBlockEdit, wordDynamicBlockElementName, validateWordHyphenEdit, validateWordPositionalTabEdit, validateWordRubyEdit, createWordRuby, validateWordBreakEdit, createTable, setWordTableProperties, setWordTableRowProperties, setWordTableCellProperties, patchTrackedWordProperties, patchWordTableProperties, patchWordTableRowProperties, patchWordTableCellProperties, patchWordPropertyValue, patchWordPropertyToggle, patchWordTableWidth, patchWordPointMeasure, patchWordShading, patchWordBorders, patchWordCellMargins, validatedPointValue, validatedShortToken, validatedOoxmlColor, validateWordTableTextDirection, insertWordPropertyChild, insertWordTableRow, deleteWordTableRow, insertWordTableColumn, deleteWordTableColumn, nextWordStructuralRevision, markWordTableRowRevision, markWordTableCellRevision, markWordTableColumnDeletion, mergeWordTableCells, splitWordTableCell } from './wordDocumentEditor.part06.js';
import { tableCellsForExactGridRange, tableCellAtGridColumn, setTableCellVerticalMerge, tableCellVerticalMerge, ensureWordTableGrid, tableRowGridColumnCount, tableCellGridSpan, setTableCellGridSpan, insertWordTableCellAtGridColumn, deleteWordTableCellAtGridColumn, createTableCell, validatedStructureIndex, createPageBreak, insertBodyBlock, patchSectionLayout, insertWordSectionBreak, deleteWordSectionBreak, setWordHeaderFooter, wordPageNumberField, deleteWordHeaderFooter, wordStoryReferenceInsertionIndex, insertWordNote, updateWordNote, updateWordNoteSpecialStory, nextWordSpecialNoteId, deleteWordNote, openWordNotesPart, ensureWordNotesPart, ensureWordSpecialNoteSettings, createWordNoteElement, createWordSpecialNote, requireWordNote, directWordChildrenInEngine, validatedWordNoteText, validatedWordSectionIndex, validatedPageLength, addWordImage, patchWordImageProperties, updateWordChart, updateWordChartEx } from './wordDocumentEditor.part07.js';
import { patchChartExSeriesName, ensureChartExSeriesData, patchChartExDimension, replaceChartExLevelPoints, insertBeforeDrawingChildren, updateWordDiagram, WORDPROCESSING_INK_URI, INKML_NAMESPACE, insertWordInk, updateWordInk, deleteWordInkDrawing, requireWordInkTarget, findWordInkTargets, validateWordInkEdit, createInkMlPart, patchInkMlBrush, patchInkMlTraces, inkBrushProperties, inkTraceFormatChannels, inkChannelsForTraces, inkTraceText, formatInkNumber, validatedOptionalDrawingText, updateWordLegacyDrawing, deleteWordLegacyDrawing, requireWordLegacyDrawing, patchVmlShapeStyle, vmlParentGroupCoordinateSpace, vmlGroupCoordinateSpace, parseVmlStyleDeclarations, engineVmlLayoutLength, roundVmlCoordinate, patchVmlTextBoxProperties, patchVmlTextBoxText, patchVmlWrap, patchVmlStyleAttribute, replaceWordOlePart, replaceWordOleLinkTarget, replaceWordOlePreview, replacePartRelationshipTarget, removeRelationshipAndUnusedPart, removePartIfUnreferenced, archivePartIsReferenced, sourcePartPathFromRelationships, getRelationshipId, closestAncestor, closestAncestorByLocalName, pruneEmptyLegacyContainers, validatedDrawingLength, validatedDrawingOffset, validatedDrawingRotation, validatedDrawingColor, validatedMimeType, decodeBinaryPart } from './wordDocumentEditor.part08.js';
import { safePartExtension, sanitizePartFileName, CHART_PLOT_LOCAL_NAMES, requireWordDrawing, patchChartSeriesName, patchChartSeriesValues, replaceChartCachePoints, resizeChartFormula, validateDrawingText, directDrawingChild, ensureDrawingChild, chartElement, setElementText, textNode, textContentInEngine, chartLegendPositionValue, patchDrawingPlacementAttributes, patchDrawingExtent, reorderDrawingPlacementChildren, drawingWrapElement, drawingWrapFromPlacement, drawingOffsetFromPlacement, addImageRelationship, ensurePartRelationship, relationshipTargetById, partRelationshipById, removePartRelationship, nextWordStoryPartPath, ensureWordDocumentSetting, removeWordDocumentSetting, ensureContentTypeOverride, removeContentTypeOverride, ensureImageContentType, patchValChild, patchToggleChild, patchNumericProperty, ensureWordChild, directWordChild, removeDirectWordChild, wordElement, wordValElement, wordAttribute, wordName, attribute, unqualifiedAttribute, wordRelationshipNamespace, ensureIgnorableNamespace, ensureNamespace, isWord, insertAfter, removeNode, findParent, findAncestor, visit, descendantElementsByLocalName, decodeImage, sanitizeImageName, uniquePartPath, relationshipPartPath, assertGridSize, randomWordId, deterministicWordIdentifier, pointUpdate, pointsToTwips, pointsToEmu, pointsToSignedEmu, numberValue, normalizeColor, positiveDimension, escapeXml } from './wordDocumentEditor.part09.js';
import { writeWordTheme } from './wordThemeEditing.js';

import { markLinkedFieldRefresh, writeWordLinkedFieldCache } from './wordLinkedFieldNative.js';

import { writeWordDatabaseCache } from './wordDatabaseNative.js';

import { writeWordCoverPage } from './wordCoverPage.js';
import { replaceWordFileAttachment, insertWordFileAttachment, updateWordEmbeddedFallback } from './wordEmbeddedFile.js';

const wordNamespaces = new Set([
    OOXML_NAMESPACE.wordprocessingml,
    OOXML_NAMESPACE.strictWordprocessingml,
]);

export function projectWordReviewNodes(entries, partPath, document, revisions, resolution) {
    const context = parseWordAst(document, partPath, entries);
    ensureStableContextStructuralIdentifiers(context, ensureStableParagraphIdentifiers(context));
    for (const id of new Set(revisions.map(({ id }) => id))) {
        resolveWordRevision(context, id, resolution, { projection: true });
    }
}

export function applyWordDocumentCommand(entries, command, clock, mainPartDraft, partChanges) {
    if (command.revisionDate === undefined && typeof clock?.now === 'function') {
        command = { ...command, revisionDate: clock.now().toISOString() };
    }
    const pkg = officePackageFromArchive(entries);
    const partPath = partChanges?.documentPart ?? resolveOfficeDocumentPart(pkg, 'word/document.xml');
    if (command.kind === 'word.applyBibliographyStyle') {
        if (command.source) editBibliographySource(partChanges, command.source);
        editWordBibliographyStyle(partChanges, command.stores, command.style);
        if (!command.edits.length) return;
    }
    const context = parseWordAst(mainPartDraft, partPath, entries);
    context.partChanges = partChanges;
    if (command.kind === 'word.setMailMergeSource' || command.kind === 'word.setMailMergeMappings' || command.kind === 'word.writeMailMergeRecipientRules') {
        return writeWordMailMergeSettings(entries, partPath, context, command);
    }
    if (command.kind === 'word.extractPages') return sliceWordPages(context, command.range);
    if (command.kind === 'word.appendPages') return insertWordDocument(entries,partPath,context,command);
    if (command.kind === 'word.flattenMailMergeFields') {
        ensureStableContextStructuralIdentifiers(context, ensureStableParagraphIdentifiers(context));
        flattenWordMailMergeFields(context, command.edits);
        removeWordMailMergeSettings(entries, partPath, context);
        return;
    }
    if (command.kind === 'word.setDocumentTheme') {
        return writeWordTheme(entries, partChanges, partPath, context.wordNamespace === OOXML_NAMESPACE.strictWordprocessingml, command);
    }
    if (isWordStyleEdit(command)) return editWordStyles(entries, context, command);
    if (command.kind === 'word.editPageStory') return writeWordPageStory(entries, partPath, context, command);
    if (command.kind === 'word.setHeaderFooter') return setWordHeaderFooter(entries, partPath, context, command);
    if (command.kind === 'word.deleteHeaderFooter') return deleteWordHeaderFooter(entries, partPath, context, command);
    if (command.kind === 'word.setSectionWatermark') return writeWordSectionWatermarks(entries, partPath, context, command);
    if (command.kind === 'word.setTrackChanges') return setWordTrackChanges(entries, partPath, context, command.enabled);
    if (command.kind === 'word.setDocumentProtection') return setWordDocumentProtection(entries, partPath, context, command.protection);
    if (command.kind === 'word.updateComment') return updateWordComment(entries, partPath, context, command);
    if (command.kind === 'word.setCommentResolved') return setWordCommentResolved(entries, partPath, context, command.commentId, command.resolved);
    if (command.kind === 'word.createCommentTask') return createWordCommentTask(entries, partPath, context, command, clock);
    if (command.kind === 'word.updateCommentTask') return updateWordCommentTask(entries, partPath, context, command, clock);
    if (command.kind === 'word.undoCommentTaskEvent') return undoWordCommentTaskEvent(entries, partPath, context, command, clock);
    if (command.kind === 'word.updateChart') return updateWordChart(entries, partPath, context, command);
    if (command.kind === 'word.updateInk') return updateWordInk(entries, partPath, context, command);
    if (command.kind === 'word.editLocalDiagram') return writeLocalWordDiagram(entries,partPath,context,command);
    if (command.kind === 'word.updateDiagram') return updateWordDiagram(entries, partPath, context, command);
    if (command.kind === 'word.refreshDiagramDrawing') return refreshWordDiagramDrawing(entries, partPath, context, command);
    if (['word.changeDiagramLevel','word.insertDiagramNode','word.deleteDiagramNode'].includes(command.kind))
        return editWordDiagramTree(entries, partPath, context, command);
    // Editing note text does not move the reference. Materializing structural
    // IDs in the main story here would rewrite an otherwise untouched part.
    if (command.kind === 'word.editNoteRange' || (command.kind === 'word.updateNote' && command.moveTo === undefined))
        return updateWordNote(entries, partPath, context, command);
    // A drawing replacement or geometry edit keeps every paragraph and
    // table address. Do not seed IDs in otherwise untouched body content.
    const preserveStructure=command.kind === 'word.replaceImage' || command.kind === 'word.setImageProperties';
    if (!preserveStructure)
        ensureStableContextStructuralIdentifiers(context, ensureStableParagraphIdentifiers(context));
    const trackChanges = wordTrackChangesEnabled(entries, partPath, partChanges);
    if (isWordShapeGroupCommand(command)) {
        if (trackChanges) throw new Error('请先关闭修订再组合图形');
        writeWordShapeGrouping(context, command);
        return;
    }
    const requestedListTypes = command.kind === 'word.setParagraphs'
        ? command.paragraphs.map(({ paragraphFormat }) => paragraphFormat?.listDefinition
            ? undefined
            : paragraphFormat?.listType)
        : command.kind === 'word.pasteParagraphs'
            ? command.paragraphs.map(({ paragraphFormat }) => paragraphFormat?.listDefinition
                ? undefined
                : paragraphFormat?.listType)
            : [command.kind === 'word.setParagraph'
                    || command.kind === 'word.setParagraphFormat'
                    || command.kind === 'word.splitParagraph'
                    ? command.paragraphFormat?.listDefinition
                        ? undefined
                        : command.paragraphFormat?.listType
                    : undefined];
    if (requestedListTypes.some((type) => type === 'bullet' || type === 'number')) {
        context.listNumberingIds = ensureWordListDefinitions(entries, partPath, context);
    }
    if (isWordTextSelectionEdit(command)) {
        if (trackChanges && command.kind !== 'word.replaceTextAsRevision') throw new Error('Turn off change tracking before changing Word paragraph boundaries');
        writeWordTextSelectionEdit(context, command);
        return;
    }
    if (command.kind === 'word.setHyperlinkTarget') {
        if (trackChanges) throw new Error('Turn off change tracking before editing a DOCX hyperlink');
        return writeWordHyperlink(context, requireParagraph(context, command.paragraphId), command);
    }
    if (command.kind === 'word.applyComparisonEdits') {
        writeWordComparisonEdits(context, command.edits, trackChanges, command);
        return;
    }
    if (command.kind === 'word.applyListEdits') {
        if (trackChanges) throw new Error('Turn off change tracking before editing a DOCX list');
        writeWordListEdits(context, command);
        return;
    }
    if (command.kind === 'word.setRunFormat') {
        if (!formatWordRunRange(context, requireParagraph(context, command.paragraphId), command, trackChanges)) return;
    }
    else if (command.kind === 'word.setParagraphColumnBreak') {
        if (!setWordParagraphColumnBreak(context, requireParagraph(context, command.paragraphId), command.edge, command.enabled)) return;
    }
    else if (command.kind === 'word.setParagraph') {
        const paragraph = requireParagraph(context, command.paragraphId);
        if (trackChanges) {
            replaceTrackedParagraphContent(context, paragraph, command.runs, {
                author: command.revisionAuthor,
                date: command.revisionDate,
                adjacentInsertionId: command.adjacentInsertionId,
            });
        }
        else {
            replaceEditableParagraphContent(context, paragraph, command.runs);
        }
        if (command.paragraphFormat)
            patchParagraphFormat(context, paragraph, command.paragraphFormat);
    }
    else if (command.kind === 'word.setParagraphFormat') {
        if (command.defaultTabStop !== undefined) {
            const distance = command.defaultTabStop;
            if (!Number.isFinite(distance) || distance < 0.05 || distance > 1584 || trackChanges)
                throw new RangeError('Invalid default tab stop or tracked setting change');
            const settings = ensureWordSettingsPart(entries, partPath, context);
            const target = wordSettingsContext(context,settings.root);
            if (!directWordChild(settings.root,'defaultTabStop'))
                insertWordSetting(settings.root,wordElement(target,'defaultTabStop'));
            patchValChild(target,settings.root,'defaultTabStop',String(Math.round(distance*20)));
            writeWordSettingsPart(entries,context,settings);
        }
        const paragraph = requireParagraph(context, command.paragraphId);
        if (trackChanges) {
            patchTrackedParagraphFormat(context, paragraph, command.paragraphFormat, {
                author: command.revisionAuthor,
                date: command.revisionDate,
            });
        }
        else {
            patchParagraphFormat(context, paragraph, command.paragraphFormat);
        }
    }
    else if (command.kind === 'word.setParagraphs') {
        if (command.paragraphs.length === 0 || command.paragraphs.length > 10_000) {
            throw new TypeError('DOCX multi-paragraph edit must contain between 1 and 10,000 paragraphs');
        }
        const identifiers = new Set();
        const targets = command.paragraphs.map((edit) => {
            const key = edit.paragraphId.toLowerCase();
            if (identifiers.has(key))
                throw new TypeError(`DOCX multi-paragraph edit contains a duplicate: ${edit.paragraphId}`);
            identifiers.add(key);
            return { edit, paragraph: requireParagraph(context, edit.paragraphId) };
        });
        for (const { edit, paragraph } of targets) {
            if (trackChanges) {
                const metadata = { author: command.revisionAuthor, date: command.revisionDate };
                replaceTrackedParagraphContent(context, paragraph, edit.runs, metadata);
                if (edit.paragraphFormat)
                    patchTrackedParagraphFormat(context, paragraph, edit.paragraphFormat, metadata);
            }
            else {
                replaceEditableParagraphContent(context, paragraph, edit.runs);
                if (edit.paragraphFormat)
                    patchParagraphFormat(context, paragraph, edit.paragraphFormat);
            }
        }
    }
    else if (command.kind === 'word.pasteParagraphs') {
        pasteWordParagraphs(context, entries, partPath, command);
    }
    else if (command.kind === 'word.insertParagraph') {
        insertBodyBlock(context, command.afterParagraphId, createParagraph(context, [{ text: command.text }], command.styleId ? { styleId: command.styleId } : undefined, command.paragraphId),command.position==='before');
    }
    else if (command.kind === 'word.deleteParagraph') {
        const paragraphs = wordParagraphs(context);
        if (paragraphs.length <= 1)
            throw new Error('A DOCX document must retain at least one paragraph');
        const paragraph = requireParagraph(context, command.paragraphId);
        if (wordParagraphHasUnresolvedTextRevision(context,paragraph))
            throw new Error('Resolve DOCX revisions before deleting the paragraph');
        checkParagraphRemoval(context, paragraph);
        if (wordNoteReferenceKeysFromNode(context, paragraph).length > 0) {
            throw new Error('Delete the DOCX notes before deleting a paragraph that contains note references');
        }
        if (wordDynamicBlockKeysFromNode(paragraph).length > 0) {
            throw new Error('DOCX paragraphs containing protected dynamic blocks cannot be deleted');
        }
        removeNode(context.root, paragraph);
    }
    else if (command.kind === 'word.moveText') {
        if (command.startParagraphId !== command.endParagraphId && command.newParagraphIds) {
            if (trackChanges) throw new Error('Turn off change tracking to move text across paragraphs');
            moveWordParagraphRange(context, command);
        } else moveWordText(context, command, trackChanges);
    }
    else if (command.kind === 'word.moveParagraphs') {
        moveWordParagraphs(context, command, trackChanges);
    }
    else if (command.kind === 'word.moveChapter') {
        if (trackChanges) throw new Error('Turn off change tracking before moving a DOCX chapter');
        moveWordChapter(context, command);
    }
    else if (command.kind === 'word.insertTable') {
        assertGridSize(command.rows, command.columns);
        const table = createTable(context, command.rows, command.columns, command.firstParagraphId, command);
        const paragraph = command.afterParagraphId && requireParagraph(context, command.afterParagraphId);
        const parent = paragraph && findParent(context.root, paragraph);
        if (!parent || parent === context.body) {
            insertBodyBlock(context, command.afterParagraphId, table, command.position === 'before');
        } else {
            if (!isWord(parent, 'tc')) throw new Error('Select a DOCX body or cell paragraph to insert a table');
            for (let owner = parent; owner && owner !== context.body; owner = findParent(context.root, owner)) {
                if (isWord(owner, 'sdt')) assertWordContentControlEditable(owner);
            }
            const at = parent.children.indexOf(paragraph) + Number(command.position !== 'before');
            parent.children.splice(at, 0, table);
            // A nested table at the end must still leave a place to type in its outer cell.
            if (childOoxmlElements(parent).at(-1) === table) parent.children.push(createParagraph(context, []));
        }
    }
    else if (command.kind === 'word.setTableProperties') {
        setWordTableProperties(context, requireTable(context, command.tableId), command.properties, trackChanges, { author: command.revisionAuthor, date: command.revisionDate });
    }
    else if (command.kind === 'word.setTableRowProperties') {
        const table = requireTable(context, command.tableId);
        const row = editableTableMember(table, 'row', command.rowId);
        setWordTableRowProperties(context, table, row, command.properties, trackChanges, { author: command.revisionAuthor, date: command.revisionDate });
    }
    else if (command.kind === 'word.patchTableCellBorders') {
        if (trackChanges) throw new Error('Turn off tracking before drawing Word table borders');
        const cell = editableTableMember(requireTable(context, command.tableId), 'cell', command.cellId);
        patchWordCellBorderEdges(context, cell, command.borders);
    }
    else if (command.kind === 'word.setTableCellProperties') {
        const table = requireTable(context, command.tableId);
        const cell = editableTableMember(table, 'cell', command.cellId);
        setWordTableCellProperties(context, cell, command.properties, trackChanges, { author: command.revisionAuthor, date: command.revisionDate });
    }
    else if (isWordTableContentEdit(command)) {
        writeWordTableContentEdit(context, command);
    }
    else if (isWordTableLayoutEdit(command)) {
        if (trackChanges) throw new Error('Turn off change tracking before changing DOCX table layout');
        writeWordTableLayoutEdit(context, requireTable(context, command.tableId), command);
    }
    else if (command.kind === 'word.insertTableRow') {
        const table = editableTableGrid(context, command);
        const rowIndex = requireTableRowIndex(table, command.referenceRowId);
        const inserted = insertWordTableRow(context, table, rowIndex + (command.position === 'after' ? 1 : 0), rowIndex);
        if (trackChanges) {
            markWordTableRowRevision(context, inserted, 'ins', {
                author: command.revisionAuthor,
                date: command.revisionDate,
            });
        }
    }
    else if (command.kind === 'word.deleteTableRow') {
        const table = editableTableGrid(context, command);
        const rowIndex = requireTableRowIndex(table, command.rowId);
        if (trackChanges) {
            markWordTableRowRevision(context, tableRows(table)[rowIndex], 'del', {
                author: command.revisionAuthor,
                date: command.revisionDate,
            });
        }
        else {
            deleteWordTableRow(context, table, rowIndex);
        }
    }
    else if (command.kind === 'word.insertTableColumn') {
        const table = editableTableGrid(context, command);
        const cell = requireTableCellPosition(table, command.referenceCellId);
        const span = tableCellGridSpan(cell.cell);
        const offset = validatedStructureIndex(command.gridOffset, span, true, 'gridOffset');
        const insertedCells = insertWordTableColumn(context, table, cell.gridColumnIndex + offset, offset > 0 ? cell.gridColumnIndex + offset - 1 : cell.gridColumnIndex);
        if (trackChanges) {
            if (insertedCells.length !== tableRows(table).length) {
                throw new Error('Tracked DOCX column insertion cannot split a horizontally merged cell');
            }
            markWordTableCellRevision(context, insertedCells, 'cellIns', {
                author: command.revisionAuthor,
                date: command.revisionDate,
            });
        }
    }
    else if (command.kind === 'word.deleteTableColumn') {
        const table = editableTableGrid(context, command);
        const columnIndex = requireTableCellPosition(table, command.cellId).gridColumnIndex;
        if (trackChanges) {
            markWordTableColumnDeletion(context, table, columnIndex, {
                author: command.revisionAuthor,
                date: command.revisionDate,
            });
        }
        else {
            deleteWordTableColumn(context, table, columnIndex);
        }
    }
    else if (command.kind === 'word.mergeTableCells') {
        const table = editableTableGrid(context, command);
        const start = requireTableCellPosition(table, command.startCellId);
        const end = requireTableCellPosition(table, command.endCellId);
        mergeWordTableCells(context, table, Math.min(start.rowIndex, end.rowIndex), Math.max(start.rowIndex, end.rowIndex), Math.min(start.gridColumnIndex, end.gridColumnIndex), Math.max(start.gridColumnIndex + tableCellGridSpan(start.cell) - 1, end.gridColumnIndex + tableCellGridSpan(end.cell) - 1));
    }
    else if (command.kind === 'word.splitTableCell') {
        const table = editableTableGrid(context, command);
        const cell = requireTableCellPosition(table, command.cellId);
        splitWordTableCell(context, table, cell.rowIndex, cell.gridColumnIndex, command);
    }
    else if (command.kind === 'word.insertPageBreak') {
        if (command.tableId !== undefined) {
            const table = requireTable(context, command.tableId);
            const index = context.body.children.indexOf(table);
            if (index < 0) throw new Error('Select a body table for a DOCX page break');
            context.body.children.splice(index + Number(command.position !== 'before'), 0, createPageBreak(context));
        }
        else insertBodyBlock(context, command.afterParagraphId, createPageBreak(context), command.position === 'before');
    }
    else if (command.kind === 'word.insertHardBreak') {
        const paragraph = requireParagraph(context, command.paragraphId);
        const offset = validatedTextOffset(command.offset, wordVisibleTextLength(paragraph), 'offset');
        if (!['page', 'column'].includes(command.breakType) || ![1, 2].includes(command.count)) {
            throw new TypeError('Invalid DOCX hard break');
        }
        const { before, after } = splitWordChildrenAtOffset(context, paragraph.children, offset);
        const breaks = Array.from({ length: command.count }, () => wordElement(context, 'r', [], [
            wordElement(context, 'br', [wordAttribute(context, 'type', command.breakType)]),
        ]));
        paragraph.children = [...before, ...breaks, ...after];
    }
    else if (command.kind === 'word.deleteHardBreak') {
        const paragraph = requireParagraph(context, command.paragraphId);
        const target = wordHardBreaks(paragraph, activeWordElements(context))[command.ordinal];
        if (trackChanges || findParent(context.root, paragraph) !== context.body || !target || target.kind !== command.breakType) {
            throw new Error('The DOCX break is not an editable body break');
        }
        removeNode(target.parent, target.node);
    }
    else if (command.kind === 'word.insertSectionBreak') {
        insertWordSectionBreak(context, command);
    }
    else if (command.kind === 'word.deleteSectionBreak' || command.kind === 'word.deleteSection') {
        deleteWordSectionBreak(context, command.sectionId, command.kind === 'word.deleteSection');
    }
    else if (command.kind === 'word.insertNote') {
        insertWordNote(entries, partPath, context, command);
    }
    else if (command.kind === 'word.updateNote') {
        updateWordNote(entries, partPath, context, command);
    }
    else if (command.kind === 'word.updateNoteSpecialStory') {
        updateWordNoteSpecialStory(entries, partPath, context, command);
    }
    else if (command.kind === 'word.convertFootnoteToEndnote' || command.kind === 'word.convertEndnoteToFootnote') {
        convertWordNote(entries, partPath, context, command.noteId, command.kind === 'word.convertEndnoteToFootnote');
    }
    else if (command.kind === 'word.deleteNote') {
        deleteWordNote(entries, partPath, context, command);
    }
    else if (command.kind === 'word.splitParagraph') {
        const paragraph = requireParagraph(context, command.paragraphId);
        if (trackChanges || wordParagraphHasUnresolvedTextRevision(context,paragraph))
            throw new Error('Resolve DOCX revisions before splitting the paragraph');
        if (preserveParagraphBoundary(context,command,paragraph)) return;
        assertWordNoteReferencesPreserved(context, [paragraph], [...command.beforeRuns, ...command.afterRuns]);
        assertWordDynamicBlocksPreserved([paragraph], [...command.beforeRuns, ...command.afterRuns]);
        assertWordLastRenderedPageBreaksPreserved([paragraph], [...command.beforeRuns, ...command.afterRuns]);
        replaceEditableParagraphContent(context, paragraph, command.beforeRuns, {
            noteReferencesValidated: true,
            dynamicBlocksValidated: true,
            lastRenderedPageBreaksValidated: true,
        });
        if (command.paragraphFormat)
            patchParagraphFormat(context, paragraph, command.paragraphFormat);
        const next = createParagraph(context, command.afterRuns, command.paragraphFormat, command.newParagraphId);
        const props = directWordChild(paragraph,'pPr');
        const section = props && directWordChild(props,'sectPr');
        if (section) {
            removeNode(props,section);
            ensureWordChild(context,next,'pPr',0).children.push(section);
        }
        insertAfter(context.root, paragraph, next);
    }
    else if (command.kind === 'word.mergeParagraph') {
        const first = requireParagraph(context, command.firstParagraphId);
        const second = requireParagraph(context, command.secondParagraphId);
        const parent = findParent(context.root, first);
        if (!parent || parent !== findParent(context.root, second)) {
            throw new Error('DOCX paragraphs must share a parent before they can be merged');
        }
        const firstIndex = parent.children.indexOf(first);
        const secondIndex = parent.children.indexOf(second);
        if (secondIndex <= firstIndex
            || parent.children.slice(firstIndex + 1, secondIndex).some((node) => node.kind !== 'text' || Boolean(node.value.trim()))) {
            throw new Error('DOCX paragraphs must be adjacent before they can be merged');
        }
        if (trackChanges || [first,second].some(p => wordParagraphHasUnresolvedTextRevision(context,p)))
            throw new Error('Resolve DOCX revisions before merging paragraphs');
        const props = directWordChild(first,'pPr');
        if (props && directWordChild(props,'sectPr')) throw new Error('DOCX paragraphs must be in the same section');
        if (preserveParagraphBoundary(context,command,first,second)) return;
        const endProps = directWordChild(second,'pPr');
        const section = endProps && directWordChild(endProps,'sectPr');
        if (section) ensureWordChild(context,first,'pPr',0).children.push(section);
        assertWordNoteReferencesPreserved(context, [first, second], command.runs);
        assertWordDynamicBlocksPreserved([first, second], command.runs);
        assertWordLastRenderedPageBreaksPreserved([first, second], command.runs);
        replaceEditableParagraphContent(context, first, command.runs, {
            noteReferencesValidated: true,
            dynamicBlocksValidated: true,
            lastRenderedPageBreaksValidated: true,
        });
        first.children.push(...second.children.filter((child) => !(child.kind === 'element' && isWord(child, 'pPr'))
            && !isEditableTextContainer(child)
            && !isWordNoteReferenceContainer(context, child)
            && !isWordDynamicBlockContainer(child)
            && !isWordLastRenderedPageBreakContainer(child)));
        parent.children.splice(secondIndex, 1);
    }
    else if (command.kind === 'word.insertImage') {
        const image = addWordImage(entries, partPath, context, command);
        if (command.paragraphId) {
            const paragraph = requireParagraph(context, command.paragraphId);
            placeInlineImage(context, paragraph, command.offset, image);
        } else {
            insertBodyBlock(context, command.afterParagraphId, image);
        }
    }
    else if (command.kind === 'word.replaceImage') {
        replaceWordImage(entries, partPath, context, command);
    }
    else if (command.kind === 'word.moveImageAnchor') {
        moveWordPictureAnchor(context, command);
    }
    else if (command.kind === 'word.shiftImageLayer') {
        shiftWordPictureLayer(context, command);
    }
    else if (command.kind === 'word.setImageProperties') {
        patchWordImageProperties(entries, partPath, context, command);
    }
    else if (command.kind === 'word.insertDiagram') {
        writeLocalWordDiagram(entries,partPath,context,command);
    }
    else if (command.kind === 'word.insertInk') {
        insertWordInk(entries, partPath, context, command);
    }
    else if (command.kind === 'word.insertChart') {
        insertWordChart(entries, partPath, context, command);
    }
    else if (isWordTextBoxCommand(command)) {
        writeWordTextBoxCommand(context, command);
    }
    else if (command.kind === 'word.insertDocumentContent') {
        insertWordDocument(entries,partPath,context,command);
    }
    else if (command.kind === 'word.insertFileAttachment') {
        insertWordFileAttachment(entries, partPath, context, command);
    }
    else if(command.kind==='word.replaceFileAttachment'){
        replaceWordFileAttachment(entries,partPath,context,command);
    }
    else if (command.kind === 'word.setEmbeddedObjectPreview') {
        updateWordEmbeddedFallback(entries, partPath, context, command);
    }
    else if (command.kind === 'word.updateDrawing') {
        updateWordLegacyDrawing(entries, partPath, context, command);
    }
    else if (command.kind === 'word.deleteDrawing') {
        if (!deleteWordInkDrawing(entries, partPath, context, command.drawingId)
            && !deleteWordDrawingPlacement(entries, partPath, context, command.drawingId)) {
            deleteWordLegacyDrawing(entries, partPath, context, command.drawingId);
        }
    }
    else if (command.kind === 'word.materializeAltChunk') {
        materializeWordAltChunk(entries, partPath, context, command);
    }
    else if (command.kind === 'word.deleteAltChunk') {
        deleteWordAltChunk(entries, partPath, context, command.altChunkId);
    }
    else if (command.kind === 'word.setPageBackground') {
        patchWordPageBackground(context, command.color, command, entries, partPath);
    }
    else if (command.kind === 'word.setSectionPageBorders') {
        patchWordSectionPageBorders(context, command);
    }
    else if (command.kind === 'word.setSectionLineNumbers') {
        patchWordSectionLineNumbers(context, command);
    }
    else if (command.kind === 'word.insertContentControl') {
        insertWordContentControl(entries, partPath, pkg, context, command);
    }
    else if (command.kind === 'word.insertCoverPage') {
        writeWordCoverPage(entries, pkg, context, command);
    }
    else if (command.kind === 'word.setContentControlBinding') {
        setWordContentControlBinding(entries, pkg, context, command);
    }
    else if (command.kind === 'word.updateContentControl') {
        updateWordContentControl(entries, pkg, context, command);
    }
    else if (command.kind === 'word.removeContentControl') {
        unwrapWordControl(entries,context,command);
    }
    else if (command.kind === 'word.updateContentControlOptions') {
        updateWordContentControlOptions(entries, pkg, context, command);
    }
    else if (command.kind === 'word.insertRepeatingSectionItem') {
        insertWordRepeatingSectionItem(entries, pkg, context, command);
    }
    else if (command.kind === 'word.deleteRepeatingSectionItem') {
        deleteWordRepeatingSectionItem(entries, pkg, context, command);
    }
    else if (command.kind === 'word.insertField') {
        insertWordField(context, command);
    }
    else if (command.kind === 'word.writeCaption') {
        writeWordCaption(context, command);
    }
    else if (command.kind === 'word.writeCaptionReference') {
        writeWordCaptionReference(context, command);
    }
    else if (command.kind === 'word.writeLinkedFieldCache') {
        writeWordLinkedFieldCache(entries, partPath, context, command);
    }
    else if (command.kind === 'word.writeDatabaseCache') {
        writeWordDatabaseCache(context, command);
    }
    else if (command.kind === 'word.writeHeadingContents') {
        if (command.sequenceEdits?.length) applyWordFieldEdits(context, command.sequenceEdits);
        writeWordHeadingContents(context, command);
    }
    else if (command.kind === 'word.applyFieldEdits' || command.kind === 'word.applyBibliographyStyle') {
        if (command.reference) markLinkedFieldRefresh(context, {...command.reference,revisionDate:command.revisionDate});
        applyWordFieldEdits(context, command.edits);
    }
    else if (command.kind === 'word.updateField') {
        updateWordField(context, command);
    }
    else if (command.kind === 'word.deleteField') {
        deleteWordField(context, command.fieldId);
    }
    else if (command.kind === 'word.insertSymbol') {
        insertWordSymbol(context, command);
    }
    else if (command.kind === 'word.updateSymbol') {
        updateWordSymbol(context, command);
    }
    else if (command.kind === 'word.deleteSymbol') {
        deleteWordSymbol(context, command);
    }
    else if (command.kind === 'word.insertMath' || command.kind === 'word.moveMath') {
        insertWordMath(context, command);
    }
    else if (command.kind === 'word.editMathSlot'||command.kind==='word.setMathFont'||command.kind==='word.toggleMathNumber') {
        updateWordMathSlot(context, command);
    }
    else if (command.kind === 'word.writeMathLinear') {
        updateWordMathLinear(context, command);
    }
    else if (command.kind === 'word.updateMath') {
        updateWordMath(context, command);
    }
    else if (command.kind === 'word.deleteMath') {
        deleteWordMath(context, command.mathId);
    }
    else if (command.kind === 'word.resolveRevision') {
        resolveWordRevision(context, command.revisionId, command.resolution);
    }
    else if (command.kind === 'word.resolveRevisions') {
        for (const id of command.revisionIds) {
            // Resolving an enclosing structure can remove another selected marker with it.
            resolveWordRevision(context, id, command.resolution, { allowMissing: true });
        }
    }
    else if (command.kind === 'word.setEditableRange') {
        writeWordPermissionRange(context, command);
    }
    else if (command.kind === 'word.addComment') {
        addWordComment(entries, partPath, context, command, clock);
    }
    else if (command.kind === 'word.insertBookmark') {
        insertWordBookmark(context, command);
    }
    else if (command.kind === 'word.renameBookmark') {
        deleteWordBookmark(context, command.bookmarkId, command.name);
    }
    else if (command.kind === 'word.deleteBookmark') {
        deleteWordBookmark(context, command.bookmarkId);
    }
    else if (command.kind === 'word.deleteComment') {
        deleteWordComment(entries, partPath, context, command.commentId);
    }
    else if (command.kind === 'word.replyComment') {
        replyWordComment(entries, partPath, context, command, clock);
    }
    else if (command.kind === 'word.replaceText') {
        replaceWordText(context, command);
    }
    else if (command.kind === 'word.setLastRenderedPageBreaks') {
        setWordLastRenderedPageBreaks(context, command.breaks);
    }
    else if (command.kind === 'word.setSectionLayout') {
        patchSectionLayout(context, command);
        for (const name of ['mirrorMargins','gutterAtTop','alignBordersAndEdges','bordersDoNotSurroundHeader','bordersDoNotSurroundFooter']) {
            if (command[name] === undefined) continue;
            if (typeof command[name] !== 'boolean') throw new Error('Invalid page binding setting');
            removeWordDocumentSetting(entries, partPath, context, name);
            if (command[name]) ensureWordDocumentSetting(entries, partPath, context, name);
        }
    }
    else {
        const exhaustive = command;
        throw new Error(`Unsupported DOCX edit command: ${exhaustive.kind}`);
    }
    const boundary = command.kind === 'word.deleteRepeatingSectionItem' ? 'repeating item' : 'table';
    // Both bookmark endpoints may leave together in different cells.
    // Reject a partial deletion while the edit is still transactional.
    for (const markers of context.removedBookmarks?.values() ?? []) {
        if (markers.start !== 1 || markers.end !== 1)
            throw new Error(`A DOCX bookmark crosses the deleted ${boundary} boundary or has incomplete anchors`);
    }
    // Collect complete threads only after all affected physical cells have
    // been removed. A range may span several cells of the same deleted row.
    if (context.removedComments?.size) {
        for (const markers of context.removedComments.values()) {
            if (markers.reference !== 1 || markers.start !== markers.end || markers.start > 1) {
                throw new Error(`A DOCX comment crosses the deleted ${boundary} boundary or has incomplete anchors`);
            }
        }
        deleteWordComment(entries, partPath, context, [...context.removedComments.keys()]);
    }
    pruneGeneratedWordListDefinitions(context);
    if (!preserveStructure) ensureStableContextStructuralIdentifiers(context);
}

function materializeWordAltChunk(entries, documentPartPath, context, source) {
    const { altChunkId } = source;
    const target = requireWordAltChunkTarget(entries, documentPartPath, context, altChunkId);
    if (target.partPath !== source.partPath || !Array.isArray(source.materialized))
        throw new Error('DOCX altChunk edit does not match the selected import');
    if (source.materialized.length > 100_000) {
        throw new TypeError('DOCX altChunk contains more than 100,000 materialized blocks');
    }
    if (source.materialized.some((block) => block.type === 'paragraph' && block.listType)) {
        context.listNumberingIds = ensureWordListDefinitions(entries, documentPartPath, context);
    }
    const replacement = source.materialized.length > 0
        ? source.materialized.map((block) => createAltChunkMaterializedBlock(context, block))
        : [createParagraph(context, [])];
    const index = target.parent.children.indexOf(target.element);
    if (index < 0)
        throw new Error(`DOCX altChunk parent is disconnected: ${altChunkId}`);
    target.parent.children.splice(index, 1, ...replacement);
    if (!target.shared) removeRelationshipAndUnusedPart(entries, documentPartPath, target.relationshipId, context.partChanges);
}

function deleteWordAltChunk(entries, documentPartPath, context, altChunkId) {
    const target = requireWordAltChunkTarget(entries, documentPartPath, context, altChunkId);
    const index = target.parent.children.indexOf(target.element);
    if (index < 0)
        throw new Error(`DOCX altChunk parent is disconnected: ${altChunkId}`);
    target.parent.children.splice(index, 1);
    if (!target.shared) removeRelationshipAndUnusedPart(entries, documentPartPath, target.relationshipId, context.partChanges);
}

function createAltChunkMaterializedBlock(context, block) {
    if (block.type === 'paragraph') {
        return createParagraph(context, block.runs.map(altChunkRunEdit), {
            ...(block.styleId ? { styleId: block.styleId } : {}),
            ...(block.listType ? { listType: block.listType } : {}),
        });
    }
    const columnCount = Math.max(1, ...block.rows.map((row) => row.length));
    assertGridSize(Math.max(1, block.rows.length), columnCount);
    const table = createTable(context, Math.max(1, block.rows.length), columnCount);
    const rows = childOoxmlElements(table).filter((element) => isWord(element, 'tr'));
    for (let rowIndex = 0; rowIndex < block.rows.length; rowIndex += 1) {
        const cells = childOoxmlElements(rows[rowIndex]).filter((element) => isWord(element, 'tc'));
        for (let columnIndex = 0; columnIndex < block.rows[rowIndex].length; columnIndex += 1) {
            const paragraph = childOoxmlElements(cells[columnIndex]).find((element) => isWord(element, 'p'));
            if (paragraph)
                replaceEditableParagraphContent(context, paragraph, block.rows[rowIndex][columnIndex].map(altChunkRunEdit));
        }
    }
    return table;
}

function altChunkRunEdit(run) {
    return {
        text: run.text,
        ...(run.bold === undefined ? {} : { bold: run.bold }),
        ...(run.italic === undefined ? {} : { italic: run.italic }),
        ...(run.underline === undefined ? {} : { underline: run.underline }),
        ...(run.strike === undefined ? {} : { strike: run.strike }),
        ...(run.href ? { href: run.href } : {}),
    };
}

function requireWordAltChunkTarget(entries, documentPartPath, context, altChunkId) {
    if (typeof altChunkId !== 'string' || !/^word:alt-chunk(?:-occurrence:[1-9]\d*)?:.{1,512}$/u.test(altChunkId))
        throw new TypeError(`DOCX altChunk id is invalid: ${altChunkId}`);
    const target = [...wordAltChunkTargets(context.root).values()].find(item => item.id === altChunkId);
    if (!target || !activeWordElements(context).has(target.element))
        throw new Error(`DOCX altChunk does not exist or is not unique: ${altChunkId}`);
    const { element, relationshipId, shared } = target;
    const relationship = partRelationshipById(entries, documentPartPath, relationshipId, false, context.partChanges);
    if (!relationship || ![OOXML_NAMESPACE.relationshipAttributes, OOXML_NAMESPACE.strictRelationshipAttributes]
        .some(base => relationship.type === base + '/aFChunk') || relationship.targetMode === 'External') {
        throw new Error(`DOCX altChunk relationship is invalid: ${relationshipId}`);
    }
    const parent = findParent(context.root, element);
    if (!parent)
        throw new Error(`DOCX altChunk parent does not exist: ${altChunkId}`);
    const partPath = relationshipTargetById(entries, documentPartPath, relationshipId, context.partChanges);
    if (!partPath || !entries.has(partPath))
        throw new Error(`DOCX altChunk part does not exist: ${relationshipId}`);
    return { element, parent, relationshipId, partPath, shared };
}

function insertWordContentControl(entries, documentPart, pkg, context, command) {
    if (typeof command.title !== 'string' || command.title.length > 255 || typeof command.value !== 'string' || command.value.length > 100_000) {
        throw new TypeError('DOCX content control title or value is invalid');
    }
    const existing = findOoxmlElements(context.root, context.wordNamespace, 'sdtPr');
    const used = new Set(existing.map(node => getOoxmlAttribute(directWordChild(node, 'id'), context.wordNamespace, 'val')));
    const id = nextNumericId(used, 1);
    if (command.controlType === 'group') return wrapWordControls(entries,context,command,id);
    if (command.controlType === 'repeating-section') {
        used.add(id);
        return wrapWordControls(entries, context, command, id, nextNumericId(used,1));
    }
    let kind;
    let content;
    if (command.multiline !== undefined && (typeof command.multiline !== 'boolean' || command.controlType !== 'text'))
        throw new TypeError('Only plain text controls have a multiLine flag');
    if (command.controlType === 'text') {
        if (!command.multiline && /[\r\n]/u.test(command.value))
            throw new TypeError('This DOCX content control accepts one line of text');
        kind = wordElement(context, 'text', command.multiline ? [wordAttribute(context, 'multiLine', '1')] : []);
    }
    else if (command.controlType === 'rich-text') kind = wordElement(context, 'richText');
    else if (command.controlType === 'checkbox') {
        if (typeof command.checked !== 'boolean') throw new TypeError('DOCX checkbox requires a checked state');
        const ns = OOXML_NAMESPACE.word2010;
        ensureIgnorableNamespace(context.root, 'w14', ns);
        const option = (local, value, font) => ooxmlElement(ooxmlName('w14', local, ns), [
            attribute(ooxmlName('w14', 'val', ns), value), ...(font ? [attribute(ooxmlName('w14', 'font', ns), font)] : []),
        ]);
        kind = ooxmlElement(ooxmlName('w14', 'checkbox', ns), [], [option('checked', command.checked ? '1' : '0'),
            option('checkedState', '2612', 'Segoe UI Symbol'), option('uncheckedState', '2610', 'Segoe UI Symbol')]);
        content = [createParagraph(context, [{ text: command.checked ? '☒' : '☐', fontFamily:'Segoe UI Symbol' }])];
    }
    else if (command.controlType === 'picture') {
        kind = wordElement(context, 'picture');
        content = [addWordImage(entries, documentPart, context, command)];
    }
    else if (command.controlType === 'building-block' && command.emptyPrompt !== undefined) {
        if (command.glossaryName !== undefined || command.value || !command.title.trim())
            throw new TypeError('Choose a named prompt or an existing document part');
        const prompt = validateControlPrompt(command.emptyPrompt);
        used.add(id);
        const child = nextNumericId(used, 1);
        const properties = wordElement(context, 'sdtPr', [], [
            wordValElement(context, 'alias', command.title), wordValElement(context, 'id', child),
            wordElement(context, 'showingPlcHdr'), wordElement(context, 'text'),
        ]);
        const slot = wordElement(context, 'sdt', [], [properties,
            wordElement(context, 'sdtContent', [], [createParagraph(context,[{text:prompt}])])]);
        if (!contentControlPlaceholder(entries,pkg,context,{sdt:slot},properties,prompt))
            throw new Error('Unable to store the document part prompt');
        kind = wordElement(context, 'docPartObj', [], [wordValElement(context,'docPartGallery','Quick Parts'),
            wordValElement(context,'docPartCategory','General')]);
        content = [createParagraph(context,[{text:command.title,bold:true}]),slot];
    }
    else if (command.controlType === 'building-block') {
        const glossary = parseRelationships(pkg, documentPart);
        const target = [...glossary.values()].find(rel => rel.targetMode !== 'External' && rel.type.endsWith('/glossaryDocument'))?.target;
        if (!target || !entries.has(target)) throw new Error('DOCX glossary is missing');
        const source = context.partChanges?.inspect(target) ?? parseOoxmlXml(readArchiveText(entries, target), target);
        const entry = findOoxmlElements(source, context.wordNamespace, 'docPart').find(item => {
            const name = directWordChild(directWordChild(item, 'docPartPr'), 'name');
            return getOoxmlAttribute(name, context.wordNamespace, 'val') === command.glossaryName;
        });
        const blocks = childOoxmlElements(entry && directWordChild(entry, 'docPartBody') || { children: [] });
        if (!blocks.length || blocks.some(block => !isWord(block, 'p') || childOoxmlElements(block).some(child =>
            !isWord(child, 'pPr') && (!isWord(child, 'r') || childOoxmlElements(child).some(run => !['rPr', 't', 'tab', 'br'].some(name => isWord(run, name))))))) {
            throw new Error('Choose a text-only DOCX glossary entry');
        }
        content = blocks.map(block => {
            const paragraph = createParagraph(context, []);
            paragraph.children = block.children.map(cloneOoxmlNode);
            return paragraph;
        });
        const entryProperties = directWordChild(entry, 'docPartPr');
        const category = entryProperties && directWordChild(entryProperties, 'category');
        const categoryValue = getOoxmlAttribute(category && directWordChild(category, 'name'), context.wordNamespace, 'val');
        const gallery = getOoxmlAttribute(category && directWordChild(category, 'gallery'), context.wordNamespace, 'val');
        kind = wordElement(context, 'docPartObj', [], [
            ...(gallery ? [wordValElement(context, 'docPartGallery', gallery)] : []),
            ...(categoryValue ? [wordValElement(context, 'docPartCategory', categoryValue)] : []),
        ]);
    }
    else if (command.controlType === 'date') {
        if (command.value || !command.emptyPrompt) checkedControlDate(command.value);
        const mask = command.dateFormat ?? 'yyyy-MM-dd';
        if (!['yyyy-MM-dd','yyyy年M月d日','yyyy/MM/dd','dd MMM yyyy'].includes(mask))
            throw new TypeError('Invalid DOCX date control format');
        const fullDate = command.value.length === 10 ? command.value + 'T00:00:00Z' : command.value;
        kind = wordElement(context, 'date', fullDate ? [wordAttribute(context, 'fullDate', fullDate)] : [], [
            wordValElement(context, 'dateFormat', mask),
        ]);
        if (command.value) {
            const text = formatWordDate(new Date(fullDate.slice(0,19) + 'Z'), mask, 'en-US', 'UTC');
            content = [createParagraph(context,[{text}])];
        }
    }
    else if (command.controlType === 'dropdown' || command.controlType === 'combo-box') {
        if (!Array.isArray(command.choices) || !command.choices.length || command.choices.length > 128
            || command.choices.some(value => typeof value !== 'string' || !value.length || value.length > 255)
            || !command.choices.includes(command.value) || new Set(command.choices).size !== command.choices.length) {
            throw new TypeError('DOCX dropdown options must be unique and include the initial value');
        }
        const name = command.controlType === 'dropdown' ? 'dropDownList' : 'comboBox';
        kind = wordElement(context, name, [wordAttribute(context,'lastValue',command.value)], command.choices.map(value => wordElement(context, 'listItem', [
            wordAttribute(context, 'displayText', value), wordAttribute(context, 'value', value),
        ])));
    }
    else throw new TypeError('Unsupported DOCX content control type');
    const properties = wordElement(context, 'sdtPr', [], [wordValElement(context, 'alias', command.title), wordValElement(context, 'id', id), kind]);
    const prompt = !command.value && ['text','rich-text','date'].includes(command.controlType) && command.emptyPrompt
        ? validateControlPrompt(command.emptyPrompt) : '';
    if (command.showingPlaceholder!==undefined && (typeof command.showingPlaceholder!=='boolean' || command.controlType!=='picture'))
        throw new TypeError('Only a picture control can mark the inserted drawing as its placeholder');
    if (prompt || command.showingPlaceholder)
        properties.children.splice(properties.children.indexOf(kind),0,wordElement(context,'showingPlcHdr'));
    if (command.controlType==='rich-text' && command.firstParagraphId!==undefined) {
        // Retain the original paragraphs and runs. Wrapping cannot move a
        // section break, field, tracked edit or existing control boundary.
        const siblings=context.body.children;
        const from=siblings.indexOf(requireParagraph(context,command.firstParagraphId));
        const to=siblings.indexOf(requireParagraph(context,command.lastParagraphId));
        const blocks=siblings.slice(from,to+1);
        if (from<0 || to<from || blocks.some(p=>p.kind==='element' && (
            !isWord(p,'p') || wordParagraphHasUnresolvedTextRevision(context,p) ||
            childOoxmlElements(p).some(node=>isWord(node,'pPr')
                ? directWordChild(node,'sectPr') || directWordChild(node,'pPrChange')
                : !isWord(node,'r') || childOoxmlElements(node).some(part=>
                    !['rPr','t','tab','br','cr'].some(name=>isWord(part,name)) || directWordChild(part,'rPrChange'))))))
            throw new Error('选取不含分节、修订、域、标记或对象的普通段落。');
        siblings.splice(from,blocks.length,wordElement(context,'sdt',[],[
            properties,wordElement(context,'sdtContent',[],blocks),
        ]));
        return;
    }
    const contents = wordElement(context, 'sdtContent', [], content ?? [createParagraph(context, [{ text: prompt || command.value }])]);
    insertBodyBlock(context, command.afterParagraphId, wordElement(context, 'sdt', [], [properties, contents]));
}

// Wrap complete body paragraphs (including their labels) without recreating
// any of the user's runs or control IDs. Only simple form rows may repeat.
function wrapWordControls(entries, context, command, id, itemId) {
    const grouping = command.controlType==='group';
    const root = context.body;
    const selected = [];
    const locate = controlId => {
        const target = openWordContentControl(entries, context, controlId);
        if (target.root !== context.root) throw new Error('Select DOCX controls in the main body');
        const parent = findParent(root, target.sdt);
        selected.push({parent,sdt:target.sdt});
        return root.children.indexOf(parent === root ? target.sdt : parent);
    };
    const start = locate(command.firstControlId), end = locate(command.lastControlId);
    if (start < 0 || end < start) throw new Error('按正文顺序选择起始和结束控件。');
    if (grouping && selected[0].sdt===selected[1].sdt)
        throw new Error('请选择至少两个内容控件。');
    const shared = grouping && selected[0].parent===selected[1].parent && isWord(selected[0].parent,'p');
    const container=shared ? selected[0].parent : root;
    const left=shared ? container.children.indexOf(selected[0].sdt) : start;
    const right=shared ? container.children.indexOf(selected[1].sdt) : end;
    if(left<0||right<left)throw new Error('按正文顺序选择起始和结束控件。');
    const blocks = container.children.slice(left,right+1);
    const members=[];
    const check = node => {
        if (node.kind !== 'element') return;
        if (isWord(node,'sdt')) {
            const props = directWordChild(node,'sdtPr');
            members.push(node);
            if (!['plain-text','date','checkbox','dropdown','combo-box',...(grouping?['rich-text']:[])].includes(wordContentControlType(props)))
                throw new Error('仅可将普通文本、日期、复选框和列表控件放入重复分区。');
        }
        if (['tbl','sectPr','drawing','object','pict','ins','del','moveFrom','moveTo','bookmarkStart','bookmarkEnd',
            'commentReference','commentRangeStart','commentRangeEnd','permStart','permEnd','fldChar','fldSimple','dataBinding',
            'lock','footnoteReference','endnoteReference','altChunk','customXml'].includes(node.name.localName))
            throw new Error('所选区域包含跨段标记、锁定、绑定或对象，请仅选择可重复的表单段落。');
        for (const child of node.children) check(child);
    };
    for (const block of blocks) {
        if (block.kind !== 'element') continue;
        if (!(shared && isWord(block,'r')) && !isWord(block,'p') && !isWord(block,'sdt')) throw new Error('Select only DOCX form paragraphs');
        check(block);
    }
    if (grouping) {
        if (members[0]!==selected[0].sdt || members.at(-1)!==selected[1].sdt)
            throw new Error('选区边界有其他控件，请先选中完整范围。');
        const properties=wordElement(context,'sdtPr',[],[
            ...(command.title ? [wordValElement(context,'alias',command.title)] : []),
            wordValElement(context,'id',id), wordElement(context,'group'),
        ]);
        container.children.splice(left,blocks.length,wordElement(context,'sdt',[],[
            properties,wordElement(context,'sdtContent',[],blocks),
        ]));
        return;
    }
    const ns = OOXML_NAMESPACE.word2012;
    ensureIgnorableNamespace(context.root,'w15',ns);
    const wrap = (type,identifier,children,alias) => wordElement(context,'sdt',[],[
        wordElement(context,'sdtPr',[],[
            ...(alias ? [wordValElement(context,'alias',alias)] : []),
            wordValElement(context,'id',identifier),ooxmlElement(ooxmlName('w15',type,ns),[],[]),
        ]),wordElement(context,'sdtContent',[],children),
    ]);
    const item = wrap('repeatingSectionItem',itemId,blocks);
    root.children.splice(start,blocks.length,wrap('repeatingSection',id,[item],command.title));
}

function unwrapWordControl(entries,context,command) {
    const target=openWordContentControl(entries,context,command.contentControlId);
    const {sdt,root}=target, parent=findParent(root,sdt);
    const controls=directWordChildrenInEngine(sdt,'sdtContent');
    const properties=directWordChild(sdt,'sdtPr');
    const owner=getOoxmlAttribute(directWordChild(properties,'id'),undefined,'val');
    const lock=getOoxmlAttribute(directWordChild(properties,'lock'),undefined,'val');
    if (!parent || controls.length!==1 || !owner || ['sdtLocked','sdtContentLocked'].includes(lock))
        throw new Error('Cannot remove this content control');
    // Move actual child nodes, including nested controls and their local
    // namespace declarations. Unwrapping does not flatten the displayed text.
    const index=parent.children.indexOf(sdt);
    const children=controls[0].children;
    for (const node of children) if (node.kind==='element') {
        for (const wrapper of [controls[0],sdt]) for (const attribute of wrapper.attributes) {
            if ((attribute.name.prefix==='xmlns'||attribute.name.localName==='xmlns')
                && !node.attributes.some(a=>a.name.prefix===attribute.name.prefix && a.name.localName===attribute.name.localName))
                node.attributes.push(cloneOoxmlNode(attribute));
        }
    }
    parent.children.splice(index,1,...children);
    for(const path of command.bindingParts) {
        const tree=context.partChanges.read(path);
        removeControlLinks(tree,owner);
        context.partChanges.write(path,tree);
    }
    target.write();
}

function updateWordContentControlOptions(entries, pkg, context, command) {
    const target = openWordContentControl(entries, context, command.contentControlId);
    const properties = directWordChild(target.sdt, 'sdtPr');
    if (['contentLocked','controlLocked','title','tag'].some(key=>command[key]!==undefined)) {
        const set=(name,value)=>{
            const nodes=directWordChildrenInEngine(properties,name);
            if(nodes.length>1)throw new Error('Ambiguous content control property: '+name);
            const index=properties.children.indexOf(directWordChild(properties,'id'));
            const item=nodes[0]??ensureWordChild(context,properties,name,Math.max(0,index));
            setOoxmlAttribute(item,wordName(context,'val'),value);
        };
        if(command.title!==undefined)set('alias',command.title);
        if(command.tag!==undefined)set('tag',command.tag);
        if(command.contentLocked!==undefined || command.controlLocked!==undefined){
            const lock=directWordChild(properties,'lock');
            const current=getOoxmlAttribute(lock,undefined,'val');
            const fixed=command.controlLocked??['sdtLocked','sdtContentLocked'].includes(current);
            const sealed=command.contentLocked??['contentLocked','sdtContentLocked'].includes(current);
            if (!fixed && !sealed && (!lock||lock.attributes.length===1)) {
                if (lock) removeNode(properties,lock);
            } else set('lock',sealed ? fixed?'sdtContentLocked':'contentLocked' : fixed?'sdtLocked':'unlocked');
        }
        target.write();
        return;
    }
    assertWordContentControlEditable(target.sdt);
    const list = directWordChild(properties,'dropDownList') ?? directWordChild(properties,'comboBox');
    if (!list) throw new Error('DOCX dropdown control was not found');
    const choices = command.options;
    if (!Array.isArray(choices) || choices.length < 1 || choices.length > 128 || choices.some(choice =>
        !choice || typeof choice.value !== 'string' || choice.value.length > 255
        || typeof choice.displayText !== 'string' || choice.displayText.length > 255)
        || new Set(choices.map(choice => choice.value)).size !== choices.length
        || !choices.some(choice => choice.value === command.selectedValue)) {
        throw new TypeError('DOCX dropdown choices must be unique and include the selected value');
    }
    list.children = [...list.children.filter(node => !isWord(node, 'listItem')), ...choices.map(choice =>
        wordElement(context, 'listItem', [wordAttribute(context, 'value', choice.value), wordAttribute(context, 'displayText', choice.displayText)]))];
    updateWordContentControlValue(entries, pkg, context, target, { value: command.selectedValue });
}

function setWordContentControlBinding(entries, pkg, context, command) {
    const { contentControlId, storeItemId, xpath, prefixMappings } = command;
    if (typeof storeItemId !== 'string' || typeof xpath !== 'string' || typeof prefixMappings !== 'string'
        || !xpath.trim() || xpath.length > 4096 || prefixMappings.length > 4096) {
        throw new TypeError('Invalid DOCX content control XML binding');
    }
    const target = openWordContentControl(entries, context, contentControlId);
    assertWordContentControlEditable(target.sdt);
    const properties = directWordChild(target.sdt, 'sdtPr');
    const stores = parseWordCustomXmlStores(pkg, context.partChanges?.read);
    const resolved = resolveWordCustomXmlBinding(stores, { storeItemId, xpath, prefixMappings });
    const selection = resolved?.selections[0];
    if (!selection || resolved.selections.length !== 1 || selection.kind === 'element'
        && childOoxmlElements(selection.element).length) throw new Error('Choose a single simple-content DOCX XML target at ' + xpath.trim());
    if (!['plain-text', 'date', 'checkbox', 'dropdown', 'combo-box'].includes(wordContentControlType(properties))) {
        throw new Error('This DOCX content control does not support a simple data binding');
    }
    let binding = wordControlBinding(properties);
    if (!binding) {
        binding = wordElement(context, 'dataBinding');
        const afterBinding = new Set(['label', 'tabIndex', 'equation', 'comboBox', 'date', 'docPartObj', 'docPartList',
            'dropDownList', 'picture', 'richText', 'text', 'citation', 'group', 'bibliography', 'checkbox', 'repeatingSection', 'repeatingSectionItem']);
        const position = properties.children.findIndex(node => node.kind === 'element' && afterBinding.has(node.name.localName));
        properties.children.splice(position < 0 ? properties.children.length : position, 0, binding);
    }
    if (getOoxmlAttribute(binding,context.wordNamespace,'storeItemID')?.toUpperCase()!==resolved.store.storeItemId.toUpperCase()) {
        const old=binding.attributes.find(a=>a.name.namespaceUri===bindingChecksumNamespace && a.name.localName==='storeItemChecksum');
        if(old)setOoxmlAttribute(binding,old.name,undefined);
    }
    setOoxmlAttribute(binding, wordName(context, 'storeItemID'), resolved.store.storeItemId);
    setOoxmlAttribute(binding, wordName(context, 'xpath'), xpath.trim());
    setOoxmlAttribute(binding, wordName(context, 'prefixMappings'), prefixMappings || undefined);
    updateWordContentControlValue(entries, pkg, context, target, { value: wordCustomXmlSelectionValue(selection) }, false);
}

function validateControlPrompt(value) {
    if (typeof value !== 'string' || !value.trim() || value.length>255 || !value.isWellFormed() || /[\u0000-\u001F\uFFFE\uFFFF]/u.test(value))
        throw new TypeError('A content control prompt must be one line of up to 255 characters');
    return value;
}

function updateWordContentControl(entries, pkg, mainContext, command) {
    const target = openWordContentControl(entries, mainContext, command.contentControlId);
    const formatOnly=command.range?.formatOnly===true;
    if(formatOnly && (command.newPlaceholder!==undefined || command.value!==undefined || command.checked!==undefined
        || command.range.text!==undefined && command.range.text!=='' || command.range.runs!==undefined))
        throw new TypeError('Formatting cannot replace the text or placeholder of a content control');
    if(!formatOnly || controlFormattingPermission(directWordChild(target.sdt,'sdtPr'))!==true)
        assertWordContentControlEditable(target.sdt);
    if (command.newPlaceholder !== undefined) {
        if (command.range !== undefined || command.value !== undefined || command.checked !== undefined)
            throw new TypeError('Change a placeholder separately from the filled value');
        const properties = directWordChild(target.sdt,'sdtPr');
        if (!properties || !['plain-text','rich-text','date'].includes(wordContentControlType(properties)))
            throw new Error('Select a text or date control');
        const prompt=validateControlPrompt(command.newPlaceholder);
        const marker=directWordChild(properties,'showingPlcHdr');
        const empty=marker && ['1','true','on'].includes(getOoxmlAttribute(marker,undefined,'val') ?? '1')
            || !wordVisibleTextValue(directWordChild(target.sdt,'sdtContent'));
        if (!contentControlPlaceholder(entries,pkg,mainContext,target,properties,prompt))
            throw new Error('Cannot edit the content control glossary');
        if (empty) {
            replaceWordContentControlText(target.sdt,prompt);
            const ref=directWordChild(properties,'placeholder');
            const showing=ensureWordChild(mainContext,properties,'showingPlcHdr',properties.children.indexOf(ref)+1);
            setOoxmlAttribute(showing,wordName(mainContext,'val'),undefined);
        }
        target.write();
        return;
    }
    updateWordContentControlValue(entries, pkg, mainContext, target, command);
}

// Preserve an authored fallback even when the source only stores its text
// in sdtContent. Use a native glossary part so clearing still works after a
// cold open. Never persist an entered value as the placeholder.
function contentControlPlaceholder(entries, pkg, context, target, properties, replacement) {
    const parts = context.partChanges;
    const reference = directWordChild(properties,'placeholder');
    const marker = directWordChild(properties,'showingPlcHdr');
    const showing = marker && ['1','true','on'].includes(getOoxmlAttribute(marker,undefined,'val') ?? '1');
    if (!showing && !reference && replacement===undefined) return;
    const document = parts.documentPart;
    const directory = path.posix.dirname(document);
    const existing = [...parseRelationships(pkg,document).values()].find(rel=>
        rel.targetMode !== 'External' && rel.type.endsWith('/glossaryDocument'))?.target;
    const file = existing ?? uniquePartPath(entries,path.posix.join(directory,'glossary'),'document.xml');
    const tree = existing && parts.has(existing) ? parts.read(file) : undefined;
    if (existing && !tree) return;
    const root = tree?.children.find(node=>node.kind==='element' && isWord(node,'glossaryDocument'))
        ?? wordElement(context,'glossaryDocument');
    const nameOf = entry => getOoxmlAttribute(directWordChild(directWordChild(entry,'docPartPr') ?? entry,'name'),undefined,'val');
    const group = ensureWordChild(context,root,'docParts');
    const items = childOoxmlElements(group).filter(node=>isWord(node,'docPart'));
    if (reference && replacement===undefined) {
        const name = getOoxmlAttribute(directWordChild(reference,'docPart'),undefined,'val');
        const matches = items.filter(entry=>name && nameOf(entry)===name);
        const body = matches.length===1 && directWordChild(matches[0],'docPartBody');
        return body ? wordVisibleTextValue(body) : undefined;
    }
    const source = directWordChild(target.sdt,'sdtContent');
    const value = replacement ?? (source && wordVisibleTextValue(source));
    if (!value) return;
    let name = 'MokrewPlaceholder' + (getOoxmlAttribute(directWordChild(properties,'id'),undefined,'val') ?? items.length);
    while (items.some(item=>nameOf(item)===name)) name+='_';
    ensureNamespace(root,context.wordPrefix,context.wordNamespace);
    const paragraph = wordElement(context,'p',[],[createEditableRunNode(context,{text:value})]);
    group.children.push(wordElement(context,'docPart',[],[
        wordElement(context,'docPartPr',[],[wordValElement(context,'name',name)]),
        wordElement(context,'docPartBody',[],[paragraph]),
    ]));
    if (!existing) {
        ensureContentTypeOverride(entries,'/'+file,'application/vnd.openxmlformats-officedocument.wordprocessingml.document.glossary+xml',parts);
        ensurePartRelationship(entries,document,wordRelationshipNamespace(context)+'/glossaryDocument',
            path.posix.relative(directory,file),undefined,parts);
    }
    parts.write(file,tree ?? {kind:'document',children:[root]});
    // Never mutate a glossary entry shared with other controls.
    if (reference) setOoxmlAttribute(ensureWordChild(context,reference,'docPart'),wordName(context,'val'),name);
    else {
        const index=properties.children.findIndex(node=>node.kind==='element' &&
            ['temporary','showingPlcHdr','dataBinding','label','tabIndex','text','date','richText'].includes(node.name.localName));
        properties.children.splice(index<0 ? properties.children.length : index,0,
            wordElement(context,'placeholder',[],[wordValElement(context,'docPart',name)]));
    }
    return value;
}

function checkedControlDate(value) {
    const match = /^(\d{4})-(\d\d)-(\d\d)(?:T(?:[01]\d|2[0-3]):[0-5]\d:[0-5]\d(?:\.\d+)?(?:Z|[+-](?:0\d|1[0-3]):[0-5]\d|[+-]14:00)?)?$/u.exec(value);
    const day = match && new Date(value.slice(0,10)+'T00:00:00Z');
    if (!match || match[1]==='0000' || !Number.isFinite(day.getTime()) || day.toISOString().slice(0,10)!==value.slice(0,10))
        throw new TypeError('DOCX content control requires a valid calendar date');
}

// The Agent addresses a block control by the visible offsets of its story.
// A paragraph owns its runs and pPr. Never give its surrounding sdtContent
// (or a neighbouring control) to the run editor as if it were a paragraph.
function controlRangeOwner(content, multiline, range) {
    const nodes = childOoxmlElements(content);
    if (!nodes.some(node=>isWord(node,'p'))) return { owner:content, current:wordVisibleTextValue(content), range };
    if (!nodes.every(node=>isWord(node,'p'))) throw new Error('Select a paragraph inside the content control');
    const values = nodes.map(wordVisibleTextValue);
    const separator = multiline ? '\n' : '';
    const current = values.join(separator);
    const start = validatedTextOffset(range.startOffset, current.length, 'startOffset');
    const end = validatedTextOffset(range.endOffset, current.length, 'endOffset');
    let base = 0;
    for (const [index,value] of values.entries()) {
        const limit = base + value.length;
        if (start>=base && end>=start && end<=limit) return { owner:nodes[index], current,
            range:{...range,startOffset:start-base,endOffset:end-base} };
        base = limit + separator.length;
    }
    throw new Error('Select text within one content control paragraph');
}

// The plain-text value covers authored tabs and line breaks as well as
// text. Replacing w:t nodes alone leaves old separators behind. Keep existing
// paragraph IDs, properties and run formatting wherever a paragraph survives.
function replaceMultilineControl(context, content, value) {
    if (!content) throw new Error('DOCX content control content is missing');
    const nodes = childOoxmlElements(content);
    const paragraphs = nodes.filter(node => isWord(node,'p'));
    if (paragraphs.length && paragraphs.length !== nodes.length)
        throw new Error('Select a paragraph inside the content control');
    const owners = paragraphs.length ? paragraphs : [content];
    const texts = owners.map(wordVisibleTextValue);
    if (texts.join('\n') === value) return;
    let offset = 0;
    for (const [index, owner] of owners.entries()) {
        if (offset > value.length) {
            // Never silently delete an anchor, section or other opaque object.
            if (childOoxmlElements(owner).some(node => isWord(node,'pPr')
                ? directWordChild(node,'sectPr') || directWordChild(node,'pPrChange')
                : !isWord(node,'r') || childOoxmlElements(node).some(part =>
                    !['rPr','t','br','cr','tab'].some(name => isWord(part,name)) || directWordChild(part,'rPrChange'))))
                throw new Error('Cannot remove a protected DOCX content control paragraph');
            removeNode(content, owner);
            continue;
        }
        const separator = index + 1 < owners.length ? value.indexOf('\n',offset) : -1;
        const end = separator < 0 ? value.length : separator;
        writeWordTextSelectionEdit(context, { kind:'word.editTextSelection', startOffset:0, endOffset:texts[index].length,
            text:value.slice(offset,end), keepEmptyFormat:true }, owner);
        offset = end + 1;
    }
}

function updateWordContentControlValue(entries, pkg, mainContext, target, command, writeLinkedValue = true) {
    const properties = directWordChild(target.sdt, 'sdtPr');
    if (!properties)
        throw new Error('DOCX content control properties are missing');
    const type = wordContentControlType(properties);
    const binding = wordControlBinding(properties);
    if (type === 'rich-text' && binding?.name.namespaceUri === OOXML_NAMESPACE.word2012) {
        throw new Error('暂不支持同步绑定到 XML 的富文本控件，原文和数据源已保留。');
    }
    if (type === 'repeating-section' || type === 'repeating-section-item' || type === 'group' || type === 'building-block') {
        throw new Error(`DOCX ${type} content is edited through its child controls`);
    }
    if (type === 'picture')
        throw new Error('DOCX picture content controls require an image replacement command');
    if (command.value === undefined && command.checked === undefined && command.range === undefined) {
        throw new TypeError('DOCX content control update requires a value or checked state');
    }
    if (command.value !== undefined && typeof command.value !== 'string') throw new TypeError('Invalid DOCX control value');
    if (command.value !== undefined && command.value.length > 1_000_000) {
        throw new TypeError('DOCX content control value must not exceed 1,000,000 characters');
    }
    const edit = command.range;
    const plain = directWordChild(properties, 'text');
    const flag = plain?.attributes.find(({ name }) => name.localName === 'multiLine'
        && (wordNamespaces.has(name.namespaceUri) || !name.namespaceUri));
    const multiline = type === 'rich-text' || wordBoolean(flag?.value, plain?.name.namespaceUri) === true;
    const content = directWordChild(target.sdt, 'sdtContent');
    if (edit && (!content || !['text', 'plain-text', 'rich-text'].includes(type))) {
        throw new Error('Select an editable text content control');
    }
    const selection = edit ? controlRangeOwner(content,multiline,edit) : undefined;
    if (edit?.newParagraphId!==undefined) {
        if (type!=='rich-text' || !isWord(selection.owner,'p') || binding || edit.formatOnly || edit.text ||
            typeof edit.newParagraphId!=='string' || command.value!==undefined || command.checked!==undefined ||
            directWordChild(properties,'showingPlcHdr'))
            throw new Error('Select an editable rich-text paragraph to split');
        writeWordTextSelectionEdit(mainContext,{kind:'word.splitAtSelection',startOffset:selection.range.startOffset,
            endOffset:selection.range.endOffset,newParagraphId:edit.newParagraphId},selection.owner);
        target.write();
        return;
    }
    if (edit?.formatOnly === true) {
        if (type !== 'rich-text') throw new Error('Select a rich text content control to change formatting');
        formatWordRunRange(mainContext, selection.owner, selection.range, false);
        target.write();
        return;
    }
    const current = selection?.current ?? '';
    let storedValue = command.value ?? '';
    if (multiline && type === 'plain-text') storedValue = storedValue.replace(/\r\n?/gu, '\n');
    if (!multiline && type === 'plain-text' && /[\r\n]/u.test(storedValue))
        throw new Error('This DOCX content control accepts one line of text');
    if (edit) {
        const start = validatedTextOffset(edit.startOffset, current.length, 'startOffset');
        const end = validatedTextOffset(edit.endOffset, current.length, 'endOffset');
        if (end < start || typeof edit.text !== 'string') throw new TypeError('Invalid content control text range');
        const inserts = edit.text.replace(/\r\n?/gu, '\n');
        if (!multiline && /\n/u.test(inserts)) {
            throw new Error('This DOCX content control accepts one line of text');
        }
        storedValue = current.slice(0, start) + inserts + current.slice(end);
        if (storedValue.length > 1_000_000) throw new RangeError('DOCX content control value exceeds 1,000,000 characters');
    }
    const fallback = contentControlPlaceholder(entries,pkg,mainContext,target,properties) ??
        (!storedValue && type==='date' && command.emptyPrompt && !directWordChild(properties,'placeholder')
            ? contentControlPlaceholder(entries,pkg,mainContext,target,properties,validateControlPrompt(command.emptyPrompt)) : undefined);
    let displayValue = storedValue, checkboxFont, selectedOption = false;
    if (type === 'checkbox') {
        const checked = command.checked ?? parseContentControlBoolean(command.value);
        storedValue = checked ? 'true' : 'false';
        ({ text: displayValue, font: checkboxFont } = patchWordCheckbox(properties, checked));
    }
    else if (command.checked !== undefined) {
        throw new TypeError('DOCX checked state is only valid for checkbox content controls');
    }
    else if (type === 'dropdown' || type === 'combo-box') {
        const list = directWordChild(properties, type === 'dropdown' ? 'dropDownList' : 'comboBox');
        const item = list ? childOoxmlElements(list).find((candidate) => (candidate.name.localName === 'listItem'
            && getOoxmlAttribute(candidate, undefined, 'value') === storedValue)) : undefined;
        if (type === 'dropdown' && !item && storedValue !== '') {
            throw new Error(`DOCX dropdown value is not one of its declared items: ${storedValue}`);
        }
        displayValue = item
            ? getOoxmlAttribute(item, undefined, 'displayText') ?? storedValue
            : storedValue;
        // Empty may be the actual key of a list entry. Only a clear with no
        // matching entry restores the placeholder and drops the last key.
        selectedOption = !!item;
        if (list && !storedValue && !selectedOption) list.attributes=list.attributes.filter(a=>a.name.localName!=='lastValue');
        else if (list) setExistingOrWordAttribute(list, 'lastValue', storedValue);
    }
    else if (type === 'date') {
        const date = directWordChild(properties, 'date');
        if (date && !storedValue) date.attributes=date.attributes.filter(a=>a.name.localName!=='fullDate');
        else if (date) {
            checkedControlDate(storedValue);
            const initial = getOoxmlAttribute(date, undefined, 'fullDate');
            if (/^\d{4}-\d\d-\d\d$/u.test(storedValue)) {
                const time = initial?.match(/T\d\d:\d\d:\d\d(?:\.\d+)?(?:Z|[+-]\d\d:\d\d)?$/u)?.[0] ?? 'T00:00:00Z';
                storedValue += time;
            }
            setExistingOrWordAttribute(date, 'fullDate', storedValue);
            const mask = getOoxmlAttribute(directWordChild(date, 'dateFormat'), undefined, 'val');
            const locale = getOoxmlAttribute(directWordChild(date, 'lid'), undefined, 'val') || 'en-US';
            const clock = storedValue.match(/^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d/u)?.[0];
            if (clock && mask) {
                const calendarDate = new Date(clock + 'Z');
                if (Number.isFinite(calendarDate.getTime())) {
                    try { displayValue = formatWordDate(calendarDate, mask, locale, 'UTC') }
                    catch { displayValue = formatWordDate(calendarDate, mask, 'en-US', 'UTC') }
                }
            }
        }
    }
    const showPlaceholder = storedValue === '' && !selectedOption && fallback;
    if (showPlaceholder) displayValue=fallback;
    if (edit && !showPlaceholder) {
        const { startOffset, endOffset, text } = selection.range;
        if (edit.runs && (type!=='rich-text' || !Array.isArray(edit.runs) || edit.runs.map(run=>run.text).join('')!==text)) {
            throw new Error('The content control does not accept this formatted text');
        }
        const style = edit.runs ? {runs:edit.runs,styleMode:edit.styleMode}
            : type === 'rich-text' && edit.format ? { runs: [{ text, format: edit.format }], styleMode: 'destination' } : { text };
        writeWordTextSelectionEdit(mainContext, { kind: 'word.editTextSelection', startOffset, endOffset, ...style }, selection.owner);
    } else if (multiline && type === 'plain-text') {
        replaceMultilineControl(mainContext, content, displayValue);
    } else replaceWordContentControlText(target.sdt, displayValue);
    if (checkboxFont) setCheckboxFallbackFont(target.sdt, checkboxFont);
    const placeholder = directWordChild(properties, 'showingPlcHdr');
    if (showPlaceholder) {
        const ref = directWordChild(properties,'placeholder');
        const marker = ensureWordChild(mainContext,properties,'showingPlcHdr',properties.children.indexOf(ref)+1);
        setOoxmlAttribute(marker,wordName(mainContext,'val'),undefined);
    } else if (placeholder) removeNode(properties, placeholder);
    if (binding && type !== 'rich-text' && writeLinkedValue) {
        const rawBinding = wordDataBinding(binding);
        const stores = parseWordCustomXmlStores(pkg, mainContext.partChanges?.read);
        const resolved = resolveWordCustomXmlBinding(stores, rawBinding);
        if (!resolved) {
            throw new Error(`DOCX content control binding is disconnected: ${rawBinding.xpath ?? '(missing XPath)'}`);
        }
        const itemIndex = repeatingSectionItemIndex(target.root, target.sdt);
        const selection = resolved.selections[itemIndex ?? 0];
        if (!selection)
            throw new Error('DOCX content control binding did not resolve the repeated item');
        // Resolve aliases against the same XML draft. Comparing the XPath
        // string would miss prefix aliases and mix adjoining repeat items.
        const roots = new Map([[target.partPath,target]]);
        for (const id of mainContext.partChanges?.boundControlIds?.() ?? []) {
            const path=id.slice('word:content-control:'.length,id.lastIndexOf(':'));
            if (!roots.has(path)) roots.set(path,openWordContentControl(entries,mainContext,id));
        }
        for (const story of roots.values()) {
            for (const sdt of descendantElementsByLocalName(story.root,'sdt')) {
                if (sdt===target.sdt || !isWord(sdt,'sdt')) continue;
                const props=directWordChild(sdt,'sdtPr');
                const ref=props && wordControlBinding(props);
                if (!ref || !['plain-text','date','checkbox','dropdown','combo-box'].includes(wordContentControlType(props))) continue;
                const peer=inspectWordCustomXmlBinding(stores,wordDataBinding(ref)).resolved;
                const slot=peer?.selections[repeatingSectionItemIndex(story.root,sdt)??0];
                if (!slot || slot.kind!==selection.kind || slot.element!==selection.element || slot.attribute!==selection.attribute) continue;
                assertWordContentControlEditable(sdt);
                story.changed=true;
                updateWordContentControlValue(entries,pkg,mainContext,{...story,sdt,write:()=>{}},{value:storedValue},false);
            }
        }
        setWordCustomXmlSelectionValue(selection, storedValue);
        for (const story of roots.values()) if (story!==target && story.changed) story.write();
        writeWordContentControlPart(entries, mainContext, resolved.store.partPath, resolved.store.document);
    }
    target.write();
}

function prepareRepeatingSectionEdit(target, command, pkg, mainContext) {
    const repeating = requireWordRepeatingSection(target.sdt);
    assertRepeatingSectionItemMutationAllowed(repeating.properties);
    const items = wordRepeatingSectionItems(repeating.content);
    assertArrayIndex(command.itemIndex, items.length, 'repeating section item');
    if (items.length !== childOoxmlElements(repeating.content).filter(child => isWord(child, 'sdt')).length)
        throw new Error('DOCX repeating section contains an unexpected control');
    for (let owner = target.sdt; owner; owner = findParent(target.root, owner)) {
        if (isWord(owner, 'sdt')) assertWordContentControlEditable(owner);
    }
    const resolved = resolveRepeatingSectionBinding(pkg, repeating.properties, mainContext.partChanges?.read);
    if (resolved && (resolved.selections.length !== items.length || resolved.selections.some(node => node.kind !== 'element')))
        throw new Error('DOCX repeating-section binding must resolve exactly one XML element for each item');
    return { repeating, items, resolved };
}

function insertWordRepeatingSectionItem(entries, pkg, mainContext, command) {
    const target = openWordContentControl(entries, mainContext, command.contentControlId);
    const { repeating, items, resolved } = prepareRepeatingSectionEdit(target, command, pkg, mainContext);
    const sourceItem = items[command.itemIndex];
    const clone = cloneOoxmlNode(sourceItem);
    renumberClonedContentControls(target.root, clone);
    ensureIgnorableNamespace(target.root, 'w14', OOXML_NAMESPACE.word2010);
    visit(clone, node => {
        if (isWord(node,'p') || isWord(node,'tr')) reidentifyWordText(node);
        if (node.name.namespaceUri === clone.name.namespaceUri && ['tbl','tr','tc'].includes(node.name.localName)
            && getOoxmlAttribute(node,OOXML_NAMESPACE.mokrewWordIdentifiers,'id'))
            setOoxmlAttribute(node,ooxmlName('eink','id',OOXML_NAMESPACE.mokrewWordIdentifiers), nextDocumentIdentifierBytes(16).toString('hex'));
        reidentifyWordDrawing(node);
    });
    if (command.copy!==undefined && typeof command.copy!=='boolean') throw new TypeError('Invalid repeating section copy option');
    if (command.copy!==true) clearClonedRepeatingSectionItem(clone);
    // Media relationships may be shared. Drawing identities must remain unique.
    const drawings=descendantElementsByLocalName(target.root,'docPr');
    const used=new Set(drawings.map(n=>getOoxmlAttribute(n,undefined,'id')));
    let next=1;
    for(const n of descendantElementsByLocalName(clone,'docPr')){
        const attr=n.attributes.find(a=>a.name.localName==='id'&&!a.name.namespaceUri);
        if(!attr)continue;
        while(used.has(String(next)))next++;
        setOoxmlAttribute(n,attr.name,String(next++));
    }
    remapCopiedDrawingExtensions([clone]);
    const sourceIndex = repeating.content.children.indexOf(sourceItem);
    repeating.content.children.splice(sourceIndex + (command.position === 'after' ? 1 : 0), 0, clone);
    if (resolved) {
        const sourceSelection = resolved.selections[command.itemIndex];
        const customParent = findWordCustomXmlParent(resolved.store.document, sourceSelection.element);
        if (!customParent)
            throw new Error('DOCX repeating-section custom XML parent is missing');
        const customIndex = customParent.children.indexOf(sourceSelection.element);
        const customClone = cloneOoxmlNode(sourceSelection.element);
        if (command.copy!==true) clearCustomXmlLeafValues(customClone);
        customParent.children.splice(customIndex + (command.position === 'after' ? 1 : 0), 0, customClone);
        writeWordContentControlPart(entries, mainContext, resolved.store.partPath, resolved.store.document);
    }
    target.write();
}

function deleteWordRepeatingSectionItem(entries, pkg, mainContext, command) {
    const target = openWordContentControl(entries, mainContext, command.contentControlId);
    const { repeating, items, resolved } = prepareRepeatingSectionEdit(target, command, pkg, mainContext);
    // Insertion clones a real item, including its nested controls and mappings.
    // Removing the only template would leave an uneditable, disconnected group.
    if (items.length === 1)
        throw new Error('重复区域需要保留一条记录作为模板。可直接修改这条记录，或先添加新记录，再删除原记录。');
    const item = items[command.itemIndex];
    collectWordRemoval(mainContext, item, 'repeating item');
    if (resolved) {
        const selection = resolved.selections[command.itemIndex];
        const customParent = findWordCustomXmlParent(resolved.store.document, selection.element);
        if (!customParent)
            throw new Error('DOCX repeating-section custom XML parent is missing');
        customParent.children.splice(customParent.children.indexOf(selection.element), 1);
        writeWordContentControlPart(entries, mainContext, resolved.store.partPath, resolved.store.document);
    }
    repeating.content.children.splice(repeating.content.children.indexOf(item), 1);
    target.write();
}

function openWordContentControl(entries, mainContext, contentControlId) {
    const prefix = 'word:content-control:';
    if (!contentControlId.startsWith(prefix))
        throw new TypeError(`Invalid DOCX content control id: ${contentControlId}`);
    const value = contentControlId.slice(prefix.length);
    const separator = value.lastIndexOf(':');
    if (separator <= 0 || separator === value.length - 1) {
        throw new TypeError(`Invalid DOCX content control id: ${contentControlId}`);
    }
    const partPath = value.slice(0, separator);
    const id = value.slice(separator + 1);
    const isMainDocument = partPath === mainContext.partPath;
    if (!isMainDocument && !(mainContext.partChanges?.has(partPath) ?? entries.has(partPath)))
        throw new Error(`DOCX content control part was not found: ${partPath}`);
    const document = isMainDocument
        ? mainContext.document
        : mainContext.partChanges?.read(partPath) ?? parseOoxmlXml(readArchiveText(entries, partPath), partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root)
        throw new Error(`DOCX content control part root is missing: ${partPath}`);
    const controls = descendantElementsByLocalName(root, 'sdt')
        .filter((sdt) => wordNamespaces.has(sdt.name.namespaceUri));
    const sdt = controls.find((candidate) => (getOoxmlAttribute(directWordChild(directWordChild(candidate, 'sdtPr') ?? candidate, 'id'), undefined, 'val') === id));
    if (!sdt)
        throw new Error(`DOCX content control was not found: ${contentControlId}`);
    return {
        document,
        root,
        sdt,
        partPath,
        write: () => {
            if (!isMainDocument)
                writeWordContentControlPart(entries, mainContext, partPath, document);
        },
    };
}

function writeWordContentControlPart(entries, context, partPath, tree) {
    if (context.partChanges) context.partChanges.write(partPath, tree);
    else writeArchiveText(entries, partPath, serializeOoxmlXml(tree));
}

function wordContentControlType(properties) {
    const types = [
        ['text', 'plain-text'], ['richText', 'rich-text'], ['checkbox', 'checkbox'],
        ['date', 'date'], ['dropDownList', 'dropdown'], ['comboBox', 'combo-box'],
        ['picture', 'picture'], ['group', 'group'], ['citation', 'citation'],
        ['equation', 'equation'], ['docPartObj', 'building-block'], ['repeatingSection', 'repeating-section'],
        ['repeatingSectionItem', 'repeating-section-item'],
    ];
    if (!properties)
        return 'other';
    return types.find(([localName]) => {
        const ns = localName === 'checkbox' ? OOXML_NAMESPACE.word2010
            : localName.startsWith('repeating') ? OOXML_NAMESPACE.word2012 : properties.name.namespaceUri;
        return childOoxmlElements(properties, ns, localName).length > 0;
    })?.[1] ?? 'rich-text';
}

// A column action operates on every row, even when its reference cell
// belongs to a different row. Check controls at the affected coordinates.
function editableTableGrid(context, command) {
    const table = requireTable(context, command.tableId);
    const controls = new Map();
    const rows = wordTableMembers(table, 'tr', controls);
    const wrappedCells = rows.some(row => childOoxmlElements(row).some(child => isWord(child, 'sdt') || isWord(child, 'customXml')));
    if (!controls.size && !wrappedCells) return table;
    const rowIndex = command.rowId || command.referenceRowId
        ? requireTableRowIndex(table, command.rowId ?? command.referenceRowId) : undefined;
    const column = command.kind === 'word.deleteTableColumn' || command.kind === 'word.insertTableColumn'
        ? requireTableCellPosition(table, command.cellId ?? command.referenceCellId).gridColumnIndex : undefined;
    const grid = directWordChild(table, 'tblGrid');
    const count = grid && childOoxmlElements(grid).filter(n => isWord(n, 'gridCol')).length;
    const check = member => {
        for (const owner of controls.get(member) ?? []) assertWordContentControlEditable(owner);
    };
    for (const [index, row] of rows.entries()) {
        if (rowIndex !== undefined && index !== rowIndex) continue;
        check(row);
        if (command.kind === 'word.insertTableRow') continue;
        const cells = wordTableMembers(row, 'tc', controls);
        if (column !== undefined) {
            const target = tableCellAtGridColumn(row, column, count || undefined);
            if (target) check(target.cell);
        } else for (const cell of cells) check(cell);
    }
    return table;
}

function editableTableMember(table, kind, id) {
    const controls = new Map();
    const target = id.toLowerCase();
    for (const row of wordTableMembers(table, 'tr', controls)) {
        const cells = kind === 'row' ? [row] : wordTableMembers(row, 'tc', controls);
        for (const member of cells) {
            const key = getOoxmlAttribute(member, OOXML_NAMESPACE.mokrewWordIdentifiers, 'id');
            if (!key || 'word:' + kind + ':' + key.toLowerCase() !== target) continue;
            for (const owner of controls.get(row) ?? []) assertWordContentControlEditable(owner);
            if (member !== row) for (const owner of controls.get(member) ?? []) assertWordContentControlEditable(owner);
            return member;
        }
    }
    throw new Error('DOCX table ' + kind + ' was not found: ' + id);
}

function assertWordContentControlEditable(sdt) {
    const lock = getOoxmlAttribute(directWordChild(directWordChild(sdt, 'sdtPr') ?? sdt, 'lock'), undefined, 'val');
    if (lock === 'contentLocked' || lock === 'sdtContentLocked') {
        throw new Error('DOCX content control content is locked');
    }
}

function parseContentControlBoolean(value) {
    const normalized = value?.trim().toLowerCase();
    if (normalized && ['1', 'true', 'on', 'yes'].includes(normalized))
        return true;
    if (normalized !== undefined && ['0', 'false', 'off', 'no', ''].includes(normalized))
        return false;
    throw new TypeError(`DOCX checkbox value is not boolean: ${value ?? ''}`);
}

function patchWordCheckbox(properties, checkedValue) {
    const ns = OOXML_NAMESPACE.word2010;
    const checkbox = properties && childOoxmlElements(properties, ns, 'checkbox')[0];
    if (!checkbox) throw new Error('DOCX checkbox properties are missing');
    let checked = childOoxmlElements(checkbox, ns, 'checked')[0];
    // MS-DOCX CT_SdtCheckbox: checked is optional, before both symbols.
    if (!checked) {
        checked = ooxmlElement(ooxmlName(checkbox.name.prefix, 'checked', ns));
        checkbox.children.unshift(checked);
    }
    setOoxmlAttribute(checked, ooxmlName(checked.name.prefix, 'val', ns), checkedValue ? '1' : '0');
    const state = childOoxmlElements(checkbox, ns, checkedValue ? 'checkedState' : 'uncheckedState')[0];
    const raw = getOoxmlAttribute(state, ns, 'val');
    const point = /^[0-9a-f]{4}$/iu.test(raw) ? Number.parseInt(raw, 16) : 0;
    const text = point >= 32 && (point < 0xd800 || point > 0xdfff && point < 0xfffe)
        ? String.fromCodePoint(point) : checkedValue ? '☒' : '☐';
    return { text, font: getOoxmlAttribute(state, ns, 'font') || 'MS Gothic' };
}

function setCheckboxFallbackFont(sdt, family) {
    const content = directWordChild(sdt, 'sdtContent');
    const run = descendantElementsByLocalName(content, 'r').find(element =>
        wordNamespaces.has(element.name.namespaceUri) && directWordChild(element, 't'));
    if (!run) return;
    const name = local => ooxmlName(run.name.prefix, local, run.name.namespaceUri);
    let props = directWordChild(run, 'rPr');
    if (!props) run.children.unshift(props = ooxmlElement(name('rPr')));
    let fonts = directWordChild(props, 'rFonts');
    if (!fonts) {
        const style = directWordChild(props, 'rStyle');
        props.children.splice(style ? props.children.indexOf(style) + 1 : 0, 0, fonts = ooxmlElement(name('rFonts')));
    }
    const theme = new Set(['asciiTheme','hAnsiTheme','eastAsiaTheme','cstheme']);
    fonts.attributes = fonts.attributes.filter(a => a.name.namespaceUri !== run.name.namespaceUri || !theme.has(a.name.localName));
    for (const key of ['ascii','hAnsi','eastAsia','cs']) setOoxmlAttribute(fonts, name(key), family);
}

function setExistingOrWordAttribute(element, localName, value) {
    const attribute = element.attributes.find(({ name }) => name.localName === localName);
    if (attribute)
        attribute.value = value;
    else
        element.attributes.push({
            name: ooxmlName(element.name.prefix, localName, element.name.namespaceUri),
            value,
        });
}

function replaceWordContentControlText(sdt, value) {
    const content = directWordChild(sdt, 'sdtContent');
    if (!content)
        throw new Error('DOCX content control content is missing');
    const textElements = descendantElementsByLocalName(content, 't')
        .filter((element) => wordNamespaces.has(element.name.namespaceUri));
    if (textElements.length === 0) {
        const container = descendantElementsByLocalName(content, 'p')
            .find((element) => wordNamespaces.has(element.name.namespaceUri)) ?? content;
        const text = ooxmlElement(ooxmlName(sdt.name.prefix, 't', sdt.name.namespaceUri), [], [{ kind: 'text', value }]);
        container.children.push(ooxmlElement(ooxmlName(sdt.name.prefix, 'r', sdt.name.namespaceUri), [], [text]));
        return;
    }
    textElements.forEach((text, index) => {
        text.children = [{ kind: 'text', value: index === 0 ? value : '' }];
    });
}

function wordDataBinding(binding) {
    const storeItemId = getOoxmlAttribute(binding, undefined, 'storeItemID');
    const xpath = getOoxmlAttribute(binding, undefined, 'xpath');
    const prefixMappings = getOoxmlAttribute(binding, undefined, 'prefixMappings');
    return {
        ...(storeItemId ? { storeItemId } : {}),
        ...(xpath ? { xpath } : {}),
        ...(prefixMappings ? { prefixMappings } : {}),
    };
}

function repeatingSectionItemIndex(root, target) {
    let current = target;
    while (current) {
        if (isWord(current, 'sdt') && wordContentControlType(directWordChild(current, 'sdtPr')) === 'repeating-section-item') {
            let ancestor = findParent(root, current);
            while (ancestor) {
                if (isWord(ancestor, 'sdt') && wordContentControlType(directWordChild(ancestor, 'sdtPr')) === 'repeating-section') {
                    return wordRepeatingSectionItems(directWordChild(ancestor, 'sdtContent')).indexOf(current);
                }
                ancestor = findParent(root, ancestor);
            }
        }
        current = findParent(root, current);
    }
    return undefined;
}

function requireWordRepeatingSection(sdt) {
    const properties = directWordChild(sdt, 'sdtPr');
    const content = directWordChild(sdt, 'sdtContent');
    if (!properties || !content || wordContentControlType(properties) !== 'repeating-section') {
        throw new Error('DOCX content control is not a repeating section');
    }
    return { properties, content };
}

function wordRepeatingSectionItems(content) {
    return childOoxmlElements(content).filter((element) => (isWord(element, 'sdt')
        && wordContentControlType(directWordChild(element, 'sdtPr')) === 'repeating-section-item'));
}

function assertRepeatingSectionItemMutationAllowed(properties) {
    if (!wordRepeatedSection(properties).allowInsertDelete) {
        throw new Error('DOCX repeating section is locked against item insertion and deletion');
    }
}

function assertArrayIndex(index, length, label) {
    if (!Number.isSafeInteger(index) || index < 0 || index >= length) {
        throw new RangeError(`DOCX ${label} index is out of range: ${index}`);
    }
}

function resolveRepeatingSectionBinding(pkg, properties, readData) {
    const binding = wordControlBinding(properties);
    if (!binding)
        return undefined;
    const resolved = resolveWordCustomXmlBinding(parseWordCustomXmlStores(pkg, readData), wordDataBinding(binding));
    if (!resolved)
        throw new Error('DOCX repeating-section binding is disconnected');
    return resolved;
}

function renumberClonedContentControls(root, clone) {
    const used = new Set();
    let next = 1;
    for (const sdt of descendantElementsByLocalName(root, 'sdt')) {
        const id = directWordChild(directWordChild(sdt, 'sdtPr') ?? sdt, 'id');
        const value = Number(getOoxmlAttribute(id, undefined, 'val'));
        if (Number.isSafeInteger(value) && value >= 0) {
            used.add(value);
            next = Math.max(next, value + 1);
        }
    }
    for (const sdt of [clone, ...descendantElementsByLocalName(clone, 'sdt')]) {
        if (!isWord(sdt, 'sdt')) continue;
        // Missing source IDs are optional in Word. Only the copy receives new
        // persisted IDs so its children can be addressed after a cold open.
        const create = name => ooxmlElement(ooxmlName(sdt.name.prefix, name, sdt.name.namespaceUri), [], []);
        let properties = directWordChild(sdt, 'sdtPr');
        if (!properties) {
            properties = create('sdtPr');
            sdt.children.unshift(properties);
        }
        let id = directWordChild(properties, 'id');
        if (!id) {
            id = create('id');
            const index = properties.children.findIndex(child => child.kind === 'element'
                && !['rPr', 'alias', 'tag'].some(name => isWord(child, name)));
            properties.children.splice(index < 0 ? properties.children.length : index, 0, id);
        }
        if (next > 0x7fffffff) next = 1;
        while (used.has(next)) next++;
        used.add(next);
        setExistingOrWordAttribute(id, 'val', String(next++));
    }
}

function clearClonedRepeatingSectionItem(item) {
    for (const sdt of descendantElementsByLocalName(item, 'sdt')) {
        if (!isWord(sdt, 'sdt'))
            continue;
        const properties = directWordChild(sdt, 'sdtPr');
        const type = wordContentControlType(properties);
        if (['repeating-section-item','repeating-section','group','picture','building-block'].includes(type)) continue;
        if (type === 'checkbox') {
            const {text,font} = patchWordCheckbox(properties, false);
            replaceWordContentControlText(sdt, text);
            if (font) setCheckboxFallbackFont(sdt,font);
            continue;
        }
        const date = directWordChild(properties,'date');
        const list = directWordChild(properties,'dropDownList') ?? directWordChild(properties,'comboBox');
        if (date) date.attributes=date.attributes.filter(a=>a.name.localName!=='fullDate');
        if (list) list.attributes=list.attributes.filter(a=>a.name.localName!=='lastValue');
        replaceWordContentControlText(sdt, '');
    }
}

function clearCustomXmlLeafValues(element) {
    const children = childOoxmlElements(element);
    if (children.length === 0) {
        element.children = element.children.filter((node) => node.kind !== 'text' && node.kind !== 'cdata');
        element.children.push({ kind: 'text', value: '' });
        for (const attribute of element.attributes) {
            if (attribute.name.namespaceUri && attribute.name.namespaceUri !== 'http://www.w3.org/2000/xmlns/')
                continue;
            if (attribute.name.prefix === 'xmlns' || attribute.name.qualifiedName === 'xmlns')
                continue;
            attribute.value = '';
        }
        return;
    }
    for (const child of children)
        clearCustomXmlLeafValues(child);
}
export { wordNamespaces, materializeWordAltChunk, deleteWordAltChunk, createAltChunkMaterializedBlock, altChunkRunEdit, requireWordAltChunkTarget, updateWordContentControl, insertWordRepeatingSectionItem, deleteWordRepeatingSectionItem, openWordContentControl, wordContentControlType, assertWordContentControlEditable, parseContentControlBoolean, patchWordCheckbox, setExistingOrWordAttribute, replaceWordContentControlText, wordDataBinding, repeatingSectionItemIndex, requireWordRepeatingSection, wordRepeatingSectionItems, assertRepeatingSectionItemMutationAllowed, assertArrayIndex, resolveRepeatingSectionBinding, renumberClonedContentControls, clearClonedRepeatingSectionItem, clearCustomXmlLeafValues };
