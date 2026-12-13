// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.docx/src/docxRuntime/engine/wordDocumentEditor.part03.mjs
import { readWordInteractiveField } from '../../wordInteractiveFields.js';
import { scanWordParagraphFields, wordFieldText, wordFieldValue } from '../../wordFieldNodes.js';
import { activeWordElements } from './wordDocumentEditor.part04.js';
import { replaceWordMathLinear } from '../../wordMathLinear.js';
import { isEmptyMathArgument, isWordMathRoot, wordMathRoots } from '../../wordMathStructure.js';
import * as path from 'node:path';
import { resolveOfficeDocumentPart, resolveRelationshipTarget } from '@mokrew/document/opc/projection/xml';
import { OOXML_NAMESPACE, childOoxmlElements, findOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/index';
import { createOoxmlPartLookup, officePackageFromArchive, readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { syntheticWordParagraphId } from '../../wordIdentifiers.js';
import { findWordCustomXmlParent, parseWordCustomXmlStores, resolveWordCustomXmlBinding, setWordCustomXmlSelectionValue, } from '../../parser/customXmlBinding.js';
import { parseWordAltChunkSource, } from '../../parser/wordAltChunk.js';
import { wordNamespaces, applyWordDocumentCommand, materializeWordAltChunk, deleteWordAltChunk, createAltChunkMaterializedBlock, altChunkRunEdit, requireWordAltChunkTarget, updateWordContentControl, insertWordRepeatingSectionItem, deleteWordRepeatingSectionItem, openWordContentControl, wordContentControlType, assertWordContentControlEditable, parseContentControlBoolean, patchWordCheckbox, setExistingOrWordAttribute, replaceWordContentControlText, wordDataBinding, repeatingSectionItemIndex, requireWordRepeatingSection, wordRepeatingSectionItems, assertRepeatingSectionItemMutationAllowed, assertArrayIndex, resolveRepeatingSectionBinding, renumberClonedContentControls, clearClonedRepeatingSectionItem, clearCustomXmlLeafValues } from './wordDocumentEditor.part01.js';
import { pasteWordParagraphs, addWordComment, deleteWordComment, replyWordComment, setWordCommentResolved, validateWordCommentTextAndAuthor, createWordCommentParagraph, commentParagraphIdentifier, ensureCommentParagraphIdentifier, openCommentsExtended, ensureCommentsExtended, ensureCommentExtension, createWordCommentTask, updateWordCommentTask, undoWordCommentTaskEvent, ensureWordCommentDurableId, openCommentsIdsPart, ensureCommentsIdsPart, openDocumentTasksPart, ensureDocumentTasksPart, deleteWordCommentTaskMetadata, findDocumentTask, directChildByLocalName, evaluateDocumentTaskState, undoneDocumentTaskEventIds, validWordTaskHistory, currentDocumentTaskAnchor, commentAnchorSignedId, DOCUMENT_TASK_ACTIONS, commentTaskEvent, commentTaskAnchor, taskElement, taskAttribute, taskUserAttributes, validateCommentTaskUser, validateCommentTaskUsers, validateCommentTaskTitle, validateCommentTaskSchedule, validateCommentTaskPriority, validateCommentTaskProgress, commentTaskTimestamp, randomTaskGuid, normalizeDurableId, randomPositiveDurableId, durableIdToSignedDecimal, signedDecimalToDurableId, insertCommentBoundary, splitWordChildrenAtOffset, splitWordNodeAtOffset } from './wordDocumentEditor.part02.js';
import { replaceMovedParagraphKind, resolveWordRevision, resolveWordTableStructureRevision, unwrapWordMoveRange, unwrapWordMoveRevisions, collectWordMoveRanges, pairedWordMoveRevision, wordPropertyRevisionKind, resolveWordPropertyRevision, wordTrackChangesEnabled, setWordTrackChanges, openWordSettingsPart, ensureWordSettingsPart, wordRevisionContainerKind, restoreRejectedDeletionText, parseWordAst, wordParagraphs, requireParagraph, requireTable, structuralWordNodeId, tableRows, requireTableRowIndex, requireTableCellPosition, replaceWordText, setWordLastRenderedPageBreaks, stripWordLastRenderedPageBreaks, literalTextMatches, wholeWordMatch, isWordCharacter, createReplacementRun, paragraphId, ensureStableParagraphIdentifiers, ensureStableContextStructuralIdentifiers, replaceEditableParagraphContent, replaceTrackedParagraphContent, replaceTrackedRunFormatting, replaceEditableParagraphNodes, assertWordNoteReferencesPreserved, assertWordDynamicBlocksPreserved, assertWordLastRenderedPageBreaksPreserved, wordLastRenderedPageBreakCountFromEdit, wordLastRenderedPageBreakCount, isWordLastRenderedPageBreakContainer, wordDynamicBlockKeysFromEdit, wordDynamicBlockKeysFromNode, isWordDynamicBlockContainer, wordDynamicBlockKindFromElementName, wordNoteReferenceKeysFromEdit, validatedWordNoteReferenceKey, wordNoteReferenceKeysFromNode, isWordNoteReferenceContainer } from './wordDocumentEditor.part04.js';
import { repositionWordProtectedZeroWidthRuns, stripWordProtectedZeroWidthRuns, splitWordCurrentNodesAtOffset, wordCurrentTextLength, commonTextAffixes, isLowSurrogate, isHighSurrogate, sliceWordTextRunEdits, wordVisibleTextValue, revisionRuns, deletedWordRun, usedWordRevisionIds, wordRevisionElement, validatedRevisionMetadata, isEditableTextContainer, containsProtectedRunContent, patchParagraphFormat, patchTabStops, patchTrackedParagraphFormat, wordPropertyState, requireListNumberingId, requireParagraphListNumberingId, ensureWordListDefinitions, ensureWordCustomListDefinition, validateWordListDefinition, findMatchingListDefinition, addNumberingPictureBullet, pruneGeneratedWordListDefinitions, referencedWordNumberingIds, isGeneratedListId, collectPictureRelationshipIds, hasInternalRelationshipTarget, findCompatibleNumbering, createListAbstract, nextNumericId, createParagraph, createEditableRunNode, validateWordStructuredInlineElementExclusivity, validateWordStoryReferenceMark, wordStoryReferenceMarkElementName, validateWordNoteSeparatorMark, wordNoteSeparatorMarkElementName, createWordMathAstExpression } from './wordDocumentEditor.part05.js';
import { importWordMathAstNode, importedMathQualifiedName, existingNamespacePrefix, stableNamespacePrefix, validXmlLocalName, validatedWordHyperlink, createRun, validateWordLastRenderedPageBreakEdit, validateWordDynamicBlockEdit, wordDynamicBlockElementName, validateWordHyphenEdit, validateWordPositionalTabEdit, validateWordRubyEdit, createWordRuby, validateWordBreakEdit, createTable, setWordTableProperties, setWordTableRowProperties, setWordTableCellProperties, patchTrackedWordProperties, patchWordTableProperties, patchWordTableRowProperties, patchWordTableCellProperties, patchWordPropertyValue, patchWordPropertyToggle, patchWordTableWidth, patchWordPointMeasure, patchWordShading, patchWordBorders, patchWordCellMargins, validatedPointValue, validatedShortToken, validatedOoxmlColor, validateWordTableTextDirection, insertWordPropertyChild, insertWordTableRow, deleteWordTableRow, insertWordTableColumn, deleteWordTableColumn, nextWordStructuralRevision, markWordTableRowRevision, markWordTableCellRevision, markWordTableColumnDeletion, mergeWordTableCells, splitWordTableCell } from './wordDocumentEditor.part06.js';
import { tableCellsForExactGridRange, tableCellAtGridColumn, setTableCellVerticalMerge, tableCellVerticalMerge, ensureWordTableGrid, tableRowGridColumnCount, tableCellGridSpan, setTableCellGridSpan, insertWordTableCellAtGridColumn, deleteWordTableCellAtGridColumn, createTableCell, validatedStructureIndex, createPageBreak, insertBodyBlock, patchSectionLayout, insertWordSectionBreak, deleteWordSectionBreak, setWordHeaderFooter, wordPageNumberField, deleteWordHeaderFooter, wordStoryReferenceInsertionIndex, insertWordNote, updateWordNote, updateWordNoteSpecialStory, nextWordSpecialNoteId, deleteWordNote, openWordNotesPart, ensureWordNotesPart, ensureWordSpecialNoteSettings, createWordNoteElement, createWordSpecialNote, requireWordNote, directWordChildrenInEngine, validatedWordNoteText, validatedWordSectionIndex, validatedPageLength, addWordImage, patchWordImageProperties, updateWordChart, updateWordChartEx } from './wordDocumentEditor.part07.js';
import { patchChartExSeriesName, ensureChartExSeriesData, patchChartExDimension, replaceChartExLevelPoints, insertBeforeDrawingChildren, updateWordDiagram, WORDPROCESSING_INK_URI, INKML_NAMESPACE, insertWordInk, updateWordInk, deleteWordInkDrawing, requireWordInkTarget, findWordInkTargets, validateWordInkEdit, createInkMlPart, patchInkMlBrush, patchInkMlTraces, inkBrushProperties, inkTraceFormatChannels, inkChannelsForTraces, inkTraceText, formatInkNumber, validatedOptionalDrawingText, updateWordLegacyDrawing, deleteWordLegacyDrawing, requireWordLegacyDrawing, patchVmlShapeStyle, vmlParentGroupCoordinateSpace, vmlGroupCoordinateSpace, parseVmlStyleDeclarations, engineVmlLayoutLength, roundVmlCoordinate, patchVmlTextBoxProperties, patchVmlTextBoxText, patchVmlWrap, patchVmlStyleAttribute, replaceWordOlePart, replaceWordOleLinkTarget, replaceWordOlePreview, replacePartRelationshipTarget, removeRelationshipAndUnusedPart, removePartIfUnreferenced, archivePartIsReferenced, sourcePartPathFromRelationships, getRelationshipId, closestAncestor, closestAncestorByLocalName, pruneEmptyLegacyContainers, validatedDrawingLength, validatedDrawingOffset, validatedDrawingRotation, validatedDrawingColor, validatedMimeType, decodeBinaryPart } from './wordDocumentEditor.part08.js';
import { safePartExtension, sanitizePartFileName, CHART_PLOT_LOCAL_NAMES, requireWordDrawing, patchChartSeriesName, patchChartSeriesValues, replaceChartCachePoints, resizeChartFormula, validateDrawingText, directDrawingChild, ensureDrawingChild, chartElement, setElementText, textNode, textContentInEngine, chartLegendPositionValue, patchDrawingPlacementAttributes, patchDrawingExtent, reorderDrawingPlacementChildren, drawingWrapElement, drawingWrapFromPlacement, drawingOffsetFromPlacement, addImageRelationship, ensurePartRelationship, relationshipTargetById, partRelationshipById, removePartRelationship, nextWordStoryPartPath, ensureWordDocumentSetting, removeWordDocumentSetting, ensureContentTypeOverride, removeContentTypeOverride, ensureImageContentType, patchValChild, patchToggleChild, patchNumericProperty, ensureWordChild, directWordChild, removeDirectWordChild, wordElement, wordValElement, wordAttribute, wordName, attribute, unqualifiedAttribute, wordRelationshipNamespace, ensureIgnorableNamespace, ensureNamespace, isWord, insertAfter, removeNode, findParent, findAncestor, visit, descendantElementsByLocalName, decodeImage, sanitizeImageName, uniquePartPath, relationshipPartPath, assertGridSize, randomWordId, deterministicWordIdentifier, pointUpdate, pointsToTwips, pointsToEmu, pointsToSignedEmu, numberValue, normalizeColor, positiveDimension, escapeXml } from './wordDocumentEditor.part09.js';

function protectedComplexFieldBoundary(context, children, offset, textLength = wordVisibleTextLength) {
    const stack = [];
    const ranges = [];
    let visibleOffset = 0;
    for (let index = 0; index < children.length; index += 1) {
        const child = children[index];
        const childLength = textLength(child);
        for (const type of descendantFieldControlTypes(context, child)) {
            if (type === 'begin') {
                stack.push({ startIndex: index, startOffset: visibleOffset });
            }
            else if (type === 'end') {
                const begin = stack.pop();
                if (begin) {
                    ranges.push({
                        ...begin,
                        endIndex: index,
                        endOffset: visibleOffset + childLength,
                    });
                }
            }
        }
        visibleOffset += childLength;
    }
    for (const range of ranges) {
        // A zero-width field has a single unambiguous insertion point before it.
        if (offset === range.startOffset)
            return range.startIndex;
        if (offset === range.endOffset)
            return range.endIndex + 1;
        if (offset > range.startOffset && offset < range.endOffset) {
            throw new Error('DOCX field results are atomic; update the field instead of splitting its result');
        }
    }
    return undefined;
}

function descendantFieldControlTypes(context, node) {
    if (node.kind !== 'element')
        return [];
    const values = [];
    if (isWord(node, 'fldChar')) {
        const value = getOoxmlAttribute(node, context.wordNamespace, 'fldCharType');
        if (value === 'begin' || value === 'separate' || value === 'end')
            values.push(value);
    }
    for (const child of node.children)
        values.push(...descendantFieldControlTypes(context, child));
    return values;
}

function insertWordField(context, command) {
    const paragraph = requireParagraph(context, command.paragraphId);
    const offset = validatedTextOffset(command.offset, wordVisibleTextLength(paragraph), 'offset');
    const instruction = validatedFieldInstruction(command.instruction);
    const result = validatedFieldResult(command.result);
    const nodes = command.representation === 'simple'
        ? [wordElement(context, 'fldSimple', [
                wordAttribute(context, 'instr', instruction),
                ...(command.locked ? [wordAttribute(context, 'fldLock', '1')] : []),
                ...(command.dirty ? [wordAttribute(context, 'dirty', '1')] : []),
            ], [createRun(context, { text: result })])]
        : createComplexFieldNodes(context, instruction, result, command);
    const split = splitWordChildrenAtOffset(context, paragraph.children, offset);
    if (command.representation === 'simple' && /^(?:REF|PAGEREF|NOTEREF)\s/iu.test(instruction)) {
        const visible = node => wordVisibleTextLength(node) > 0;
        const adjacent = split.before.findLast(visible) ?? split.after.find(visible);
        const properties = adjacent && isWord(adjacent, 'r') && directWordChild(adjacent, 'rPr');
        if (properties) {
            const format = cloneOoxmlNode(properties);
            format.children = format.children.filter(node => node.kind !== 'element' || !isWord(node, 'rPrChange'));
            if (format.children.length) nodes[0].children[0].children.unshift(format);
        }
    }
    paragraph.children = [...split.before, ...nodes, ...split.after];
}

function updateWordField(context, command, target = requireWordFieldTarget(context, command.fieldId)) {
    const instruction = command.instruction === undefined
        ? undefined
        : validatedFieldInstruction(command.instruction);
    const result = command.result === undefined
        ? undefined
        : validatedFieldResult(command.result);
    if (target.kind === 'simple') {
        if (instruction !== undefined) {
            setOoxmlAttribute(target.field, wordName(context, 'instr'), instruction);
        }
        setOptionalWordBooleanAttribute(context, target.field, 'fldLock', command.locked);
        setOptionalWordBooleanAttribute(context, target.field, 'dirty', command.dirty);
        if (result !== undefined) {
            if (target.resultTexts.length) {
                replaceWordCachedFieldResult(context, target, result);
            } else if (result) target.field.children.push(createRun(context, { text: result }));
        }
        return;
    }
    setOptionalWordBooleanAttribute(context, target.begin, 'fldLock', command.locked);
    setOptionalWordBooleanAttribute(context, target.begin, 'dirty', command.dirty);
    if (instruction !== undefined) {
        if (target.instructionTexts.length > 0) {
            setFieldText(target.instructionTexts[0], instruction, true);
            for (const extra of target.instructionTexts.slice(1))
                setFieldText(extra, '', true);
        }
        else {
            insertBeforeComplexFieldBoundary(target, fieldTextRun(context, 'instrText', instruction), target.separate ?? target.end);
        }
    }
    if (result !== undefined) {
        if (target.resultTexts.length > 0) {
            replaceWordCachedFieldResult(context, target, result);
        }
        else if (result) {
            if (!target.separate) {
                insertBeforeComplexFieldBoundary(target, fieldControlRun(context, 'separate'), target.end);
            }
            insertBeforeComplexFieldBoundary(target, createRun(context, { text: result }), target.end);
        }
    }
}

function replaceWordCachedFieldResult(context, target, result) {
    const [first, ...rest] = target.resultTexts;
    if (!/[\n\t]/u.test(result) && [first, ...rest].every(node => isWord(node, 't') || isWord(node, 'delText'))) {
        setFieldText(first, result, true);
        for (const extra of rest) setFieldText(extra, '', false);
        return;
    }
    const parent = findParent(target.paragraph, first);
    if (!parent) throw new Error('DOCX field cache became detached');
    const deleted = isWord(first, 'delText');
    const content = createRun(context, { text: result }).children;
    if (deleted) {
        for (const node of content) if (isWord(node, 't')) node.name = wordName(context, 'delText');
    }
    parent.children.splice(parent.children.indexOf(first), 1, ...content);
    for (const extra of rest) removeNode(target.paragraph, extra);
}

function deleteWordField(context, fieldId, target = requireWordFieldTarget(context, fieldId)) {
    if (target.kind === 'simple') {
        removeNode(context.root, target.field);
        return;
    }
    const start = topLevelFieldChild(target.paragraph, target.begin);
    const end = topLevelFieldChild(target.paragraph, target.end);
    const startIndex = target.paragraph.children.indexOf(start);
    const endIndex = target.paragraph.children.indexOf(end);
    if (startIndex < 0 || endIndex < startIndex) {
        throw new Error(`DOCX complex field range is invalid: ${fieldId}`);
    }
    target.paragraph.children.splice(startIndex, endIndex - startIndex + 1);
}

function createComplexFieldNodes(context, instruction, result, state) {
    if (state.marker === true && /^XE(?:\s|$)/iu.test(instruction)) {
        const runs = [fieldControlRun(context, 'begin', state), fieldTextRun(context, 'instrText', instruction),
            fieldControlRun(context, 'end')];
        for (const run of runs) run.children.unshift(wordElement(context, 'rPr', [], [wordElement(context, 'vanish')]));
        return runs;
    }
    return [
        fieldControlRun(context, 'begin', state),
        fieldTextRun(context, 'instrText', instruction),
        fieldControlRun(context, 'separate'),
        createRun(context, { text: result }),
        fieldControlRun(context, 'end'),
    ];
}

function fieldControlRun(context, type, state = {}) {
    return wordElement(context, 'r', [], [wordElement(context, 'fldChar', [
            wordAttribute(context, 'fldCharType', type),
            ...(state.locked ? [wordAttribute(context, 'fldLock', '1')] : []),
            ...(state.dirty ? [wordAttribute(context, 'dirty', '1')] : []),
        ])]);
}

function fieldTextRun(context, localName, value) {
    return wordElement(context, 'r', [], [wordElement(context, localName, [
            attribute(ooxmlName('xml', 'space', OOXML_NAMESPACE.xml), 'preserve'),
        ], [{ kind: 'text', value }])]);
}

function fieldTargets(paragraph, active) {
    return scanWordParagraphFields(paragraph, node => active.has(node)).fields.map(field => ({
        ...field, paragraph,
        ...(field.kind === 'complex' ? { instructionTexts: field.instructionParts.filter(part => part.kind !== 'complex') } : {}),
    }));
}

function enumerateWordFieldTargets(context) {
    const active = activeWordElements(context);
    return wordParagraphs(context).filter(paragraph => active.has(paragraph)).flatMap(paragraph => fieldTargets(paragraph, active));
}

function requireWordFieldTarget(context, fieldId) {
    const match = /^word:field:(\d+)$/u.exec(fieldId.trim());
    const index = match ? Number(match[1]) : Number.NaN;
    const target = Number.isSafeInteger(index) ? enumerateWordFieldTargets(context)[index] : undefined;
    if (!target) throw new Error(`DOCX field was not found: ${fieldId}`);
    return target;
}

export function applyWordFieldEdits(context, edits) {
    const active = activeWordElements(context);
    const paragraphs = new Map();
    for (const [index, paragraph] of wordParagraphs(context).entries()) {
        if (active.has(paragraph)) paragraphs.set(paragraphId(paragraph, index).toLowerCase(), paragraph);
    }
    const fields = new Map();
    for (const edit of edits) {
        const { paragraphId, ordinal, instruction, remove, changes } = edit;
        const key = paragraphId.toLowerCase();
        const paragraph = paragraphs.get(key);
        if (!paragraph) throw new Error(`DOCX field paragraph was not found: ${paragraphId}`);
        if (!fields.has(key)) fields.set(key, fieldTargets(paragraph, active));
        const target = fields.get(key)[ordinal];
        const start = target?.kind === 'simple' ? target.field : target?.begin;
        const source = target?.kind === 'simple' ? wordFieldValue(target.field, 'instr')
            : target?.instructionTexts.map(wordFieldText).join('');
        if (!start || source?.trim() !== instruction) throw new Error('DOCX field changed before it could be updated');
        const locked = /^(?:1|on|true)$/iu.test(wordFieldValue(start, 'fldLock') ?? '');
        if (remove) deleteWordField(context, '', target);
        else if (!locked || changes.locked === false || changes.instruction === undefined && changes.result === undefined) {
            updateWordField(context, changes, target);
            if (changes.answerBookmark) {
                const interactive = readWordInteractiveField(instruction);
                if (interactive?.kind !== 'ask' || interactive.bookmark !== changes.answerBookmark) throw new Error('Invalid DOCX prompt bookmark');
                bindWordFieldAnswer(context, paragraph, target, ordinal, interactive.bookmark);
            }
        } else throw new Error('Unlock the DOCX field before changing its contents');
    }
}

function bindWordFieldAnswer(context, paragraph, target, ordinal, name) {
    const updated = fieldTargets(paragraph, activeWordElements(context))[ordinal];
    const results = new Set(updated?.resultTexts ?? []);
    const runs = new Set([...results].map(node => findParent(paragraph, node)).filter(node => node && isWord(node, 'r')));
    for (const run of runs) {
        if (!run.children.every(node => node.kind === 'element' && (isWord(node, 'rPr') || isWord(node, 'fldChar') || results.has(node)))) continue;
        const props = ensureWordChild(context, run, 'rPr', 0);
        const hidden = ensureWordChild(context, props, 'vanish');
        setOoxmlAttribute(hidden, wordName(context, 'val'), '1');
    }
    const starts = findOoxmlElements(context.root, context.wordNamespace, 'bookmarkStart');
    if (starts.some(node => (getOoxmlAttribute(node, context.wordNamespace, 'name') ?? '').toLowerCase() === name.toLowerCase())) return;
    const ids = new Set([...starts, ...findOoxmlElements(context.root, context.wordNamespace, 'bookmarkEnd')]
        .map(node => getOoxmlAttribute(node, context.wordNamespace, 'id')));
    const id = nextNumericId(ids, 0);
    const first = topLevelFieldChild(paragraph, target.kind === 'simple' ? target.field : target.begin);
    const last = topLevelFieldChild(paragraph, target.kind === 'simple' ? target.field : target.end);
    const begin = wordElement(context, 'bookmarkStart', [wordAttribute(context, 'id', id), wordAttribute(context, 'name', name)]);
    const end = wordElement(context, 'bookmarkEnd', [wordAttribute(context, 'id', id)]);
    paragraph.children.splice(paragraph.children.indexOf(last) + 1, 0, end);
    paragraph.children.splice(paragraph.children.indexOf(first), 0, begin);
}

export function flattenWordMailMergeFields(context, edits) {
    const active = activeWordElements(context);
    const sources = new Map();
    for (const [index, paragraph] of wordParagraphs(context).entries()) {
        if (active.has(paragraph)) sources.set(paragraphId(paragraph, index).toLowerCase(), fieldTargets(paragraph, active));
    }
    const matched = edits.map(edit => {
        const field = sources.get(edit.paragraphId.toLowerCase())?.[edit.ordinal];
        const instruction = field?.kind === 'simple' ? wordFieldValue(field.field, 'instr')
            : field?.instructionTexts.map(wordFieldText).join('');
        if (!field || instruction?.trim() !== edit.instruction) throw new Error('A DOCX mail merge field changed before export');
        return { field, result: edit.result };
    });
    for (const { field, result } of matched.reverse()) {
        if (field.kind === 'simple') {
            const parent = findParent(field.paragraph, field.field);
            if (!parent) throw new Error('A DOCX mail merge field became detached');
            parent.children.splice(parent.children.indexOf(field.field), 1, ...field.field.children);
            continue;
        }
        const parent = findParent(field.paragraph, field.begin);
        const endParent = findParent(field.paragraph, field.end);
        const container = parent && findParent(field.paragraph, parent);
        if (!parent || !endParent || !container || findParent(field.paragraph, endParent) !== container
            || !isWord(parent, 'r') || !isWord(endParent, 'r')) throw new Error('Cannot flatten a DOCX mail merge field crossing a native wrapper');
        const startOffset = container.children.indexOf(parent);
        const endOffset = container.children.indexOf(endParent);
        const before = parent.children.slice(0, parent.children.indexOf(field.begin)).filter(node => node.kind !== 'element' || !isWord(node, 'rPr'));
        const after = endParent.children.slice(endParent.children.indexOf(field.end) + 1)
            .filter(node => node.kind !== 'element' || !isWord(node, 'rPr'));
        const runWith = (owner, children) => {
            const run = cloneOoxmlNode(owner);
            run.children = [...run.children.filter(node => node.kind === 'element' && isWord(node, 'rPr')), ...children];
            return run;
        };
        const value = createRun(context, { text: result });
        const formatSource = field.resultTexts?.[0] && findParent(field.paragraph, field.resultTexts[0]);
        const format = formatSource && directWordChild(formatSource, 'rPr');
        if (format && result) value.children.unshift(cloneOoxmlNode(format));
        const replacements = [
            ...(before.length ? [runWith(parent, before)] : []),
            ...(result ? [value] : []),
            ...(after.length ? [runWith(endParent, after)] : []),
        ];
        container.children.splice(startOffset, endOffset - startOffset + 1, ...replacements);
    }
}

function insertBeforeComplexFieldBoundary(target, node, boundary) {
    const child = topLevelFieldChild(target.paragraph, boundary);
    const index = target.paragraph.children.indexOf(child);
    if (index < 0)
        throw new Error('DOCX complex field boundary is detached');
    target.paragraph.children.splice(index, 0, node);
}

function topLevelFieldChild(paragraph, descendant) {
    const child = paragraph.children.find((candidate) => candidate === descendant || (candidate.kind === 'element' && containsNode(candidate, descendant)));
    if (!child)
        throw new Error('DOCX complex field is not contained by its paragraph');
    return child;
}

function containsNode(parent, target) {
    return parent.children.some((child) => child === target || (child.kind === 'element' && containsNode(child, target)));
}

function setFieldText(element, value, preserve) {
    element.children = value ? [{ kind: 'text', value }] : [];
    setOoxmlAttribute(element, ooxmlName('xml', 'space', OOXML_NAMESPACE.xml), preserve ? 'preserve' : undefined);
}

function setOptionalWordBooleanAttribute(context, element, name, value) {
    if (value !== undefined)
        setOoxmlAttribute(element, wordName(context, name), value ? '1' : undefined);
}

function validatedFieldInstruction(value) {
    const instruction = value.trim();
    if (!instruction || instruction.length > 32_768) {
        throw new TypeError('DOCX field instruction must contain between 1 and 32,768 characters');
    }
    return instruction;
}

function validatedFieldResult(value) {
    if (typeof value !== 'string' || value.length > 5_000_000) {
        throw new TypeError('DOCX field result must be text no longer than 5,000,000 characters');
    }
    return value;
}

function insertWordSymbol(context, command) {
    const paragraph = requireParagraph(context, command.paragraphId);
    const offset = validatedTextOffset(command.offset, wordVisibleTextLength(paragraph), 'offset');
    const symbol = validatedWordSymbol(command.codePoint, command.fontFamily);
    const split = splitWordChildrenAtOffset(context, paragraph.children, offset);
    paragraph.children = [
        ...split.before,
        createWordSymbolRun(context, symbol),
        ...split.after,
    ];
}

function updateWordSymbol(context, command) {
    const paragraph = requireParagraph(context, command.paragraphId);
    const target = requireWordSymbolAtOffset(context, paragraph, command.offset);
    const symbol = validatedWordSymbol(command.codePoint, command.fontFamily);
    setOoxmlAttribute(target, wordName(context, 'font'), symbol.fontFamily);
    setOoxmlAttribute(target, wordName(context, 'char'), symbol.hex);
    const run = findAncestor(context.root, target, (element) => isWord(element, 'r'));
    if (run)
        setWordSymbolRunFont(context, run, symbol.fontFamily);
}

function deleteWordSymbol(context, command) {
    const paragraph = requireParagraph(context, command.paragraphId);
    const target = requireWordSymbolAtOffset(context, paragraph, command.offset);
    const run = findAncestor(context.root, target, (element) => isWord(element, 'r'));
    if (!run)
        throw new Error('DOCX symbol is not contained in a Word run');
    const parent = findParent(context.root, run);
    if (!parent)
        throw new Error('DOCX symbol run is detached');
    const remaining = run.children.filter((node) => node !== target);
    const hasContent = remaining.some((node) => node.kind !== 'element' || !isWord(node, 'rPr'));
    if (hasContent) {
        run.children = remaining;
    }
    else {
        parent.children.splice(parent.children.indexOf(run), 1);
    }
}

function createWordSymbolRun(context, symbol) {
    return createRun(context, {
        text: String.fromCodePoint(symbol.codePoint),
        fontFamily: symbol.fontFamily,
        symbol: { codePoint: symbol.codePoint, fontFamily: symbol.fontFamily },
    });
}

function setWordSymbolRunFont(context, run, fontFamily) {
    const properties = ensureWordChild(context, run, 'rPr', 0);
    let fonts = childOoxmlElements(properties).find((element) => isWord(element, 'rFonts'));
    if (!fonts) {
        fonts = wordElement(context, 'rFonts');
        properties.children.unshift(fonts);
    }
    setOoxmlAttribute(fonts, wordName(context, 'ascii'), fontFamily);
    setOoxmlAttribute(fonts, wordName(context, 'hAnsi'), fontFamily);
}

function requireWordSymbolAtOffset(context, paragraph, offset) {
    const maximum = wordVisibleTextLength(paragraph);
    if (!Number.isSafeInteger(offset) || offset < 0 || offset >= maximum) {
        throw new TypeError(`DOCX symbol offset must be an integer between 0 and ${Math.max(0, maximum - 1)}`);
    }
    let cursor = 0;
    let result;
    const visit = (node) => {
        if (result || node.kind !== 'element')
            return;
        if (isWord(node, 'sym')) {
            const length = wordVisibleTextLength(node);
            if (cursor === offset && length > 0)
                result = node;
            cursor += length;
            return;
        }
        if (isWordTextElement(node) || isMathRoot(node) || isWord(node, 'tab')
            || isWord(node, 'br') || isWord(node, 'cr') || isWord(node, 'noBreakHyphen')
            || isWord(node, 'softHyphen')) {
            cursor += wordVisibleTextLength(node);
            return;
        }
        for (const child of node.children)
            visit(child);
    };
    for (const child of paragraph.children)
        visit(child);
    if (!result)
        throw new Error(`DOCX symbol was not found at offset ${offset}`);
    return result;
}

function validatedWordSymbol(codePoint, requestedFontFamily) {
    if (!Number.isSafeInteger(codePoint) || codePoint < 0 || codePoint > 0xFFFF
        || (codePoint >= 0xD800 && codePoint <= 0xDFFF)) {
        throw new TypeError('DOCX w:sym code point must be in the Unicode basic multilingual plane and outside the surrogate range');
    }
    const fontFamily = requestedFontFamily?.trim() || 'Segoe UI Symbol';
    if (fontFamily.length > 255)
        throw new TypeError('DOCX symbol font family is too long');
    return {
        codePoint,
        hex: codePoint.toString(16).toUpperCase().padStart(4, '0'),
        fontFamily,
    };
}

function wordSymbolCharacter(value) {
    if (!value || !/^[0-9A-F]{4}$/iu.test(value))
        return '';
    const codePoint = Number.parseInt(value, 16);
    return codePoint >= 0xD800 && codePoint <= 0xDFFF
        ? ''
        : String.fromCodePoint(codePoint);
}

function insertWordMath(context, command) {
    const paragraph = requireParagraph(context, command.paragraphId);
    const offset = validatedTextOffset(command.offset, wordVisibleTextLength(paragraph), 'offset');
    const split = splitWordChildrenAtOffset(context, paragraph.children, offset);
    paragraph.children = [
        ...split.before,
        createWordMathExpression(context, command.expression),
        ...split.after,
    ];
}

function editableWordMathRoot(context, paragraphId, ordinal) {
    if (!Number.isSafeInteger(ordinal) || ordinal < 0) {
        throw new TypeError('Invalid DOCX equation address');
    }
    const paragraph = requireParagraph(context, paragraphId);
    const root = wordMathRoots(paragraph)[ordinal];
    if (!root)
        throw new Error('DOCX equation was not found in the source paragraph');
    for (let ancestor = root; ancestor && ancestor !== paragraph; ancestor = findParent(paragraph, ancestor)) {
        if (wordRevisionContainerKind(ancestor))
            throw new Error('Resolve the equation revision before changing its content');
    }
    return root;
}

function updateWordMathLinear(context, command) {
    const root = editableWordMathRoot(context, command.paragraphId, command.ordinal);
    replaceWordMathLinear(root, command.expected, command.text);
}

function updateWordMathSlot(context, command) {
    const path = command.path;
    if (!Array.isArray(path) || !path.length || path.length > 128
        || path.some(index => !Number.isSafeInteger(index) || index < 0)) {
        throw new TypeError('Invalid DOCX equation slot address');
    }
    const root = editableWordMathRoot(context, command.paragraphId, command.ordinal);
    let target = root;
    for (const index of path) {
        target = childOoxmlElements(target)[index];
        if (!target || target.name.namespaceUri !== root.name.namespaceUri)
            throw new Error('DOCX equation slot address no longer exists');
    }
    const text = validatedMathText(command.text, 'slot text');
    const expected = validatedMathText(command.expected, 'previous slot text');
    if (/[\u0000-\u001f\uFFFE\uFFFF]/u.test(text) || /[\uD800-\uDFFF]/u.test(text))
        throw new TypeError('DOCX equation slot expects text on a single line');
    if (target.name.localName === 't' && target.children.every(child => child.kind === 'text' || child.kind === 'cdata')) {
        if (target.children.map(child => child.value).join('') !== expected)
            throw new Error('DOCX equation content changed; reopen the slot');
        if (text === expected) return;
        target.children = text ? [{ kind: 'text', value: text }] : [];
        if (text.trim() !== text) setOoxmlAttribute(target, ooxmlName('xml', 'space', 'http://www.w3.org/XML/1998/namespace'), 'preserve');
        return;
    }
    if (expected || !isEmptyMathArgument(target))
        throw new Error('DOCX equation argument is no longer empty');
    if (text) target.children.push(mathTextRun(context, text));
}

function updateWordMath(context, command) {
    const target = requireWordMathTarget(context, command.mathId);
    const parent = findParent(context.root, target);
    if (!parent)
        throw new Error(`DOCX equation is detached: ${command.mathId}`);
    parent.children.splice(parent.children.indexOf(target), 1, createWordMathExpression(context, command.expression));
}

function deleteWordMath(context, mathId) {
    removeNode(context.root, requireWordMathTarget(context, mathId));
}

function requireWordMathTarget(context, mathId) {
    const match = /^word:math:(\d+)$/u.exec(mathId.trim());
    const index = match ? Number(match[1]) : Number.NaN;
    const target = Number.isSafeInteger(index) ? enumerateWordMathTargets(context)[index] : undefined;
    if (!target)
        throw new Error(`DOCX equation was not found: ${mathId}`);
    return target;
}

function enumerateWordMathTargets(context) {
    const output = [];
    const walk = (nodes) => {
        for (const node of nodes) {
            if (node.kind !== 'element')
                continue;
            if (isWordMathRoot(node)) {
                output.push(node);
                continue;
            }
            walk(node.children);
        }
    };
    for (const paragraph of wordParagraphs(context))
        walk(paragraph.children);
    return output;
}

function createWordMathExpression(context, expression) {
    ensureNamespace(context.root, 'm', wordMathNamespace(context));
    const root = mathElement(context, 'oMath');
    if (expression.kind === 'text') {
        root.children.push(mathTextRun(context, validatedMathText(expression.text, 'text')));
    }
    else if (expression.kind === 'fraction') {
        root.children.push(mathElement(context, 'f', [], [
            mathElement(context, 'num', [], [mathTextRun(context, validatedMathText(expression.numerator, 'numerator'))]),
            mathElement(context, 'den', [], [mathTextRun(context, validatedMathText(expression.denominator, 'denominator'))]),
        ]));
    }
    else if (expression.kind === 'radical') {
        const degree = expression.degree === undefined ? undefined : validatedMathText(expression.degree, 'degree');
        root.children.push(mathElement(context, 'rad', [], [
            ...(degree === undefined
                ? [mathElement(context, 'radPr', [], [mathElement(context, 'degHide', [mathAttribute(context, 'val', '1')])])]
                : []),
            mathElement(context, 'deg', [], degree === undefined ? [] : [mathTextRun(context, degree)]),
            mathElement(context, 'e', [], [mathTextRun(context, validatedMathText(expression.radicand, 'radicand'))]),
        ]));
    }
    else if (expression.kind === 'superscript') {
        root.children.push(mathElement(context, 'sSup', [], [
            mathElement(context, 'e', [], [mathTextRun(context, validatedMathText(expression.base, 'base'))]),
            mathElement(context, 'sup', [], [mathTextRun(context, validatedMathText(expression.superscript, 'superscript'))]),
        ]));
    }
    else if (expression.kind === 'subscript') {
        root.children.push(mathElement(context, 'sSub', [], [
            mathElement(context, 'e', [], [mathTextRun(context, validatedMathText(expression.base, 'base'))]),
            mathElement(context, 'sub', [], [mathTextRun(context, validatedMathText(expression.subscript, 'subscript'))]),
        ]));
    }
    else if (expression.kind === 'matrix') {
        const rows = validatedMathMatrix(expression.rows);
        root.children.push(mathElement(context, 'm', [], rows.map((row) => mathElement(context, 'mr', [], row.map((cell) => mathElement(context, 'e', [], [mathTextRun(context, cell)]))))));
    }
    else if (expression.kind === 'nary') {
        const character = expression.operator === 'sum' ? '∑' : expression.operator === 'product' ? '∏' : '∫';
        root.children.push(mathElement(context, 'nary', [], [
            mathElement(context, 'naryPr', [], [mathElement(context, 'chr', [mathAttribute(context, 'val', character)])]),
            mathElement(context, 'sub', [], expression.lower === undefined ? [] : [mathTextRun(context, validatedMathText(expression.lower, 'lower'))]),
            mathElement(context, 'sup', [], expression.upper === undefined ? [] : [mathTextRun(context, validatedMathText(expression.upper, 'upper'))]),
            mathElement(context, 'e', [], [mathTextRun(context, validatedMathText(expression.operand, 'operand'))]),
        ]));
    }
    else if (expression.kind === 'delimiter') {
        validateMathDelimiterPair(expression.open, expression.close);
        root.children.push(mathElement(context, 'd', [], [
            mathElement(context, 'dPr', [], [
                mathElement(context, 'begChr', [mathAttribute(context, 'val', expression.open)]),
                mathElement(context, 'endChr', [mathAttribute(context, 'val', expression.close)]),
            ]),
            mathElement(context, 'e', [], [mathTextRun(context, validatedMathText(expression.expression, 'expression'))]),
        ]));
    }
    else if (expression.kind === 'accent') {
        const base = mathElement(context, 'e', [], [mathTextRun(context, validatedMathText(expression.base, 'base'))]);
        if (expression.accent === 'bar') {
            root.children.push(mathElement(context, 'bar', [], [
                mathElement(context, 'barPr', [], [mathElement(context, 'pos', [mathAttribute(context, 'val', 'top')])]),
                base,
            ]));
        }
        else {
            const characters = { hat: '̂', tilde: '̃', dot: '̇', doubleDot: '̈', vector: '⃗' };
            root.children.push(mathElement(context, 'acc', [], [
                mathElement(context, 'accPr', [], [mathElement(context, 'chr', [mathAttribute(context, 'val', characters[expression.accent])])]),
                base,
            ]));
        }
    }
    else if (expression.kind === 'function') {
        root.children.push(mathElement(context, 'func', [], [
            mathElement(context, 'fName', [], [mathTextRun(context, validatedMathText(expression.name, 'function name'))]),
            mathElement(context, 'e', [], [mathTextRun(context, validatedMathText(expression.argument, 'function argument'))]),
        ]));
    }
    else if (expression.kind === 'limit') {
        root.children.push(mathElement(context, expression.position === 'lower' ? 'limLow' : 'limUpp', [], [
            mathElement(context, 'e', [], [mathTextRun(context, validatedMathText(expression.expression, 'limit expression'))]),
            mathElement(context, 'lim', [], [mathTextRun(context, validatedMathText(expression.limit, 'limit condition'))]),
        ]));
    }
    else if (expression.kind === 'group') {
        const character = expression.character === 'brace'
            ? expression.position === 'top' ? '⏞' : '⏟'
            : expression.position === 'top' ? '⏜' : '⏝';
        root.children.push(mathElement(context, 'groupChr', [], [
            mathElement(context, 'groupChrPr', [], [
                mathElement(context, 'chr', [mathAttribute(context, 'val', character)]),
                mathElement(context, 'pos', [mathAttribute(context, 'val', expression.position === 'top' ? 'top' : 'bot')]),
            ]),
            mathElement(context, 'e', [], [mathTextRun(context, validatedMathText(expression.expression, 'group expression'))]),
        ]));
    }
    else if (expression.kind === 'subsup') {
        root.children.push(mathElement(context, 'sSubSup', [], [
            mathElement(context, 'e', [], [mathTextRun(context, validatedMathText(expression.base, 'base'))]),
            mathElement(context, 'sub', [], [mathTextRun(context, validatedMathText(expression.subscript, 'subscript'))]),
            mathElement(context, 'sup', [], [mathTextRun(context, validatedMathText(expression.superscript, 'superscript'))]),
        ]));
    }
    else if (expression.kind === 'presubsup') {
        root.children.push(mathElement(context, 'sPre', [], [
            mathElement(context, 'sub', [], [mathTextRun(context, validatedMathText(expression.preSubscript, 'pre-subscript'))]),
            mathElement(context, 'sup', [], [mathTextRun(context, validatedMathText(expression.preSuperscript, 'pre-superscript'))]),
            mathElement(context, 'e', [], [mathTextRun(context, validatedMathText(expression.base, 'base'))]),
        ]));
    }
    else if (expression.kind === 'phantom') {
        root.children.push(mathElement(context, 'phant', [], [
            mathElement(context, 'phantPr', [], [
                mathElement(context, 'show', [mathAttribute(context, 'val', expression.show ? '1' : '0')]),
                mathElement(context, 'zeroWid', [mathAttribute(context, 'val', expression.zeroWidth ? '1' : '0')]),
                mathElement(context, 'zeroAsc', [mathAttribute(context, 'val', expression.zeroAscent ? '1' : '0')]),
                mathElement(context, 'zeroDesc', [mathAttribute(context, 'val', expression.zeroDescent ? '1' : '0')]),
                mathElement(context, 'transp', [mathAttribute(context, 'val', expression.transparent ? '1' : '0')]),
            ]),
            mathElement(context, 'e', [], [mathTextRun(context, validatedMathText(expression.expression, 'phantom expression'))]),
        ]));
    }
    else if (expression.kind === 'equationArray') {
        if (!Array.isArray(expression.rows) || expression.rows.length < 1 || expression.rows.length > 20) {
            throw new TypeError('DOCX equation array must contain between 1 and 20 rows');
        }
        root.children.push(mathElement(context, 'eqArr', [], expression.rows.map((row) => mathElement(context, 'e', [], [mathTextRun(context, validatedMathText(row, 'equation array row'))]))));
    }
    else if (expression.kind === 'box') {
        root.children.push(mathElement(context, expression.style === 'bordered' ? 'borderBox' : 'box', [], [
            mathElement(context, 'e', [], [mathTextRun(context, validatedMathText(expression.expression, 'boxed expression'))]),
        ]));
    }
    else {
        const exhaustive = expression;
        throw new TypeError(`Unsupported DOCX equation expression: ${exhaustive.kind}`);
    }
    return root;
}

function validatedMathMatrix(rows) {
    if (!Array.isArray(rows) || rows.length < 1 || rows.length > 12) {
        throw new TypeError('DOCX equation matrix must contain between 1 and 12 rows');
    }
    const columnCount = rows[0]?.length ?? 0;
    if (columnCount < 1 || columnCount > 12 || rows.some((row) => !Array.isArray(row) || row.length !== columnCount)) {
        throw new TypeError('DOCX equation matrix must contain between 1 and 12 equally sized columns');
    }
    return rows.map((row) => row.map((cell) => validatedMathText(cell, 'matrix cell')));
}

function validateMathDelimiterPair(open, close) {
    const pairs = new Map([['(', ')'], ['[', ']'], ['{', '}'], ['|', '|'], ['‖', '‖']]);
    if (pairs.get(open) !== close)
        throw new TypeError('DOCX equation delimiter pair is not supported');
}

function mathTextRun(context, value) {
    const attributes = value.trim() === value ? []
        : [{ name: ooxmlName('xml', 'space', 'http://www.w3.org/XML/1998/namespace'), value: 'preserve' }];
    return mathElement(context, 'r', [], [
        mathElement(context, 't', attributes, value ? [{ kind: 'text', value }] : []),
    ]);
}

function mathElement(context, localName, attributes = [], children = []) {
    return ooxmlElement(ooxmlName('m', localName, wordMathNamespace(context)), attributes, children);
}

function mathAttribute(context, localName, value) {
    return attribute(ooxmlName('m', localName, wordMathNamespace(context)), value);
}

function wordMathNamespace(context) {
    return context.wordNamespace === OOXML_NAMESPACE.strictWordprocessingml
        ? OOXML_NAMESPACE.strictMath
        : OOXML_NAMESPACE.math;
}

function validatedMathText(value, field) {
    if (typeof value !== 'string' || value.length > 1_000_000) {
        throw new TypeError(`DOCX equation ${field} must be text no longer than 1,000,000 characters`);
    }
    return value;
}

function cloneWordElement(element, children) {
    return {
        kind: 'element',
        name: element.name,
        ...(element.formerAnchor ? { formerAnchor: structuredClone(element.formerAnchor) } : {}),
        attributes: element.attributes.map(({ name, value }) => ({ name, value })),
        children,
    };
}

function cloneOoxmlNode(node) {
    if (node.kind !== 'element')
        return { ...node };
    return cloneWordElement(node, node.children.map(cloneOoxmlNode));
}

function wordVisibleTextLength(node) {
    // Formatting whitespace between WordprocessingML elements is part of the XML
    // infoset, but it is not document text. Text is only visible when owned by a
    // Word text-bearing element such as w:t or w:delText.
    if (node.kind === 'text' || node.kind === 'cdata')
        return 0;
    if (node.kind !== 'element' && node.kind !== 'document')
        return 0;
    if (node.kind === 'element') {
        if (isMathTextElement(node)) {
            return node.children.reduce((total, child) => total + (child.kind === 'text' || child.kind === 'cdata' ? child.value.length : 0), 0);
        }
        // Tab stops in paragraph properties are layout metadata, not caret positions.
        if (isWord(node,'pPr') || isWord(node,'rPr') || isWord(node, 'instrText') || isWord(node, 'delInstrText') || isWord(node, 'fldChar'))
            return 0;
        if (isWord(node, 'ruby')) {
            const base = childOoxmlElements(node).find((child) => isWord(child, 'rubyBase'));
            return base ? wordVisibleTextLength(base) : 0;
        }
        if (isWordTextElement(node)) {
            return node.children.reduce((total, child) => total + (child.kind === 'text' || child.kind === 'cdata' ? child.value.length : 0), 0);
        }
        if (isWord(node, 'tab') || isWord(node, 'ptab') || isWord(node, 'br') || isWord(node, 'cr'))
            return 1;
        if (isWord(node, 'noBreakHyphen') || isWord(node, 'softHyphen'))
            return 1;
        if (wordDynamicBlockKindFromElementName(node.name.localName)
            && wordNamespaces.has(node.name.namespaceUri))
            return 1;
        if (isWord(node, 'sym'))
            return wordSymbolCharacter(getOoxmlAttribute(node, node.name.namespaceUri, 'char')).length;
        if (isWord(node, 'commentReference'))
            return 0;
    }
    return node.children.reduce((total, child) => total + wordVisibleTextLength(child), 0);
}

const isMathRoot = isWordMathRoot;

function isMathTextElement(element) {
    return (element.name.namespaceUri === OOXML_NAMESPACE.math
        || element.name.namespaceUri === OOXML_NAMESPACE.strictMath)
        && element.name.localName === 't';
}

function isWordTextElement(element) {
    return isWord(element, 't') || isWord(element, 'delText') || isWord(element, 'instrText') || isWord(element, 'delInstrText');
}

function removeWordCommentAnchors(parent, wordNamespace, id) {
    for (let index = parent.children.length - 1; index >= 0; index -= 1) {
        const child = parent.children[index];
        if (child.kind !== 'element')
            continue;
        const containedTargetReference = child.name.namespaceUri === wordNamespace
            && child.name.localName === 'r'
            && findOoxmlElements(child, wordNamespace, 'commentReference').some((reference) => getOoxmlAttribute(reference, wordNamespace, 'id') === id);
        removeWordCommentAnchors(child, wordNamespace, id);
        const isAnchor = child.name.namespaceUri === wordNamespace
            && (child.name.localName === 'commentRangeStart'
                || child.name.localName === 'commentRangeEnd'
                || child.name.localName === 'commentReference')
            && getOoxmlAttribute(child, wordNamespace, 'id') === id;
        const emptyReferenceRun = containedTargetReference
            && child.children.every((node) => node.kind === 'element'
                && node.name.namespaceUri === wordNamespace
                && node.name.localName === 'rPr');
        if (isAnchor || emptyReferenceRun)
            parent.children.splice(index, 1);
    }
}

function findRelatedWordPart(entries, sourcePartPath, relationshipType, partChanges) {
    const resolvePart = createOoxmlPartLookup(partChanges ?? entries);
    const relationshipsPath = resolvePart(relationshipPartPath(sourcePartPath));
    if (!relationshipsPath)
        return undefined;
    const document = partChanges?.inspect(relationshipsPath)
        ?? parseOoxmlXml(readArchiveText(entries, relationshipsPath), relationshipsPath);
    const root = document.children.find((node) => node.kind === 'element' && node.name.localName === 'Relationships');
    let missingPart;
    for (const element of root ? childOoxmlElements(root) : []) {
        if (element.name.localName !== 'Relationship' || getOoxmlAttribute(element, undefined, 'TargetMode') === 'External'
            || !relationshipType.test(getOoxmlAttribute(element, undefined, 'Type') ?? '')) continue;
        const target = getOoxmlAttribute(element, undefined, 'Target');
        if (!target) continue;
        const resolved = resolveRelationshipTarget(sourcePartPath, target);
        if (!resolved || /^[a-z]+:/iu.test(resolved)) continue;
        const part = resolvePart(resolved);
        if (part) return part;
        missingPart ??= resolved;
    }
    return missingPart;
}

function validatedTextOffset(value, maximum, name) {
    if (!Number.isSafeInteger(value) || value < 0 || value > maximum) {
        throw new TypeError(`DOCX ${name} must be an integer between 0 and ${maximum}`);
    }
    return value;
}

function moveWordText(context, command, trackChanges) {
    const source = requireParagraph(context, command.startParagraphId);
    const end = requireParagraph(context, command.endParagraphId);
    if (source !== end) {
        throw new Error('DOCX inline move source must be contained in one paragraph');
    }
    const target = requireParagraph(context, command.targetParagraphId);
    const sourceLength = wordVisibleTextLength(source);
    const startOffset = validatedTextOffset(command.startOffset, sourceLength, 'startOffset');
    const endOffset = validatedTextOffset(command.endOffset, sourceLength, 'endOffset');
    if (endOffset <= startOffset)
        throw new TypeError('DOCX move source range must not be empty');
    const targetOffset = validatedTextOffset(command.targetOffset, wordVisibleTextLength(target), 'targetOffset');
    if (source === target && targetOffset > startOffset && targetOffset < endOffset) {
        throw new TypeError('DOCX move target must not overlap its source range');
    }
    if (source === target && (targetOffset === startOffset || targetOffset === endOffset)) {
        throw new TypeError('DOCX move target must differ from its source boundary');
    }
    if (trackChanges) {
        for (const paragraph of new Set([source, target])) {
            if (findOoxmlElements(paragraph, context.wordNamespace, 'ins').length > 0
                || findOoxmlElements(paragraph, context.wordNamespace, 'del').length > 0
                || findOoxmlElements(paragraph, context.wordNamespace, 'moveFrom').length > 0
                || findOoxmlElements(paragraph, context.wordNamespace, 'moveTo').length > 0
                || findOoxmlElements(paragraph, context.wordNamespace, 'moveFromRangeStart').length > 0
                || findOoxmlElements(paragraph, context.wordNamespace, 'moveToRangeStart').length > 0) {
                throw new Error('DOCX move touches a paragraph with unresolved text revisions');
            }
        }
    }
    const sourcePrefix = splitWordChildrenAtOffset(context, source.children, startOffset);
    const sourceSelection = splitWordChildrenAtOffset(context, sourcePrefix.after, endOffset - startOffset);
    const selectedNodes = sourceSelection.before.filter(isEditableTextContainer);
    if (selectedNodes.length === 0
        || selectedNodes.map(wordVisibleTextValue).join('').length !== endOffset - startOffset) {
        throw new Error('DOCX move source includes protected or unsupported inline content');
    }
    if (!trackChanges) {
        const movedNodes = sourceSelection.before;
        const remainingSource = [...sourcePrefix.before, ...sourceSelection.after];
        if (source === target) {
            const adjustedTargetOffset = targetOffset > endOffset
                ? targetOffset - (endOffset - startOffset)
                : targetOffset;
            const destination = splitWordChildrenAtOffset(context, remainingSource, adjustedTargetOffset);
            source.children = [...destination.before, ...movedNodes, ...destination.after];
        }
        else {
            source.children = remainingSource;
            const destination = splitWordChildrenAtOffset(context, target.children, targetOffset);
            target.children = [...destination.before, ...movedNodes, ...destination.after];
        }
        return;
    }
    const { author, date } = validatedRevisionMetadata({
        author: command.revisionAuthor,
        date: command.revisionDate,
    });
    const usedIds = usedWordRevisionIds(context);
    const nextId = () => {
        const id = nextNumericId(usedIds, 0);
        usedIds.add(id);
        return id;
    };
    const sourceRangeId = nextId();
    const sourceRevisionId = nextId();
    const targetRangeId = nextId();
    const targetRevisionId = nextId();
    const moveName = `mokrew-move-${sourceRangeId}-${targetRangeId}`;
    const moveRangeStart = (kind, id) => wordElement(context, `${kind}RangeStart`, [
        wordAttribute(context, 'id', id),
        wordAttribute(context, 'author', author),
        wordAttribute(context, 'date', date),
        wordAttribute(context, 'name', moveName),
    ]);
    const moveRangeEnd = (kind, id) => wordElement(context, `${kind}RangeEnd`, [wordAttribute(context, 'id', id)]);
    const moveRevision = (kind, id, nodes) => wordElement(context, kind, [
        wordAttribute(context, 'id', id),
        wordAttribute(context, 'author', author),
        wordAttribute(context, 'date', date),
    ], nodes.map(cloneOoxmlNode));
    const sourceRevisionNodes = [
        moveRangeStart('moveFrom', sourceRangeId),
        moveRevision('moveFrom', sourceRevisionId, selectedNodes),
        moveRangeEnd('moveFrom', sourceRangeId),
    ];
    const targetRevisionNodes = [
        moveRangeStart('moveTo', targetRangeId),
        moveRevision('moveTo', targetRevisionId, selectedNodes),
        moveRangeEnd('moveTo', targetRangeId),
    ];
    if (source !== target) {
        const targetSplit = splitWordChildrenAtOffset(context, target.children, targetOffset);
        source.children = [
            ...sourcePrefix.before,
            ...sourceRevisionNodes,
            ...sourceSelection.after,
        ];
        target.children = [...targetSplit.before, ...targetRevisionNodes, ...targetSplit.after];
        return;
    }
    if (targetOffset < startOffset) {
        const targetSplit = splitWordChildrenAtOffset(context, sourcePrefix.before, targetOffset);
        source.children = [
            ...targetSplit.before,
            ...targetRevisionNodes,
            ...targetSplit.after,
            ...sourceRevisionNodes,
            ...sourceSelection.after,
        ];
        return;
    }
    const targetSplit = splitWordChildrenAtOffset(context, sourceSelection.after, targetOffset - endOffset);
    source.children = [
        ...sourcePrefix.before,
        ...sourceRevisionNodes,
        ...targetSplit.before,
        ...targetRevisionNodes,
        ...targetSplit.after,
    ];
}

function moveWordParagraphs(context, command, trackChanges) {
    if (command.paragraphIds.length === 0 || command.paragraphIds.length > 10_000) {
        throw new TypeError('DOCX paragraph move must contain between 1 and 10,000 paragraphs');
    }
    const normalizedIds = new Set();
    const sourceParagraphs = command.paragraphIds.map((id) => {
        const normalized = id.trim().toLowerCase();
        if (!normalized || normalizedIds.has(normalized)) {
            throw new TypeError(`DOCX paragraph move contains a duplicate or empty paragraph id: ${id}`);
        }
        normalizedIds.add(normalized);
        return requireParagraph(context, id);
    });
    const target = requireParagraph(context, command.targetParagraphId);
    if (sourceParagraphs.includes(target)) {
        throw new TypeError('DOCX paragraph move target must not be part of its source range');
    }
    const parent = findParent(context.root, sourceParagraphs[0]);
    if (!parent
        || sourceParagraphs.some((paragraph) => findParent(context.root, paragraph) !== parent)
        || findParent(context.root, target) !== parent) {
        throw new Error('DOCX paragraph move source and target must share one block container');
    }
    const sourceSet = new Set(sourceParagraphs);
    const sourceIndexes = sourceParagraphs.map((paragraph) => parent.children.indexOf(paragraph)).sort((a, b) => a - b);
    const firstIndex = sourceIndexes[0];
    const lastIndex = sourceIndexes.at(-1);
    const interveningBlocks = parent.children.slice(firstIndex, lastIndex + 1).filter((node) => node.kind === 'element' && !sourceSet.has(node));
    if (interveningBlocks.length > 0) {
        throw new Error('DOCX paragraph move source paragraphs must be contiguous block siblings');
    }
    if (!trackChanges) {
        const orderedParagraphs = sourceIndexes.map((index) => parent.children[index]);
        for (const paragraph of orderedParagraphs)
            parent.children.splice(parent.children.indexOf(paragraph), 1);
        const targetIndex = parent.children.indexOf(target) + (command.position === 'after' ? 1 : 0);
        parent.children.splice(targetIndex, 0, ...orderedParagraphs);
        return;
    }
    for (const paragraph of [...sourceParagraphs, target]) {
        if (wordParagraphHasUnresolvedTextRevision(context, paragraph)) {
            throw new Error('DOCX move touches a paragraph with unresolved text revisions');
        }
    }
    const { author, date } = validatedRevisionMetadata({
        author: command.revisionAuthor,
        date: command.revisionDate,
    });
    const usedIds = usedWordRevisionIds(context);
    const nextId = () => {
        const id = nextNumericId(usedIds, 0);
        usedIds.add(id);
        return id;
    };
    const sourceRangeId = nextId();
    const targetRangeId = nextId();
    const moveName = `mokrew-move-${sourceRangeId}-${targetRangeId}`;
    const rangeStart = (kind, id) => wordElement(context, `${kind}RangeStart`, [
        wordAttribute(context, 'id', id),
        wordAttribute(context, 'author', author),
        wordAttribute(context, 'date', date),
        wordAttribute(context, 'name', moveName),
    ]);
    const rangeEnd = (kind, id) => wordElement(context, `${kind}RangeEnd`, [wordAttribute(context, 'id', id)]);
    const sourceStart = rangeStart('moveFrom', sourceRangeId);
    const sourceEnd = rangeEnd('moveFrom', sourceRangeId);
    parent.children.splice(firstIndex, 0, sourceStart);
    parent.children.splice(parent.children.indexOf(sourceParagraphs.at(-1)) + 1, 0, sourceEnd);
    const destinationParagraphs = sourceParagraphs.map((paragraph) => {
        markMovedParagraph(context, paragraph, 'moveFrom', nextId, author, date);
        const destination = cloneOoxmlNode(paragraph);
        setOoxmlAttribute(destination, ooxmlName('w14', 'paraId', OOXML_NAMESPACE.word2010), randomWordId());
        replaceMovedParagraphKind(context, destination, 'moveFrom', 'moveTo', nextId, author, date);
        return destination;
    });
    const targetIndex = parent.children.indexOf(target) + (command.position === 'after' ? 1 : 0);
    parent.children.splice(targetIndex, 0, rangeStart('moveTo', targetRangeId), ...destinationParagraphs, rangeEnd('moveTo', targetRangeId));
}

function wordParagraphHasUnresolvedTextRevision(context, paragraph) {
    return ['ins', 'del', 'moveFrom', 'moveTo', 'moveFromRangeStart', 'moveToRangeStart']
        .some((name) => findOoxmlElements(paragraph, context.wordNamespace, name).length > 0);
}

function markMovedParagraph(context, paragraph, kind, nextRevisionId, author, date) {
    const properties = ensureWordChild(context, paragraph, 'pPr', 0);
    const markProperties = ensureWordChild(context, properties, 'rPr');
    markProperties.children.unshift(wordElement(context, kind, [
        wordAttribute(context, 'id', nextRevisionId()),
        wordAttribute(context, 'author', author),
        wordAttribute(context, 'date', date),
    ]));
    const content = paragraph.children.filter((node) => node !== properties);
    paragraph.children = [properties, wordElement(context, kind, [
            wordAttribute(context, 'id', nextRevisionId()),
            wordAttribute(context, 'author', author),
            wordAttribute(context, 'date', date),
        ], content)];
}
export { protectedComplexFieldBoundary, descendantFieldControlTypes, insertWordField, updateWordField, deleteWordField, createComplexFieldNodes, fieldControlRun, fieldTextRun, enumerateWordFieldTargets, requireWordFieldTarget, insertBeforeComplexFieldBoundary, topLevelFieldChild, containsNode, setFieldText, setOptionalWordBooleanAttribute, validatedFieldInstruction, validatedFieldResult, insertWordSymbol, updateWordSymbol, deleteWordSymbol, createWordSymbolRun, setWordSymbolRunFont, requireWordSymbolAtOffset, validatedWordSymbol, wordSymbolCharacter, insertWordMath, updateWordMath, updateWordMathSlot, updateWordMathLinear, deleteWordMath, requireWordMathTarget, enumerateWordMathTargets, createWordMathExpression, validatedMathMatrix, validateMathDelimiterPair, mathTextRun, mathElement, mathAttribute, wordMathNamespace, validatedMathText, cloneWordElement, cloneOoxmlNode, wordVisibleTextLength, isMathRoot, isMathTextElement, isWordTextElement, removeWordCommentAnchors, findRelatedWordPart, validatedTextOffset, moveWordText, moveWordParagraphs, wordParagraphHasUnresolvedTextRevision, markMovedParagraph };
