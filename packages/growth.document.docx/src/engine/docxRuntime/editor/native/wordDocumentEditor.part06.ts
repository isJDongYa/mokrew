// @ts-nocheck
import { resolveTableDesign, tablePaint } from '@mokrew/document/docx/table-designs';
import { extendedSymbolChoice } from '../../wordExtendedSymbol.js';
import { patchRunProperties, validateWordRunFormat } from './runFormatting.js';
import { docxStage } from '../../diagnostics.js';
// Ported from Echo Ink Studio echoink.growth.document.docx/src/docxRuntime/engine/wordDocumentEditor.part06.mjs
import * as path from 'node:path';
import { nextDocumentIdentifierBytes } from './wordIdentifiers.js';
import { resolveOfficeDocumentPart } from '@mokrew/document/opc/projection/xml';
import { OOXML_NAMESPACE, childOoxmlElements, findOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/index';
import { officePackageFromArchive, readArchiveText, writeArchiveText, } from '@mokrew/document/opc/opc/package';
import { syntheticWordParagraphId } from '../../wordIdentifiers.js';
import { collectWordTableRemoval, insertWordTableMember } from './wordDocumentEditor.part07.js';
import { wordTableMembers, wordTableRowGrid } from '../../wordTableGrid.js';
import { changeWordRowGap } from './wordDocumentEditor.part07.js';
import { findWordCustomXmlParent, parseWordCustomXmlStores, resolveWordCustomXmlBinding, setWordCustomXmlSelectionValue, } from '../../parser/customXmlBinding.js';
import { parseWordAltChunkSource, } from '../../parser/wordAltChunk.js';
import { wordNamespaces, applyWordDocumentCommand, materializeWordAltChunk, deleteWordAltChunk, createAltChunkMaterializedBlock, altChunkRunEdit, requireWordAltChunkTarget, updateWordContentControl, insertWordRepeatingSectionItem, deleteWordRepeatingSectionItem, openWordContentControl, wordContentControlType, assertWordContentControlEditable, parseContentControlBoolean, patchWordCheckbox, setExistingOrWordAttribute, replaceWordContentControlText, wordDataBinding, repeatingSectionItemIndex, requireWordRepeatingSection, wordRepeatingSectionItems, assertRepeatingSectionItemMutationAllowed, assertArrayIndex, resolveRepeatingSectionBinding, renumberClonedContentControls, clearClonedRepeatingSectionItem, clearCustomXmlLeafValues } from './wordDocumentEditor.part01.js';
import { pasteWordParagraphs, addWordComment, deleteWordComment, replyWordComment, setWordCommentResolved, validateWordCommentTextAndAuthor, createWordCommentParagraph, commentParagraphIdentifier, ensureCommentParagraphIdentifier, openCommentsExtended, ensureCommentsExtended, ensureCommentExtension, createWordCommentTask, updateWordCommentTask, undoWordCommentTaskEvent, ensureWordCommentDurableId, openCommentsIdsPart, ensureCommentsIdsPart, openDocumentTasksPart, ensureDocumentTasksPart, deleteWordCommentTaskMetadata, findDocumentTask, directChildByLocalName, evaluateDocumentTaskState, undoneDocumentTaskEventIds, validWordTaskHistory, currentDocumentTaskAnchor, commentAnchorSignedId, DOCUMENT_TASK_ACTIONS, commentTaskEvent, commentTaskAnchor, taskElement, taskAttribute, taskUserAttributes, validateCommentTaskUser, validateCommentTaskUsers, validateCommentTaskTitle, validateCommentTaskSchedule, validateCommentTaskPriority, validateCommentTaskProgress, commentTaskTimestamp, randomTaskGuid, normalizeDurableId, randomPositiveDurableId, durableIdToSignedDecimal, signedDecimalToDurableId, insertCommentBoundary, splitWordChildrenAtOffset, splitWordNodeAtOffset } from './wordDocumentEditor.part02.js';
import { protectedComplexFieldBoundary, descendantFieldControlTypes, insertWordField, updateWordField, deleteWordField, createComplexFieldNodes, fieldControlRun, fieldTextRun, enumerateWordFieldTargets, requireWordFieldTarget, insertBeforeComplexFieldBoundary, topLevelFieldChild, containsNode, setFieldText, setOptionalWordBooleanAttribute, validatedFieldInstruction, validatedFieldResult, insertWordSymbol, updateWordSymbol, deleteWordSymbol, createWordSymbolRun, setWordSymbolRunFont, requireWordSymbolAtOffset, validatedWordSymbol, wordSymbolCharacter, insertWordMath, updateWordMath, deleteWordMath, requireWordMathTarget, enumerateWordMathTargets, createWordMathExpression, validatedMathMatrix, validateMathDelimiterPair, mathTextRun, mathElement, mathAttribute, wordMathNamespace, validatedMathText, cloneWordElement, cloneOoxmlNode, wordVisibleTextLength, isMathRoot, isMathTextElement, isWordTextElement, removeWordCommentAnchors, findRelatedWordPart, validatedTextOffset, moveWordText, moveWordParagraphs, wordParagraphHasUnresolvedTextRevision, markMovedParagraph } from './wordDocumentEditor.part03.js';
import { replaceMovedParagraphKind, resolveWordRevision, resolveWordTableStructureRevision, unwrapWordMoveRange, unwrapWordMoveRevisions, collectWordMoveRanges, pairedWordMoveRevision, wordPropertyRevisionKind, resolveWordPropertyRevision, wordTrackChangesEnabled, setWordTrackChanges, openWordSettingsPart, ensureWordSettingsPart, wordRevisionContainerKind, restoreRejectedDeletionText, parseWordAst, wordParagraphs, requireParagraph, requireTable, structuralWordNodeId, tableRows, requireTableRowIndex, requireTableCellPosition, replaceWordText, setWordLastRenderedPageBreaks, stripWordLastRenderedPageBreaks, literalTextMatches, wholeWordMatch, isWordCharacter, createReplacementRun, paragraphId, ensureStableParagraphIdentifiers, ensureStableContextStructuralIdentifiers, replaceEditableParagraphContent, replaceTrackedParagraphContent, replaceTrackedRunFormatting, replaceEditableParagraphNodes, assertWordNoteReferencesPreserved, assertWordDynamicBlocksPreserved, assertWordLastRenderedPageBreaksPreserved, wordLastRenderedPageBreakCountFromEdit, wordLastRenderedPageBreakCount, isWordLastRenderedPageBreakContainer, wordDynamicBlockKeysFromEdit, wordDynamicBlockKeysFromNode, isWordDynamicBlockContainer, wordDynamicBlockKindFromElementName, wordNoteReferenceKeysFromEdit, validatedWordNoteReferenceKey, wordNoteReferenceKeysFromNode, isWordNoteReferenceContainer } from './wordDocumentEditor.part04.js';
import { repositionWordProtectedZeroWidthRuns, stripWordProtectedZeroWidthRuns, splitWordCurrentNodesAtOffset, wordCurrentTextLength, commonTextAffixes, isLowSurrogate, isHighSurrogate, sliceWordTextRunEdits, wordVisibleTextValue, revisionRuns, deletedWordRun, usedWordRevisionIds, wordRevisionElement, validatedRevisionMetadata, isEditableTextContainer, containsProtectedRunContent, patchParagraphFormat, patchTabStops, patchTrackedParagraphFormat, wordPropertyState, requireListNumberingId, requireParagraphListNumberingId, ensureWordListDefinitions, ensureWordCustomListDefinition, validateWordListDefinition, findMatchingListDefinition, addNumberingPictureBullet, pruneGeneratedWordListDefinitions, referencedWordNumberingIds, isGeneratedListId, collectPictureRelationshipIds, hasInternalRelationshipTarget, findCompatibleNumbering, createListAbstract, nextNumericId, createParagraph, createEditableRunNode, validateWordStructuredInlineElementExclusivity, validateWordStoryReferenceMark, wordStoryReferenceMarkElementName, validateWordNoteSeparatorMark, wordNoteSeparatorMarkElementName, createWordMathAstExpression } from './wordDocumentEditor.part05.js';
import { tableCellsForExactGridRange, tableCellAtGridColumn, setTableCellVerticalMerge, tableCellVerticalMerge, ensureWordTableGrid, tableRowGridColumnCount, tableCellGridSpan, setTableCellGridSpan, insertWordTableCellAtGridColumn, deleteWordTableCellAtGridColumn, createTableCell, validatedStructureIndex, createPageBreak, insertBodyBlock, patchSectionLayout, insertWordSectionBreak, deleteWordSectionBreak, setWordHeaderFooter, wordPageNumberField, deleteWordHeaderFooter, wordStoryReferenceInsertionIndex, insertWordNote, updateWordNote, updateWordNoteSpecialStory, nextWordSpecialNoteId, deleteWordNote, openWordNotesPart, ensureWordNotesPart, ensureWordSpecialNoteSettings, createWordNoteElement, createWordSpecialNote, requireWordNote, directWordChildrenInEngine, validatedWordNoteText, validatedWordSectionIndex, validatedPageLength, addWordImage, patchWordImageProperties, updateWordChart, updateWordChartEx } from './wordDocumentEditor.part07.js';
import { patchChartExSeriesName, ensureChartExSeriesData, patchChartExDimension, replaceChartExLevelPoints, insertBeforeDrawingChildren, updateWordDiagram, WORDPROCESSING_INK_URI, INKML_NAMESPACE, insertWordInk, updateWordInk, deleteWordInkDrawing, requireWordInkTarget, findWordInkTargets, validateWordInkEdit, createInkMlPart, patchInkMlBrush, patchInkMlTraces, inkBrushProperties, inkTraceFormatChannels, inkChannelsForTraces, inkTraceText, formatInkNumber, validatedOptionalDrawingText, updateWordLegacyDrawing, deleteWordLegacyDrawing, requireWordLegacyDrawing, patchVmlShapeStyle, vmlParentGroupCoordinateSpace, vmlGroupCoordinateSpace, parseVmlStyleDeclarations, engineVmlLayoutLength, roundVmlCoordinate, patchVmlTextBoxProperties, patchVmlTextBoxText, patchVmlWrap, patchVmlStyleAttribute, replaceWordOlePart, replaceWordOleLinkTarget, replaceWordOlePreview, replacePartRelationshipTarget, removeRelationshipAndUnusedPart, removePartIfUnreferenced, archivePartIsReferenced, sourcePartPathFromRelationships, getRelationshipId, closestAncestor, closestAncestorByLocalName, pruneEmptyLegacyContainers, validatedDrawingLength, validatedDrawingOffset, validatedDrawingRotation, validatedDrawingColor, validatedMimeType, decodeBinaryPart } from './wordDocumentEditor.part08.js';
import { safePartExtension, sanitizePartFileName, CHART_PLOT_LOCAL_NAMES, requireWordDrawing, patchChartSeriesName, patchChartSeriesValues, replaceChartCachePoints, resizeChartFormula, validateDrawingText, directDrawingChild, ensureDrawingChild, chartElement, setElementText, textNode, textContentInEngine, chartLegendPositionValue, patchDrawingPlacementAttributes, patchDrawingExtent, reorderDrawingPlacementChildren, drawingWrapElement, drawingWrapFromPlacement, drawingOffsetFromPlacement, addImageRelationship, ensurePartRelationship, relationshipTargetById, partRelationshipById, removePartRelationship, nextWordStoryPartPath, ensureWordDocumentSetting, removeWordDocumentSetting, ensureContentTypeOverride, removeContentTypeOverride, ensureImageContentType, patchValChild, patchToggleChild, patchNumericProperty, ensureWordChild, directWordChild, removeDirectWordChild, wordElement, wordValElement, wordAttribute, wordName, attribute, unqualifiedAttribute, wordRelationshipNamespace, ensureIgnorableNamespace, ensureNamespace, isWord, insertAfter, removeNode, findParent, findAncestor, visit, descendantElementsByLocalName, decodeImage, sanitizeImageName, uniquePartPath, relationshipPartPath, assertGridSize, randomWordId, deterministicWordIdentifier, pointUpdate, pointsToTwips, pointsToEmu, pointsToSignedEmu, numberValue, normalizeColor, positiveDimension, escapeXml } from './wordDocumentEditor.part09.js';

import { wordMeasure } from '../../parser/wordSchemaValues.js';
import { wordCellDirection, wordTableSide, wordTableWidthLexical } from './wordTableValues.js';

function importWordMathAstNode(context, node, budget, depth) {
    budget.nodes += 1;
    if (budget.nodes > 50_000 || depth > 128) {
        throw new TypeError('DOCX equation AST exceeds the structural safety limit');
    }
    if (node.kind === 'text') {
        if (typeof node.text !== 'string')
            throw new TypeError('DOCX equation text node must contain text');
        budget.text += node.text.length;
        if (budget.text > 5_000_000)
            throw new TypeError('DOCX equation AST text exceeds 5,000,000 characters');
        return { kind: 'text', value: node.text };
    }
    if (node.kind !== 'element' || !validXmlLocalName(node.name) || typeof node.namespaceUri !== 'string') {
        throw new TypeError('DOCX equation AST element name is invalid');
    }
    if (!Array.isArray(node.attributes) || node.attributes.length > 256 || !Array.isArray(node.children)) {
        throw new TypeError('DOCX equation AST element shape is invalid');
    }
    const name = importedMathQualifiedName(context, node.name, node.namespaceUri);
    const attributes = node.attributes.map((item) => {
        if (!validXmlLocalName(item.name) || typeof item.namespaceUri !== 'string' || typeof item.value !== 'string') {
            throw new TypeError('DOCX equation AST attribute is invalid');
        }
        if (item.namespaceUri === OOXML_NAMESPACE.xmlns) {
            throw new TypeError('DOCX equation AST must not provide namespace declaration attributes');
        }
        return attribute(importedMathQualifiedName(context, item.name, item.namespaceUri), item.value);
    });
    return ooxmlElement(name, attributes, node.children.map((child) => importWordMathAstNode(context, child, budget, depth + 1)));
}

function importedMathQualifiedName(context, localName, namespaceUri) {
    if (!namespaceUri)
        return ooxmlName('', localName, '');
    const prefix = namespaceUri === OOXML_NAMESPACE.math || namespaceUri === OOXML_NAMESPACE.strictMath
        ? 'm'
        : namespaceUri === OOXML_NAMESPACE.wordprocessingml || namespaceUri === OOXML_NAMESPACE.strictWordprocessingml
            ? context.wordPrefix
            : namespaceUri === OOXML_NAMESPACE.relationshipAttributes
                ? 'r'
                : namespaceUri === OOXML_NAMESPACE.xml
                    ? 'xml'
                    : existingNamespacePrefix(context.root, namespaceUri) ?? stableNamespacePrefix(namespaceUri);
    if (prefix !== 'xml')
        ensureNamespace(context.root, prefix, namespaceUri);
    return ooxmlName(prefix, localName, namespaceUri);
}

function existingNamespacePrefix(root, namespaceUri) {
    const declaration = root.attributes.find((item) => item.name.namespaceUri === OOXML_NAMESPACE.xmlns && item.value === namespaceUri);
    return declaration?.name.localName === 'xmlns' ? undefined : declaration?.name.localName;
}

function stableNamespacePrefix(namespaceUri) {
    let hash = 2166136261;
    for (const character of namespaceUri) {
        hash ^= character.codePointAt(0) ?? 0;
        hash = Math.imul(hash, 16777619);
    }
    return `ei${(hash >>> 0).toString(36)}`;
}

function validXmlLocalName(value) {
    return typeof value === 'string'
        && value.length > 0
        && value.length <= 1_024
        && /^[\p{L}_][\p{L}\p{N}_.-]*$/u.test(value);
}

function validatedWordHyperlink(value) {
    const href = value.trim();
    if (!href || href.length > 8_192)
        throw new TypeError('DOCX hyperlink must contain between 1 and 8,192 characters');
    if (href.startsWith('#')) {
        if (!/^#[\p{L}\p{N}_][\p{L}\p{N}_.:-]*$/u.test(href)) {
            throw new TypeError('DOCX bookmark hyperlink is invalid');
        }
        return href;
    }
    // A relative external file relationship is serialized without reading the
    // file or navigating to it. Absolute paths and URL schemes stay separate.
    if (/^\.\.?\//u.test(href)) {
        const suffix = href.replace(/^(?:\.\.\/)+|^\.\//u, '');
        for (const component of suffix.split('/')) {
            let decoded;
            try { decoded = decodeURIComponent(component); } catch { throw new TypeError('Invalid DOCX file link encoding'); }
            if (!decoded || decoded === '.' || decoded === '..' || /[\\/:?#\x00-\x1f\x7f]/u.test(component)
                || /[\\/:\x00-\x1f\x7f]/u.test(decoded))
                throw new TypeError('Invalid DOCX relative file link');
        }
        return href;
    }
    let url;
    try {
        url = new URL(href);
    }
    catch {
        throw new TypeError('DOCX external hyperlink must be an absolute URL');
    }
    if (!['http:', 'https:', 'mailto:'].includes(url.protocol)) {
        throw new TypeError(`DOCX hyperlink protocol is not allowed: ${url.protocol}`);
    }
    return href;
}

function createRun(context, edit) {
    if (typeof edit.text !== 'string')
        throw new TypeError('DOCX run text must be a string');
    if (edit.text.length > 5_000_000)
        throw new TypeError('DOCX run text is too large');
    const symbol = edit.symbol
        ? validatedWordSymbol(edit.symbol.codePoint, edit.symbol.fontFamily ?? edit.fontFamily)
        : undefined;
    if (symbol && edit.text !== String.fromCodePoint(symbol.codePoint)) {
        throw new TypeError('DOCX symbol run text must match its symbol code point');
    }
    if (symbol && edit.symbol?.fontFamily && edit.fontFamily
        && edit.symbol.fontFamily.trim() !== edit.fontFamily.trim()) {
        throw new TypeError('DOCX symbol run font families must agree');
    }
    if (edit.break)
        validateWordBreakEdit(edit);
    if (edit.lastRenderedPageBreak)
        validateWordLastRenderedPageBreakEdit(edit);
    if (edit.dynamicBlock)
        validateWordDynamicBlockEdit(edit);
    if (edit.hyphen)
        validateWordHyphenEdit(edit);
    if (edit.noteReference)
        validatedWordNoteReferenceKey(context, edit);
    if (edit.storyReferenceMark)
        validateWordStoryReferenceMark(context, edit);
    if (edit.noteSeparatorMark)
        validateWordNoteSeparatorMark(context, edit);
    if (edit.positionalTab)
        validateWordPositionalTabEdit(edit);
    if (edit.ruby)
        validateWordRubyEdit(edit, 0);
    const run = wordElement(context, 'r');
    const properties = wordElement(context, 'rPr');
    if (edit.styleId !== undefined) {
        const styleId = edit.styleId.trim();
        if (!styleId || styleId.length > 255) {
            throw new TypeError('DOCX character style ID must contain between 1 and 255 characters');
        }
        properties.children.push(wordValElement(context, 'rStyle', styleId));
    }
    const requestedFontFamily = symbol?.fontFamily ?? edit.fontFamily;
    if (requestedFontFamily) {
        const font = requestedFontFamily.trim();
        if (!font)
            throw new TypeError('DOCX font family cannot be empty');
        properties.children.push(wordElement(context, 'rFonts', [
            wordAttribute(context, 'ascii', font),
            wordAttribute(context, 'hAnsi', font),
            wordAttribute(context, 'eastAsia', font),
            ...(symbol ? [wordAttribute(context,'cs',font)] : []),
            ...(symbol?.codePoint > 0xffff ? [wordAttribute(context,'hint','default')] : []),
        ]));
    }
    if (edit.fontSize !== undefined) {
        if (!Number.isFinite(edit.fontSize) || edit.fontSize < 1 || edit.fontSize > 1638) {
            throw new TypeError('DOCX font size must be between 1 and 1638 points');
        }
        const size = String(Math.round(edit.fontSize * 2));
        properties.children.push(wordValElement(context, 'sz', size), wordValElement(context, 'szCs', size));
    }
    if (edit.bold !== undefined)
        properties.children.push(edit.bold
            ? wordElement(context, 'b')
            : wordValElement(context, 'b', '0'));
    if (edit.italic !== undefined)
        properties.children.push(edit.italic
            ? wordElement(context, 'i')
            : wordValElement(context, 'i', '0'));
    if (edit.underline !== undefined)
        properties.children.push(wordValElement(context, 'u', edit.underline ? 'single' : 'none'));
    if (edit.strike !== undefined)
        properties.children.push(edit.strike
            ? wordElement(context, 'strike')
            : wordValElement(context, 'strike', '0'));
    const color = normalizeColor(edit.color);
    if (color)
        properties.children.push(wordValElement(context, 'color', color));
    const highlight = normalizeColor(edit.highlight);
    if (highlight)
        properties.children.push(wordElement(context, 'shd', [
            wordAttribute(context, 'val', 'clear'),
            wordAttribute(context, 'color', 'auto'),
            wordAttribute(context, 'fill', highlight),
        ]));
    if (edit.verticalAlign)
        properties.children.push(wordValElement(context, 'vertAlign', edit.verticalAlign));
    if (edit.rightToLeft !== undefined)
        properties.children.push(edit.rightToLeft
            ? wordElement(context, 'rtl')
            : wordValElement(context, 'rtl', '0'));
    if (edit.complexScript !== undefined)
        properties.children.push(edit.complexScript
            ? wordElement(context, 'cs')
            : wordValElement(context, 'cs', '0'));
    if (edit.eastAsianLayout) {
        const layout = edit.eastAsianLayout;
        if (layout.id !== undefined && (!Number.isSafeInteger(layout.id) || layout.id < 0 || layout.id > 255)) {
            throw new TypeError('DOCX East Asian layout ID must be an integer from 0 to 255');
        }
        const attributes = [
            ...(layout.id === undefined ? [] : [wordAttribute(context, 'id', String(layout.id))]),
            ...(layout.combine === undefined ? [] : [wordAttribute(context, 'combine', layout.combine ? '1' : '0')]),
            ...(layout.combineBrackets === undefined ? [] : [wordAttribute(context, 'combineBrackets', layout.combineBrackets)]),
            ...(layout.vertical === undefined ? [] : [wordAttribute(context, 'vert', layout.vertical ? '1' : '0')]),
            ...(layout.verticalCompress === undefined ? [] : [wordAttribute(context, 'vertCompress', layout.verticalCompress ? '1' : '0')]),
        ];
        properties.children.push(wordElement(context, 'eastAsianLayout', attributes));
    }
    // Paragraph edits (including splitting a run for a hyperlink) carry the
    // per-script attributes. Do not flatten them into the ASCII font or size.
    if (!symbol) {
        const values = {};
        for (const key of ['asciiFont','eastAsiaFont','complexScriptFont','complexScriptFontSize','complexBold','complexItalic',
            'capitalization','hidden','kerning','ligatures','characterSpacing','fitWidth','scaling','position','snapToGrid','emphasis','highlightName',
            'underlineStyle','underlineColor','doubleStrike','glyphFill','glyphOutline','glyphDepth','glyphGlow','glyphShadow','glyphReflection']) {
            if (edit[key] !== undefined) values[key] = edit[key];
        }
        if (Object.keys(values).length) {
            validateWordRunFormat(values);
            patchRunProperties(context, properties, values);
        }
        if (edit.highAnsiFont && typeof edit.highAnsiFont === 'string' && edit.highAnsiFont !== edit.asciiFont)
            setOoxmlAttribute(ensureWordChild(context,properties,'rFonts'),wordName(context,'hAnsi'),edit.highAnsiFont);
    }
    if (properties.children.length > 0)
        run.children.push(properties);
    if (edit.lastRenderedPageBreak) {
        run.children.push(wordElement(context, 'lastRenderedPageBreak'));
    }
    else if (edit.dynamicBlock) {
        run.children.push(wordElement(context, wordDynamicBlockElementName(edit.dynamicBlock.kind)));
    }
    else if (edit.noteReference) {
        run.children.push(wordElement(context, `${edit.noteReference.noteType}Reference`, [
            wordAttribute(context, 'id', edit.noteReference.noteId),
        ]));
    }
    else if (edit.storyReferenceMark) {
        run.children.push(wordElement(context, wordStoryReferenceMarkElementName(edit.storyReferenceMark.kind)));
    }
    else if (edit.noteSeparatorMark) {
        run.children.push(wordElement(context, wordNoteSeparatorMarkElementName(edit.noteSeparatorMark.kind)));
    }
    else if (edit.hyphen) {
        run.children.push(wordElement(context, edit.hyphen.kind === 'optional' ? 'softHyphen' : 'noBreakHyphen'));
    }
    else if (edit.ruby) {
        run.children.push(createWordRuby(context, edit.ruby));
    }
    else if (edit.positionalTab) {
        run.children.push(wordElement(context, 'ptab', [
            wordAttribute(context, 'alignment', edit.positionalTab.alignment),
            wordAttribute(context, 'relativeTo', edit.positionalTab.relativeTo),
            wordAttribute(context, 'leader', edit.positionalTab.leader),
        ]));
    }
    // w:sym/@w:char is a two-byte hex number. A supplementary symbol
    // stays Unicode text for every reader. Scope the optional identity to
    // that text node so conversions and deletions remove it automatically.
    else if (symbol) {
        if (edit.symbol.extended===true) {
            if (/\p{Cc}/u.test(edit.text)) throw new TypeError('Invalid DOCX symbol fallback character');
            const fallback=wordElement(context,'t',[],[{kind:'text',value:edit.text}]);
            run.children.push(extendedSymbolChoice(symbol,fallback));
        } else if (symbol.codePoint <= 0xffff) {
            run.children.push(wordElement(context, 'sym', [
                wordAttribute(context, 'font', symbol.fontFamily),
                wordAttribute(context, 'char', symbol.hex),
            ]));
        } else {
            const text = wordElement(context, 't', [], [{ kind: 'text', value: edit.text }]);
            ensureIgnorableNamespace(text, 'eink', OOXML_NAMESPACE.mokrewWordIdentifiers);
            setOoxmlAttribute(text, ooxmlName('eink','symbol',OOXML_NAMESPACE.mokrewWordIdentifiers), symbol.hex);
            run.children.push(text);
        }
    }
    else if (edit.break) {
        const wordBreak = edit.break;
        if (wordBreak.source === 'cr') {
            run.children.push(wordElement(context, 'cr'));
        }
        else {
            run.children.push(wordElement(context, 'br', [
                ...(wordBreak.kind === 'line' ? [] : [wordAttribute(context, 'type', wordBreak.kind)]),
                ...(wordBreak.clear === undefined ? [] : [wordAttribute(context, 'clear', wordBreak.clear)]),
            ]));
        }
    }
    else {
        for (const segment of edit.text.split(/([\t\n\u00ad\u2011])/u)) {
            if (segment === '\t')
                run.children.push(wordElement(context, 'tab'));
            else if (segment === '\n')
                run.children.push(wordElement(context, 'br'));
            else if (segment === '\u00ad' || segment === '\u2011')
                run.children.push(wordElement(context, segment === '\u00ad' ? 'softHyphen' : 'noBreakHyphen'));
            else if (segment) {
                run.children.push(wordElement(context, 't', [attribute(ooxmlName('xml', 'space', OOXML_NAMESPACE.xml), 'preserve')], [{ kind: 'text', value: segment }]));
            }
        }
    }
    return run;
}

function validateWordLastRenderedPageBreakEdit(edit) {
    if (edit.lastRenderedPageBreak !== true || edit.text !== '') {
        throw new TypeError('DOCX last-rendered page break metadata must be a zero-width run');
    }
    if (edit.href)
        throw new TypeError('DOCX last-rendered page break cannot also be a hyperlink');
}

function validateWordDynamicBlockEdit(edit) {
    if (edit.text !== '\uFFFC') {
        throw new TypeError('DOCX protected dynamic block run text must be one object replacement character');
    }
    wordDynamicBlockElementName(edit.dynamicBlock.kind);
    if (edit.href)
        throw new TypeError('DOCX protected dynamic block cannot also be a hyperlink');
}

function wordDynamicBlockElementName(kind) {
    const elements = {
        'day-short': 'dayShort',
        'day-long': 'dayLong',
        'month-short': 'monthShort',
        'month-long': 'monthLong',
        'year-short': 'yearShort',
        'year-long': 'yearLong',
        'page-number': 'pgNum',
    };
    const element = elements[kind];
    if (!element)
        throw new TypeError('DOCX dynamicBlock kind is invalid');
    return element;
}

function validateWordHyphenEdit(edit) {
    const hyphen = edit.hyphen;
    if (hyphen.kind !== 'non-breaking' && hyphen.kind !== 'optional') {
        throw new TypeError('DOCX hyphen kind must be non-breaking or optional');
    }
    const expected = hyphen.kind === 'optional' ? '\u00AD' : '\u2011';
    if (edit.text !== expected) {
        throw new TypeError(`DOCX ${hyphen.kind} hyphen run text must be ${hyphen.kind === 'optional' ? 'a soft hyphen' : 'a non-breaking hyphen'}`);
    }
    if (edit.href)
        throw new TypeError('DOCX hyphen run cannot also be a hyperlink');
}

function validateWordPositionalTabEdit(edit) {
    const tab = edit.positionalTab;
    if (edit.text !== '\t')
        throw new TypeError('DOCX positional tab run text must be one tab');
    if (edit.href)
        throw new TypeError('DOCX positional tab run cannot also be a hyperlink');
    if (tab.alignment !== 'left' && tab.alignment !== 'center' && tab.alignment !== 'right') {
        throw new TypeError('DOCX positional tab alignment must be left, center, or right');
    }
    if (tab.relativeTo !== 'margin' && tab.relativeTo !== 'indent') {
        throw new TypeError('DOCX positional tab relativeTo must be margin or indent');
    }
    if (tab.leader !== 'none' && tab.leader !== 'dot' && tab.leader !== 'hyphen'
        && tab.leader !== 'underscore' && tab.leader !== 'middleDot') {
        throw new TypeError('DOCX positional tab leader is invalid');
    }
}

function validateWordRubyEdit(edit, depth) {
    const ruby = edit.ruby;
    if (depth > 32)
        throw new TypeError('DOCX ruby nesting exceeds 32 levels');
    if (edit.href)
        throw new TypeError('DOCX ruby run cannot also be a hyperlink');
    const alignments = new Set(['center', 'distributeLetter', 'distributeSpace', 'left', 'right', 'rightVertical']);
    if (!alignments.has(ruby.alignment))
        throw new TypeError('DOCX ruby alignment is invalid');
    for (const [name, value] of [
        ['fontSize', ruby.fontSize], ['raise', ruby.raise], ['baseFontSize', ruby.baseFontSize],
    ]) {
        if (!Number.isFinite(value) || value < 0 || value > 400) {
            throw new TypeError(`DOCX ruby ${name} must be between 0 and 400 points`);
        }
    }
    if (!ruby.language.trim() || ruby.language.length > 255) {
        throw new TypeError('DOCX ruby language must contain between 1 and 255 characters');
    }
    if (ruby.annotationRuns.length > 10_000 || ruby.baseRuns.length > 10_000) {
        throw new TypeError('DOCX ruby content exceeds 10,000 runs');
    }
    const baseText = ruby.baseRuns.map((run) => run.text).join('');
    if (edit.text !== baseText)
        throw new TypeError('DOCX ruby run text must match its base text');
    for (const nested of [...ruby.annotationRuns, ...ruby.baseRuns]) {
        if (nested.ruby)
            validateWordRubyEdit(nested, depth + 1);
    }
}

function createWordRuby(context, ruby) {
    const halfPointsValue = (value) => String(Math.round(value * 2));
    return wordElement(context, 'ruby', [], [
        wordElement(context, 'rubyPr', [], [
            wordValElement(context, 'rubyAlign', ruby.alignment),
            wordValElement(context, 'hps', halfPointsValue(ruby.fontSize)),
            wordValElement(context, 'hpsRaise', halfPointsValue(ruby.raise)),
            wordValElement(context, 'hpsBaseText', halfPointsValue(ruby.baseFontSize)),
            wordValElement(context, 'lid', ruby.language.trim()),
            ...(ruby.dirty === undefined ? [] : [ruby.dirty
                    ? wordElement(context, 'dirty')
                    : wordValElement(context, 'dirty', '0')]),
        ]),
        wordElement(context, 'rt', [], ruby.annotationRuns.map((run) => createEditableRunNode(context, run))),
        wordElement(context, 'rubyBase', [], ruby.baseRuns.map((run) => createEditableRunNode(context, run))),
    ]);
}

function validateWordBreakEdit(edit) {
    const wordBreak = edit.break;
    if (edit.text !== '\n')
        throw new TypeError('DOCX break run text must be one newline');
    if (wordBreak.kind !== 'line' && wordBreak.kind !== 'page' && wordBreak.kind !== 'column') {
        throw new TypeError('DOCX break kind must be line, page, or column');
    }
    if (wordBreak.source !== 'br' && wordBreak.source !== 'cr') {
        throw new TypeError('DOCX break source must be br or cr');
    }
    if (wordBreak.clear !== undefined
        && wordBreak.clear !== 'none' && wordBreak.clear !== 'left'
        && wordBreak.clear !== 'right' && wordBreak.clear !== 'all') {
        throw new TypeError('DOCX break clear must be none, left, right, or all');
    }
    if (wordBreak.source === 'cr' && (wordBreak.kind !== 'line' || wordBreak.clear !== undefined)) {
        throw new TypeError('DOCX carriage return supports only a line break without clear');
    }
}

function createTable(context, rows, columns, firstParagraphId, {tableSizing, columnWidth, design, contentTemplate, rowHeight, indent} = {}) {
    if(rowHeight!==undefined&&(!Number.isFinite(rowHeight)||rowHeight<1||rowHeight>1584))
        throw new RangeError('Invalid initial Word row height');
    if(indent!==undefined&&(!Number.isFinite(indent)||indent<0||indent>1584))
        throw new RangeError('Invalid initial Word table indent');
    const preset=resolveTableDesign(rows,columns,design,contentTemplate);
    const paint=preset&&tablePaint(preset);
    if (tableSizing !== undefined && !['fixed','contents','window'].includes(tableSizing))
        throw new TypeError('Invalid DOCX table sizing');
    if (tableSizing === 'fixed' && (!Number.isFinite(columnWidth) || columnWidth < .25 || columnWidth > 1584))
        throw new RangeError('DOCX fixed column width must be between 0.25 and 1584 points');
    const fixed = tableSizing === 'fixed', window = tableSizing === 'window';
    const gridWidth = fixed ? Math.round(columnWidth*20) : 2400;
    const table = wordElement(context, 'tbl');
    assignNewStructuralIdentity(table);
    const properties = wordElement(context, 'tblPr');
    properties.children.push(wordElement(context, 'tblW', [wordAttribute(context, 'w', wordTableWidthLexical(context.wordNamespace, 'auto', 0)), wordAttribute(context, 'type', 'auto')]));
    const borders = wordElement(context, 'tblBorders');
    for (const side of ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']) {
        borders.children.push(wordElement(context, wordTableSide(context.wordNamespace, side), [
            wordAttribute(context, 'val', 'single'), wordAttribute(context, 'sz', '4'), wordAttribute(context, 'color', 'B7B7B7'),
        ]));
    }
    properties.children.push(borders);
    if (paint) {
        const outer={style:'single',color:preset.accent,size:.75};
        const divider={style:'single',color:paint.edge,size:.5};
        patchWordBorders(context,properties,'tblBorders',{
            top:outer,bottom:outer,left:outer,right:outer,
            insideHorizontal:paint.rows?divider:{style:'nil'},
            insideVertical:paint.columns?divider:{style:'nil'},
        });
    }
    if(indent!==undefined)patchWordTableProperties(context,properties,{indent});
    if (tableSizing) patchWordTableProperties(context, properties, {
        layout: fixed ? 'fixed' : 'autofit',
        width: fixed ? {type:'points',value:gridWidth*columns/20} : window ? {type:'percent',value:100} : {type:'auto'},
    });
    // Set new-table options here, never while reading an existing table.
    // Strict supports only the six named flags.
    const look = [
        wordAttribute(context, 'firstRow', '1'), wordAttribute(context, 'lastRow', '0'),
        wordAttribute(context, 'firstColumn', '1'), wordAttribute(context, 'lastColumn', '0'),
        wordAttribute(context, 'noHBand', '0'), wordAttribute(context, 'noVBand', '1'),
    ];
    if (context.wordNamespace === OOXML_NAMESPACE.wordprocessingml)
        look.push(wordAttribute(context, 'val', '04A0'));
    insertWordPropertyChild(context, properties, wordElement(context, 'tblLook', look));
    table.children.push(properties);
    const grid = wordElement(context, 'tblGrid');
    for (let column = 0; column < columns; column += 1)
        grid.children.push(wordElement(context, 'gridCol', [wordAttribute(context, 'w', String(gridWidth))]));
    table.children.push(grid);
    for (let row = 0; row < rows; row += 1) {
        const rowElement = wordElement(context, 'tr');
        assignNewStructuralIdentity(rowElement);
        if(rowHeight!==undefined){
            const props=wordElement(context,'trPr');
            patchWordTableRowProperties(context,props,{height:rowHeight,heightRule:'at-least'});
            rowElement.children.push(props);
        }
        for (let column = 0; column < columns; column += 1) {
            const tone=paint?.cell(row,column);
            const run=tone?{text:preset.cells?.[row][column]??'',bold:tone.bold,color:tone.color}:undefined;
            const cell=createTableCell(context,String(gridWidth),row===0&&column===0?firstParagraphId:undefined,run);
            if(tone) patchWordShading(context,directWordChild(cell,'tcPr'),{pattern:'clear',fill:tone.fill});
            if (tableSizing && !fixed) patchWordTableWidth(context,directWordChild(cell,'tcPr'),'tcW',
                window ? {type:'percent',value:100/columns} : {type:'auto'});
            rowElement.children.push(cell);
        }
        table.children.push(rowElement);
    }
    return table;
}

function setWordTableProperties(context, table, edit, trackChanges, metadata) {
    patchTrackedWordProperties(context, table, 'tblPr', 'tblPrChange', 0, trackChanges, metadata, 'table format', (properties) => patchWordTableProperties(context, properties, edit));
}

function setWordTableRowProperties(context, table, rowOrIndex, edit, trackChanges, metadata) {
    let row = rowOrIndex;
    if (typeof rowOrIndex === 'number') {
        const rows = tableRows(table);
        row = rows[validatedStructureIndex(rowOrIndex, rows.length, false, 'rowIndex')];
    }
    patchTrackedWordProperties(context, row, 'trPr', 'trPrChange', 0, trackChanges, metadata, 'row format', (properties) => patchWordTableRowProperties(context, properties, edit));
}

function setWordTableCellProperties(context, cell, edit, trackChanges, metadata) {
    patchTrackedWordProperties(context, cell, 'tcPr', 'tcPrChange', 0, trackChanges, metadata, 'cell format', (properties) => patchWordTableCellProperties(context, properties, edit));
}

function patchTrackedWordProperties(context, owner, propertiesName, revisionName, propertiesIndex, trackChanges, metadata, description, patch) {
    const existing = directWordChild(owner, propertiesName);
    if (trackChanges && existing && directWordChild(existing, revisionName)) {
        throw new Error(`DOCX element contains an unresolved ${description} revision`);
    }
    const snapshot = existing
        ? cloneWordElement(existing, existing.children.map(cloneOoxmlNode))
        : wordElement(context, propertiesName);
    const before = wordPropertyState(snapshot);
    const properties = existing ?? ensureWordChild(context, owner, propertiesName, propertiesIndex);
    patch(properties);
    const after = wordPropertyState(properties);
    if (before === after || !trackChanges)
        return;
    const { author, date } = validatedRevisionMetadata(metadata);
    const ids = usedWordRevisionIds(context);
    insertWordPropertyChild(context, properties, wordElement(context, revisionName, [
        wordAttribute(context, 'id', nextNumericId(ids, 0)),
        wordAttribute(context, 'author', author),
        wordAttribute(context, 'date', date),
    ], [snapshot]));
}

function patchWordTableLook(context, properties, look) {
    if (look === undefined) return;
    // A full six-flag snapshot prevents masked transitional bits from
    // re-enabling a checkbox when the file is opened in another editor.
    const keys = ['firstRow','lastRow','firstColumn','lastColumn','horizontalBanding','verticalBanding'];
    if (!look || Object.keys(look).length !== 6 || !keys.every(k => typeof look[k] === 'boolean'))
        throw new TypeError('Specify all six DOCX table style flags');
    const present = directWordChild(properties,'tblLook');
    const node = present ?? wordElement(context,'tblLook');
    const flags = keys.map((k,index) => index < 4 ? look[k] : !look[k]);
    const names = [...keys.slice(0,4),'noHBand','noVBand'];
    names.forEach((k,index) => setOoxmlAttribute(node,wordName(context,k), flags[index] ? '1' : '0'));
    if (context.wordNamespace === OOXML_NAMESPACE.wordprocessingml) {
        const mask = flags.reduce((n,on,index) => on ? n | (32 << index) : n,0);
        setOoxmlAttribute(node,wordName(context,'val'),mask.toString(16).toUpperCase().padStart(4,'0'));
    }
    if (!present) insertWordPropertyChild(context,properties,node);
}

function patchWordTableProperties(context, properties, edit) {
    patchWordTableLook(context,properties,edit.look);
    patchWordPropertyValue(context, properties, 'tblStyle', edit.styleId, 'val');
    patchWordPropertyValue(context, properties, 'tblCaption', edit.caption, 'val');
    patchWordPropertyValue(context, properties, 'tblDescription', edit.description, 'val');
    patchWordTableWidth(context, properties, 'tblW', edit.width);
    const bidi = directWordChild(properties, 'bidiVisual');
    const rtl = bidi && !['0','false','off'].includes(getOoxmlAttribute(bidi, context.wordNamespace, 'val'));
    const logicalSide = rtl && context.wordNamespace === OOXML_NAMESPACE.strictWordprocessingml
        ? edit.alignment === 'left' ? 'right' : edit.alignment === 'right' ? 'left' : edit.alignment
        : edit.alignment;
    patchWordPropertyValue(context, properties, 'jc', wordTableSide(context.wordNamespace, logicalSide), 'val');
    patchWordPropertyValue(context, properties, 'tblLayout', edit.layout, 'type');
    patchWordPointMeasure(context, properties, 'tblInd', edit.indent);
    patchWordPointMeasure(context, properties, 'tblCellSpacing', edit.cellSpacing);
    patchWordCellMargins(context, properties, edit.cellMargins, 'tblCellMar');
    patchWordShading(context, properties, edit.shading);
    patchWordBorders(context, properties, 'tblBorders', edit.borders);
}

function patchWordTableRowProperties(context, properties, edit) {
    if (edit.height !== undefined || edit.heightRule !== undefined) {
        const existing = directWordChild(properties, 'trHeight');
        if (edit.height === null) {
            if (existing)
                removeNode(properties, existing);
        }
        else {
            const height = existing ?? wordElement(context, 'trHeight');
            if (edit.height !== undefined) {
                setOoxmlAttribute(height, wordName(context, 'val'), String(Math.round(validatedPointValue(edit.height, 'row height') * 20)));
            }
            else if (!getOoxmlAttribute(height, context.wordNamespace, 'val')) {
                throw new TypeError('DOCX row height rule requires an existing row height');
            }
            if (edit.heightRule !== undefined) {
                setOoxmlAttribute(height, wordName(context, 'hRule'), edit.heightRule === null
                    ? undefined
                    : edit.heightRule === 'at-least' ? 'atLeast' : edit.heightRule);
            }
            if (!existing)
                insertWordPropertyChild(context, properties, height);
        }
    }
    patchWordPropertyToggle(context, properties, 'tblHeader', edit.repeatHeader);
    patchWordPropertyToggle(context, properties, 'cantSplit', edit.cantSplit);
}

function patchWordTableCellProperties(context, properties, edit) {
    patchWordTableWidth(context, properties, 'tcW', edit.width);
    patchWordPropertyValue(context, properties, 'vAlign', edit.verticalAlign, 'val');
    if (edit.textDirection !== undefined && edit.textDirection !== null) {
        validateWordTableTextDirection(edit.textDirection);
    }
    patchWordPropertyValue(context, properties, 'textDirection', wordCellDirection(context.wordNamespace, edit.textDirection), 'val');
    patchWordShading(context, properties, edit.shading);
    patchWordBorders(context, properties, 'tcBorders', edit.borders);
    patchWordCellMargins(context, properties, edit.margins);
    patchWordPropertyToggle(context, properties, 'tcFitText', edit.fitText);
}

function patchWordPropertyValue(context, properties, localName, value, attributeName) {
    if (value === undefined)
        return;
    const existing = directWordChild(properties, localName);
    if (value === null) {
        if (existing)
            removeNode(properties, existing);
        return;
    }
    const normalized = value.trim();
    if (!normalized || normalized.length > 255) {
        throw new TypeError(`DOCX ${localName} value must contain between 1 and 255 characters`);
    }
    const target = existing ?? wordElement(context, localName);
    setOoxmlAttribute(target, wordName(context, attributeName), normalized);
    if (!existing)
        insertWordPropertyChild(context, properties, target);
}

function patchWordPropertyToggle(context, properties, localName, value) {
    if (value === undefined)
        return;
    const existing = directWordChild(properties, localName);
    if (value === null) {
        if (existing)
            removeNode(properties, existing);
        return;
    }
    const target = existing ?? wordElement(context, localName);
    setOoxmlAttribute(target, wordName(context, 'val'), value ? undefined : '0');
    if (!existing)
        insertWordPropertyChild(context, properties, target);
}

function patchWordTableWidth(context, properties, localName, width) {
    if (width === undefined)
        return;
    const existing = directWordChild(properties, localName);
    if (width === null) {
        if (existing)
            removeNode(properties, existing);
        return;
    }
    const target = existing ?? wordElement(context, localName);
    if (width.type === 'auto') {
        setOoxmlAttribute(target, wordName(context, 'type'), 'auto');
        setOoxmlAttribute(target, wordName(context, 'w'), wordTableWidthLexical(context.wordNamespace, 'auto', 0));
    }
    else {
        if (width.value === undefined)
            throw new TypeError(`DOCX ${width.type} table width requires a value`);
        const value = validatedPointValue(width.value, 'table width');
        if (width.type === 'percent' && value > 600) {
            throw new TypeError('DOCX table width percent must not exceed 600');
        }
        const type = width.type === 'percent' ? 'pct' : 'dxa';
        setOoxmlAttribute(target, wordName(context, 'type'), type);
        setOoxmlAttribute(target, wordName(context, 'w'), wordTableWidthLexical(
            context.wordNamespace, type, Math.round(value * (type === 'pct' ? 50 : 20)),
        ));
    }
    if (!existing)
        insertWordPropertyChild(context, properties, target);
}

function patchWordPointMeasure(context, properties, localName, value) {
    if (value === undefined)
        return;
    const existing = directWordChild(properties, localName);
    if (value === null) {
        if (existing)
            removeNode(properties, existing);
        return;
    }
    const target = existing ?? wordElement(context, localName);
    setOoxmlAttribute(target, wordName(context, 'type'), 'dxa');
    setOoxmlAttribute(target, wordName(context, 'w'), wordTableWidthLexical(context.wordNamespace, 'dxa', Math.round(validatedPointValue(value, localName) * 20)));
    if (!existing)
        insertWordPropertyChild(context, properties, target);
}

function patchWordShading(context, properties, shading) {
    if (shading === undefined)
        return;
    const existing = directWordChild(properties, 'shd');
    if (shading === null || Object.keys(shading).length === 0) {
        if (existing)
            removeNode(properties, existing);
        return;
    }
    const target = existing ?? wordElement(context, 'shd');
    target.attributes = [];
    if (shading.pattern !== undefined) {
        const pattern = validatedShortToken(shading.pattern, 'shading pattern');
        target.attributes.push(wordAttribute(context, 'val', pattern));
    }
    if (shading.color !== undefined)
        target.attributes.push(wordAttribute(context, 'color', validatedOoxmlColor(shading.color)));
    if (shading.fill !== undefined)
        target.attributes.push(wordAttribute(context, 'fill', validatedOoxmlColor(shading.fill)));
    if (shading.themeFill !== undefined) {
        if (!/^(?:dark[12]|light[12]|accent[1-6]|hyperlink|followedHyperlink)$/u.test(shading.themeFill)) {
            throw new TypeError('Invalid DOCX shading theme color');
        }
        target.attributes.push(wordAttribute(context, 'themeFill', shading.themeFill));
        for(const key of ['themeFillTint','themeFillShade']) {
            const value=shading[key];
            if(value===undefined)continue;
            if(typeof value!=='string'||!/^[a-f\d]{2}$/iu.test(value))
                throw new TypeError('Invalid DOCX shading brightness');
            target.attributes.push(wordAttribute(context,key,value.toUpperCase()));
        }
    }
    if (!existing)
        insertWordPropertyChild(context, properties, target);
}

function patchWordBorders(context, properties, localName, borders) {
    if (borders === undefined)
        return;
    const existing = directWordChild(properties, localName);
    if (borders === null || Object.keys(borders).length === 0) {
        if (existing)
            removeNode(properties, existing);
        return;
    }
    const target = existing ?? wordElement(context, localName);
    target.attributes = [];
    target.children = [];
    const entries = [
        ['top', 'top'], ['left', 'left'], ['bottom', 'bottom'], ['right', 'right'],
        ['insideHorizontal', 'insideH'], ['insideVertical', 'insideV'],
        ...(localName === 'tcBorders' ? [['diagonalDown','tl2br'],['diagonalUp','tr2bl']] : []),
    ];
    for (const [propertyName, xmlName] of entries) {
        const border = borders[propertyName];
        if (!border)
            continue;
        const attributes = [wordAttribute(context, 'val', validatedShortToken(border.style, 'border style'))];
        if (border.color !== undefined)
            attributes.push(wordAttribute(context, 'color', validatedOoxmlColor(border.color)));
        if (border.size !== undefined)
            attributes.push(wordAttribute(context, 'sz', String(Math.round(validatedPointValue(border.size, 'border size') * 8))));
        if (border.space !== undefined)
            attributes.push(wordAttribute(context, 'space', String(Math.round(validatedPointValue(border.space, 'border space')))));
        target.children.push(wordElement(context, wordTableSide(context.wordNamespace, xmlName), attributes));
    }
    if (!existing)
        insertWordPropertyChild(context, properties, target);
}

export function patchWordCellBorderEdges(context, cell, edges) {
    if (!edges || typeof edges !== 'object' || Array.isArray(edges) || !Object.keys(edges).length
        || Object.keys(edges).some(side => !['top', 'bottom', 'left', 'right'].includes(side))) {
        throw new TypeError('Select an existing Word table cell edge');
    }
    const properties = ensureWordChild(context, cell, 'tcPr', 0);
    let borders = directWordChild(properties, 'tcBorders');
    if (!borders) {
        borders = wordElement(context, 'tcBorders');
        insertWordPropertyChild(context, properties, borders);
    }
    for (const [side, format] of Object.entries(edges)) {
        const name = wordTableSide(context.wordNamespace, side);
        const alias = side === 'left' ? 'start' : side === 'right' ? 'end' : side;
        const old = childOoxmlElements(borders).filter(node => [side, alias].some(key => isWord(node, key)));
        for (const border of old) removeNode(borders, border);
        const attributes = [wordAttribute(context, 'val', validatedShortToken(format?.style, 'border style'))];
        if (format.color !== undefined) attributes.push(wordAttribute(context, 'color', validatedOoxmlColor(format.color)));
        if (format.size !== undefined) attributes.push(wordAttribute(context, 'sz', String(Math.round(validatedPointValue(format.size, 'border size') * 8))));
        insertWordPropertyChild(context, borders, wordElement(context, name, attributes));
    }
}

function patchWordCellMargins(context, properties, margins, name = 'tcMar') {
    if (margins === undefined)
        return;
    const existing = directWordChild(properties, name);
    if (margins === null || Object.keys(margins).length === 0) {
        if (existing)
            removeNode(properties, existing);
        return;
    }
    const target = existing ?? wordElement(context, name);
    target.attributes = [];
    target.children = [];
    for (const side of ['top', 'left', 'bottom', 'right']) {
        const value = margins[side];
        if (value === undefined)
            continue;
        target.children.push(wordElement(context, wordTableSide(context.wordNamespace, side), [
            wordAttribute(context, 'w', wordTableWidthLexical(context.wordNamespace, 'dxa', Math.round(validatedPointValue(value, `cell margin ${side}`) * 20))),
            wordAttribute(context, 'type', 'dxa'),
        ]));
    }
    if (!existing)
        insertWordPropertyChild(context, properties, target);
}

function validatedPointValue(value, description) {
    if (!Number.isFinite(value) || value < 0 || value > 1_000_000) {
        throw new TypeError(`DOCX ${description} must be a finite non-negative number`);
    }
    return value;
}

function validatedShortToken(value, description) {
    const normalized = value.trim();
    if (!normalized || normalized.length > 64 || /\s/u.test(normalized)) {
        throw new TypeError(`DOCX ${description} must be a non-empty token of at most 64 characters`);
    }
    return normalized;
}

function validatedOoxmlColor(value) {
    const normalized = value.trim().replace(/^#/u, '').toUpperCase();
    if (normalized !== 'AUTO' && !/^[0-9A-F]{6}$/u.test(normalized)) {
        throw new TypeError('DOCX color must be a six-digit RGB value or auto');
    }
    return normalized === 'AUTO' ? 'auto' : normalized;
}

function validateWordTableTextDirection(value) {
    const supported = new Set([
        'lr', 'lrTb', 'lrTbV', 'lrV', 'rl', 'rlV', 'tb', 'tbLrV', 'tbRl', 'tbRlV', 'tbV', 'btLr',
    ]);
    if (!supported.has(value))
        throw new TypeError(`DOCX table cell text direction is unsupported: ${value}`);
}

function insertWordPropertyChild(context, properties, child) {
    const order = {
        pPr: [
            'pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl', 'numPr',
            'suppressLineNumbers', 'pBdr', 'shd', 'tabs', 'suppressAutoHyphens', 'kinsoku', 'wordWrap',
            'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd', 'snapToGrid',
            'spacing', 'ind', 'contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc', 'textDirection',
            'textAlignment', 'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr', 'sectPr', 'pPrChange',
        ],
        tblPr: [
            'tblStyle', 'tblpPr', 'tblOverlap', 'bidiVisual', 'tblStyleRowBandSize', 'tblStyleColBandSize',
            'tblW', 'jc', 'tblCellSpacing', 'tblInd', 'tblBorders', 'shd', 'tblLayout', 'tblCellMar',
            'tblLook', 'tblCaption', 'tblDescription', 'tblPrChange',
        ],
        trPr: [
            'cnfStyle', 'divId', 'gridBefore', 'gridAfter', 'wBefore', 'wAfter', 'cantSplit', 'trHeight',
            'tblHeader', 'tblCellSpacing', 'jc', 'hidden', 'ins', 'del', 'trPrChange',
        ],
        tcPr: [
            'cnfStyle', 'tcW', 'gridSpan', 'hMerge', 'vMerge', 'tcBorders', 'shd', 'noWrap', 'tcMar',
            'textDirection', 'tcFitText', 'vAlign', 'hideMark', 'headers', 'cellIns', 'cellDel', 'cellMerge',
            'tcPrChange',
        ],
        tcBorders: ['top', 'start', 'left', 'bottom', 'end', 'right', 'insideH', 'insideV', 'tl2br', 'tr2bl'],
        sectPr: [
            'headerReference', 'footerReference', 'footnotePr', 'endnotePr', 'type', 'pgSz', 'pgMar',
            'paperSrc', 'pgBorders', 'lnNumType', 'pgNumType', 'cols', 'formProt', 'vAlign', 'noEndnote',
            'titlePg', 'textDirection', 'bidi', 'rtlGutter', 'docGrid', 'printerSettings', 'sectPrChange',
        ],
    };
    const names = order[properties.name.localName];
    const rank = names?.indexOf(child.name.localName) ?? -1;
    if (!names || rank < 0) {
        properties.children.push(child);
        return;
    }
    const insertionIndex = properties.children.findIndex((candidate) => candidate.kind === 'element'
        && wordNamespaces.has(candidate.name.namespaceUri)
        && names.indexOf(candidate.name.localName) > rank);
    properties.children.splice(insertionIndex < 0 ? properties.children.length : insertionIndex, 0, child);
}

// Copy direct appearance only. Identity, grid structure, conditional style flags,
// revisions, fields and the contents of the reference cell stay with its owner.
function inheritTableCellAppearance(context, target, source) {
    const base = source && directWordChild(source, 'tcPr');
    if (!base) return;
    const properties = ensureWordChild(context, target, 'tcPr', 0);
    for (const key of ['tcBorders', 'shd', 'noWrap', 'tcMar', 'textDirection', 'tcFitText', 'vAlign', 'hideMark']) {
        const property = directWordChild(base, key);
        if (property) {
            removeDirectWordChild(properties, key);
            insertWordPropertyChild(context, properties, cloneOoxmlNode(property));
        }
    }
}

function insertWordTableRow(context, table, rowIndex, referenceIndex) {
    const rows = tableRows(table);
    const index = validatedStructureIndex(rowIndex, rows.length, true, 'rowIndex');
    const grid = ensureWordTableGrid(context, table);
    const widths = childOoxmlElements(grid).filter((element) => isWord(element, 'gridCol'))
        .map((column) => getOoxmlAttribute(column, context.wordNamespace, 'w') ?? '2400');
    const sourceRow = rows[referenceIndex];
    const added = [];
    for (let column = 0; column < widths.length;) {
        const previous = tableCellAtGridColumn(rows[index - 1], column, widths.length);
        const next = tableCellAtGridColumn(rows[index], column, widths.length);
        const continues = previous?.start === column && next?.start === column && previous.end === next.end
            && tableCellVerticalMerge(previous.cell) !== 'none' && tableCellVerticalMerge(next.cell) === 'continue';
        const span = continues ? next.end - next.start + 1 : 1;
        const cell = createTableCell(context, String(widths.slice(column, column + span).reduce((total, width) => total + Number(width), 0)));
        if (continues) {
            setTableCellGridSpan(context, cell, span);
            setTableCellVerticalMerge(context, cell, 'continue');
        }
        const reference = tableCellAtGridColumn(sourceRow, column, widths.length);
        inheritTableCellAppearance(context, cell, reference?.cell);
        added.push(cell);
        column += span;
    }
    const prior = sourceRow && directWordChild(sourceRow, 'trPr');
    if (prior) {
        const inherited = wordElement(context, 'trPr');
        for (const key of ['cantSplit', 'trHeight', 'tblCellSpacing', 'jc']) {
            const property = directWordChild(prior, key);
            if (property) insertWordPropertyChild(context, inherited, cloneOoxmlNode(property));
        }
        // Inserting before a repeated heading extends the leading header band.
        // Inserting just below the last heading creates an ordinary body row.
        const following = rows[index] && directWordChild(rows[index], 'trPr');
        const header = following && directWordChild(following, 'tblHeader');
        if (header) insertWordPropertyChild(context, inherited, cloneOoxmlNode(header));
        if (inherited.children.length) added.unshift(inherited);
    }
    const row = wordElement(context, 'tr', [], added);
    assignNewStructuralIdentity(row);
    docxStage('object-allocated','row');
    insertWordTableMember(table, rows, index, row);
    return row;
}

function assignNewStructuralIdentity(element) {
    setOoxmlAttribute(
        element,
        ooxmlName('eink', 'id', OOXML_NAMESPACE.mokrewWordIdentifiers),
        nextDocumentIdentifierBytes(16).toString('hex'),
    );
}

function deleteWordTableRow(context, table, rowIndex) {
    const controls = new Map();
    const rows = wordTableMembers(table, 'tr', controls);
    // Only cells receiving the old master or losing a merge flag are written.
    // An unrelated control in either neighbouring row remains untouched.
    const checked = new Set();
    const checkNeighbour = (row, cell) => {
        if (!context.partChanges) return;
        if (!checked.has(row)) {
            for (const owner of controls.get(row) ?? []) assertWordContentControlEditable(owner);
            wordTableMembers(row, 'tc', controls);
            checked.add(row);
        }
        for (const owner of controls.get(cell) ?? []) assertWordContentControlEditable(owner);
    };
    if (rows.length <= 1)
        throw new Error('A DOCX table must retain at least one row');
    const index = validatedStructureIndex(rowIndex, rows.length, false, 'rowIndex');
    const grid = ensureWordTableGrid(context, table);
    const columns = childOoxmlElements(grid).filter(element => isWord(element, 'gridCol')).length;
    const transferred = new Set();
    const shape = wordTableRowGrid(rows[index], columns);
    let column = shape.before;
    for (const cell of shape.cells) {
        const start = column;
        column += tableCellGridSpan(cell);
        const merge = tableCellVerticalMerge(cell);
        if (merge === 'none') continue;
        const matching = (offset, state) => {
            const other = tableCellAtGridColumn(rows[index + offset], start, columns);
            return other?.start === start && other.end + 1 === column && tableCellVerticalMerge(other.cell) === state
                ? other.cell : undefined;
        };
        const next = matching(1, 'continue');
        if (merge === 'restart' && next) {
            checkNeighbour(rows[index + 1], next);
            const properties = directWordChild(next, 'tcPr');
            const bottom = directWordChild(directWordChild(properties, 'tcBorders') ?? properties, 'bottom');
            inheritTableCellAppearance(context, next, cell);
            const borders = directWordChild(properties, 'tcBorders');
            if (bottom && borders && bottom !== directWordChild(borders, 'bottom')) {
                removeDirectWordChild(borders, 'bottom');
                insertWordPropertyChild(context, borders, cloneOoxmlNode(bottom));
            }
            setTableCellVerticalMerge(context, next, matching(2, 'continue') ? 'restart' : undefined);
            // A continuation has to contain a paragraph, even when it has no
            // content. Do not turn that placeholder into a visible blank line
            // when promoting it. Preserve formatted runs and any other markup.
            const tail = next.children.filter(node => node !== properties);
            const blank = tail.length === 1 && tail[0].kind === 'element' && isWord(tail[0], 'p') ? tail[0] : undefined;
            if (blank && blank.attributes.every(({ name }) => name.namespaceUri === OOXML_NAMESPACE.word2010 && name.localName === 'paraId')
                && blank.children.length <= 1 && blank.children.every(run => run.kind === 'element' && isWord(run, 'r')
                    && !run.attributes.length && !run.children.length)
                && childOoxmlElements(cell).some(node => isWord(node, 'p'))) {
                next.children.splice(next.children.indexOf(blank), 1);
            }
            next.children.splice(next.children.indexOf(properties) + 1, 0,
                ...cell.children.filter(node => node.kind !== 'element' || !isWord(node, 'tcPr')));
            transferred.add(cell);
        } else if (merge === 'continue' && !next) {
            const previous = matching(-1, 'restart');
            if (previous) {
                checkNeighbour(rows[index - 1], previous);
                setTableCellVerticalMerge(context, previous, undefined);
            }
        }
    }
    collectWordTableRemoval(context, rows[index], transferred);
    removeNode(table, rows[index]);
}

function insertWordTableColumn(context, table, columnIndex, referenceIndex) {
    const grid = ensureWordTableGrid(context, table);
    const columns = childOoxmlElements(grid).filter((element) => isWord(element, 'gridCol'));
    const index = validatedStructureIndex(columnIndex, columns.length, true, 'columnIndex');
    const reference = columns[referenceIndex ?? Math.min(index, columns.length - 1)];
    const width = reference
        ? getOoxmlAttribute(reference, context.wordNamespace, 'w') ?? '2400'
        : '2400';
    const gridInsertion = index < columns.length
        ? grid.children.indexOf(columns[index])
        : grid.children.length;
    grid.children.splice(gridInsertion, 0, wordElement(context, 'gridCol', [wordAttribute(context, 'w', width)]));
    const insertedCells = [];
    for (const row of tableRows(table)) {
        const source = referenceIndex === undefined ? undefined : tableCellAtGridColumn(row, referenceIndex, columns.length);
        const cell = insertWordTableCellAtGridColumn(context, row, index, width, columns.length);
        if (cell) {
            inheritTableCellAppearance(context, cell, source?.cell);
            insertedCells.push(cell);
        }
    }
    offsetWordTableWidth(context, table, Number(width));
    return insertedCells;
}

function deleteWordTableColumn(context, table, columnIndex) {
    const grid = ensureWordTableGrid(context, table);
    const columns = childOoxmlElements(grid).filter((element) => isWord(element, 'gridCol'));
    if (columns.length <= 1)
        throw new Error('A DOCX table must retain at least one column');
    const index = validatedStructureIndex(columnIndex, columns.length, false, 'columnIndex');
    const width = getOoxmlAttribute(columns[index], context.wordNamespace, 'w') ?? '2400';
    grid.children.splice(grid.children.indexOf(columns[index]), 1);
    for (const row of tableRows(table)) {
        deleteWordTableCellAtGridColumn(context, row, index, width, columns.length);
    }
    offsetWordTableWidth(context, table, -Number(width));
}

function offsetWordTableWidth(context, table, delta) {
    const properties = directWordChild(table, 'tblPr');
    const width = properties && directWordChild(properties, 'tblW');
    const points = wordMeasure(getOoxmlAttribute(width, context.wordNamespace, 'w'), 20, { signed: false });
    if (points !== undefined && Number.isFinite(delta) && getOoxmlAttribute(width, context.wordNamespace, 'type') === 'dxa') {
        setOoxmlAttribute(width, wordName(context, 'w'), wordTableWidthLexical(context.wordNamespace, 'dxa',
            Math.max(0, Math.round(points * 20 + delta))));
    }
}

function nextWordStructuralRevision(context, metadata) {
    const usedIds = usedWordRevisionIds(context);
    const id = nextNumericId(usedIds, 0);
    const resolved = validatedRevisionMetadata(metadata);
    return { id, ...resolved };
}

function markWordTableRowRevision(context, row, kind, metadata) {
    const properties = ensureWordChild(context, row, 'trPr', 0);
    if (childOoxmlElements(properties).some((element) => isWord(element, 'ins') || isWord(element, 'del'))) {
        throw new Error('DOCX table row already contains an unresolved structure revision');
    }
    const revision = nextWordStructuralRevision(context, metadata);
    insertWordPropertyChild(context, properties, wordElement(context, kind, [
        wordAttribute(context, 'id', revision.id),
        wordAttribute(context, 'author', revision.author),
        wordAttribute(context, 'date', revision.date),
    ]));
}

function markWordTableCellRevision(context, cells, kind, metadata) {
    if (cells.length === 0)
        throw new Error('DOCX table column revision has no cells');
    const revision = nextWordStructuralRevision(context, metadata);
    for (const cell of cells) {
        const properties = ensureWordChild(context, cell, 'tcPr', 0);
        if (childOoxmlElements(properties).some((element) => isWord(element, 'cellIns') || isWord(element, 'cellDel'))) {
            throw new Error('DOCX table cell already contains an unresolved structure revision');
        }
        insertWordPropertyChild(context, properties, wordElement(context, kind, [
            wordAttribute(context, 'id', revision.id),
            wordAttribute(context, 'author', revision.author),
            wordAttribute(context, 'date', revision.date),
        ]));
    }
}

function markWordTableColumnDeletion(context, table, columnIndex, metadata) {
    const grid = ensureWordTableGrid(context, table);
    const columns = childOoxmlElements(grid).filter((element) => isWord(element, 'gridCol'));
    if (columns.length <= 1)
        throw new Error('A DOCX table must retain at least one column');
    validatedStructureIndex(columnIndex, columns.length, false, 'columnIndex');
    const cells = tableRows(table).map((row) => {
        const shape = wordTableRowGrid(row, columns.length);
        let cursor = shape.before;
        for (const cell of shape.cells) {
            const span = tableCellGridSpan(cell);
            if (cursor === columnIndex && span === 1)
                return cell;
            if (columnIndex >= cursor && columnIndex < cursor + span) {
                throw new Error('Tracked DOCX column deletion cannot split a horizontally merged cell');
            }
            cursor += span;
        }
        throw new Error(`DOCX table row has no cell at grid column ${columnIndex}`);
    });
    markWordTableCellRevision(context, cells, 'cellDel', metadata);
}

// Keep the authored outer edges (including nil, theme colour and Strict
// start/end spelling). Interior seams inherit the table's inside borders.
function tableCellEdge(cell, side) {
    const properties = cell && directWordChild(cell, 'tcPr');
    const borders = properties && directWordChild(properties, 'tcBorders');
    if (!borders) return;
    const alias = side === 'left' ? 'start' : side === 'right' ? 'end' : side;
    return directWordChild(borders, side) ?? directWordChild(borders, alias);
}

function replaceTableCellEdge(context, cell, side, value) {
    const existing = tableCellEdge(cell, side);
    if (existing === value) return;
    const properties = ensureWordChild(context, cell, 'tcPr', 0);
    let borders = directWordChild(properties, 'tcBorders');
    if (!borders) {
        borders = wordElement(context, 'tcBorders');
        insertWordPropertyChild(context, properties, borders);
    }
    removeDirectWordChild(borders, side);
    if (side === 'left' || side === 'right') removeDirectWordChild(borders, side === 'left' ? 'start' : 'end');
    if (value) insertWordPropertyChild(context, borders, cloneOoxmlNode(value));
    if (!childOoxmlElements(borders).length) removeDirectWordChild(properties, 'tcBorders');
}

function distributeCellEdges(context, cells) {
    for (const [i, cell] of cells.entries()) {
        if (i > 0) replaceTableCellEdge(context, cell, 'left');
        if (i < cells.length - 1) replaceTableCellEdge(context, cell, 'right');
    }
}

function mergeWordTableCells(context, table, startRowIndex, endRowIndex, startColumnIndex, endColumnIndex) {
    const rows = tableRows(table);
    const firstRow = validatedStructureIndex(startRowIndex, rows.length, false, 'startRowIndex');
    const lastRow = validatedStructureIndex(endRowIndex, rows.length, false, 'endRowIndex');
    const grid = ensureWordTableGrid(context, table);
    const columnCount = childOoxmlElements(grid).filter((element) => isWord(element, 'gridCol')).length;
    const firstColumn = validatedStructureIndex(startColumnIndex, columnCount, false, 'startColumnIndex');
    const lastColumn = validatedStructureIndex(endColumnIndex, columnCount, false, 'endColumnIndex');
    if (lastRow < firstRow || lastColumn < firstColumn || (lastRow === firstRow && lastColumn === firstColumn)) {
        throw new TypeError('DOCX table merge range must contain at least two cells');
    }
    const ranges = rows.slice(firstRow, lastRow + 1).map((row) => ({
        row,
        cells: tableCellsForExactGridRange(row, firstColumn, lastColumn, columnCount),
    }));
    if (ranges[0].cells.some(cell => tableCellVerticalMerge(cell) === 'continue')) {
        throw new Error('Expand the selection to include the entire vertically merged DOCX cell');
    }
    const next = rows[lastRow + 1];
    if (next && wordTableRowGrid(next, columnCount).cells.some(cell => tableCellVerticalMerge(cell) === 'continue')) {
        for (let column = firstColumn; column <= lastColumn; column += 1) {
            const previousCell = tableCellAtGridColumn(rows[lastRow], column, columnCount);
            const nextCell = tableCellAtGridColumn(next, column, columnCount);
            if (previousCell && nextCell?.start === previousCell.start && nextCell.end === previousCell.end
                && tableCellVerticalMerge(previousCell.cell) !== 'none' && tableCellVerticalMerge(nextCell.cell) === 'continue') {
                throw new Error('Expand the selection to include the entire vertically merged DOCX cell');
            }
        }
    }
    const primary = ranges[0].cells[0];
    const collectedContent = ranges.flatMap(({ cells }) => cells).flatMap((cell) => cell.children.filter((node) => !(node.kind === 'element' && isWord(node, 'tcPr'))));
    const span = lastColumn - firstColumn + 1;
    const widths = childOoxmlElements(grid).filter(element => isWord(element, 'gridCol'));
    const width = widths.slice(firstColumn, lastColumn + 1).reduce((sum, column) => sum + Number(getOoxmlAttribute(column, context.wordNamespace, 'w') ?? '2400'), 0);
    for (let rowOffset = 0; rowOffset < ranges.length; rowOffset += 1) {
        const { row, cells } = ranges[rowOffset];
        const target = cells[0];
        if (cells.length > 1) {
            replaceTableCellEdge(context, target, 'right', tableCellEdge(cells.at(-1), 'right'));
            // A single edge cannot hold several segment styles. Keep the
            // first explicit declaration in document order on each side.
            for (const side of ['top', 'bottom']) {
                const source = cells.find(cell => tableCellEdge(cell, side));
                if (source) replaceTableCellEdge(context, target, side, tableCellEdge(source, side));
            }
        }
        setTableCellGridSpan(context, target, span);
        setCellGridWidth(context, target, width);
        setTableCellVerticalMerge(context, target, ranges.length > 1 ? (rowOffset === 0 ? 'restart' : 'continue') : undefined);
        for (const cell of cells.slice(1))
            removeNode(row, cell);
        if (rowOffset > 0) {
            target.children = [
                ...target.children.filter((node) => node.kind === 'element' && isWord(node, 'tcPr')),
                createParagraph(context, [{ text: '' }]),
            ];
        }
    }
    primary.children = [
        ...primary.children.filter((node) => node.kind === 'element' && isWord(node, 'tcPr')),
        ...collectedContent,
    ];
}

function splitWordTableCell(context, table, rowIndex, columnIndex, requested = {}) {
    const rows = tableRows(table);
    const grid = ensureWordTableGrid(context, table);
    const columns = childOoxmlElements(grid).filter((element) => isWord(element, 'gridCol'));
    const startRow = validatedStructureIndex(rowIndex, rows.length, false, 'rowIndex');
    const logicalColumn = validatedStructureIndex(columnIndex, columns.length, false, 'columnIndex');
    const first = tableCellAtGridColumn(rows[startRow], logicalColumn, columns.length);
    if (!first || first.start !== logicalColumn)
        throw new Error('DOCX split column must address the start of a table cell');
    const span = tableCellGridSpan(first.cell);
    const verticalState = tableCellVerticalMerge(first.cell);
    const ratio=requested.columnRatio;
    if(ratio!==undefined&&(!Number.isFinite(ratio)||ratio<=0||ratio>=1||span!==1||verticalState!=='none'||
        (requested.columns??2)!==2||(requested.rows??1)!==1))
        throw new RangeError('Draw a single divider inside an unmerged cell');
    if (span === 1 && verticalState === 'none') {
        const rowCount = requested.rows ?? 1;
        const columnCount = requested.columns ?? 2;
        if (![rowCount, columnCount].every(count => Number.isSafeInteger(count) && count >= 1 && count <= 16)
            || rowCount * columnCount < 2) throw new TypeError('DOCX split dimensions require 1 to 16 rows and columns, with at least two cells');
        splitUnmergedWordTableCell(context, table, rows, grid, columns, startRow, first, rowCount, columnCount, ratio);
        return;
    }
    if (verticalState === 'continue') throw new Error('Select the start of the vertically merged DOCX cell');
    const targets = [first];
    if (verticalState === 'restart') {
        for (let cursor = startRow + 1; cursor < rows.length; cursor += 1) {
            const candidate = tableCellAtGridColumn(rows[cursor], logicalColumn, columns.length);
            if (!candidate || candidate.start !== logicalColumn || candidate.end !== first.end || tableCellVerticalMerge(candidate.cell) !== 'continue')
                break;
            targets.push(candidate);
        }
    }
    const rowCount = requested.rows ?? targets.length;
    const columnCount = requested.columns ?? span;
    if (!Number.isSafeInteger(rowCount) || !Number.isSafeInteger(columnCount) ||
        rowCount < 1 || columnCount < 1 || rowCount * columnCount < 2 ||
        rowCount > Math.max(16, targets.length) || columnCount > Math.max(16, span)) {
        throw new RangeError('请输入有效的拆分行列数，且至少形成两个单元格。');
    }
    // Extend the last physical row, continuing adjacent cells across all new rows.
    if (rowCount > targets.length) {
        const last = startRow + targets.length - 1;
        splitUnmergedWordTableCell(context, table, rows, grid, columns, last, targets.at(-1), 1 + rowCount - targets.length, 1);
        const updated = tableRows(table);
        while (targets.length < rowCount) {
            const next = tableCellAtGridColumn(updated[startRow + targets.length], logicalColumn, columns.length);
            targets.push(next);
        }
    }
    const rowStarts = new Map(Array.from({length:rowCount}, (_, group) => {
        const from = Math.floor(group * targets.length / rowCount);
        return [from, Math.floor((group+1) * targets.length / rowCount) - from];
    }));
    const edges = [0];
    for (const col of columns.slice(logicalColumn, logicalColumn+span)) {
        const w = Number(getOoxmlAttribute(col, context.wordNamespace, 'w'));
        edges.push(edges.at(-1) + (Number.isSafeInteger(w) && w > 0 ? w : 2400));
    }
    const total = edges.at(-1);
    if (total < columnCount) throw new RangeError('拆分后的列宽过小。');
    const boundaries = Array.from({length:columnCount+1}, (_, i) => span % columnCount === 0
        ? edges[i*span/columnCount] : Math.round(i * total / columnCount));
    // Refine only the tracks cut by a new boundary. Cells on unaffected rows span
    // the refined tracks and retain their original physical width.
    const refined = [...new Set([...edges, ...boundaries])].sort((a,b) => a-b);
    if (refined.length !== edges.length) {
        const updated = tableRows(table);
        const shift = pos => pos <= logicalColumn ? 0 : pos >= logicalColumn+span
            ? refined.length-edges.length : refined.indexOf(edges[pos-logicalColumn]) - (pos-logicalColumn);
        for (const row of updated) {
            const shape = wordTableRowGrid(row, columns.length);
            let cursor = shape.before;
            if (shift(cursor)) changeWordRowGap(context, row, 'Before', cursor + shift(cursor), 0);
            for (const cell of shape.cells) {
                const next = cursor + tableCellGridSpan(cell);
                if (shift(next) !== shift(cursor)) setTableCellGridSpan(context, cell, next-cursor+shift(next)-shift(cursor));
                cursor = next;
            }
            const extra = shift(columns.length)-shift(cursor);
            if (shape.after && extra) changeWordRowGap(context, row, 'After', shape.after + extra, 0);
        }
        for (let i = 0; i < span; i++) {
            const col = columns[logicalColumn+i];
            const start = refined.indexOf(edges[i]), end = refined.indexOf(edges[i+1]);
            if (end === start+1) continue;
            setOoxmlAttribute(col, wordName(context,'w'), String(refined[start+1]-refined[start]));
            const newCols = refined.slice(start+1,end).map((w,k) => wordElement(context,'gridCol',[
                wordAttribute(context,'w',String(refined[start+2+k]-w))]));
            grid.children.splice(grid.children.indexOf(col)+1,0,...newCols);
        }
    }
    const widths = boundaries.slice(1).map((v,i) => v-boundaries[i]);
    const sizes = boundaries.slice(1).map((v,i) => refined.indexOf(v)-refined.indexOf(boundaries[i]));
    for (const [index, target] of targets.entries()) {
        const groupSize = rowStarts.get(index);
        const merge = groupSize === 1 ? undefined : groupSize ? 'restart' : 'continue';
        setTableCellGridSpan(context, target.cell, sizes[0]);
        setTableCellVerticalMerge(context, target.cell, merge);
        setCellGridWidth(context, target.cell, widths[0]);
        const owner = findParent(target.row, target.cell);
        let insertionPoint = owner.children.indexOf(target.cell) + 1;
        const fragments = [target.cell];
        for (let offset = 1; offset < columnCount; offset += 1) {
            const cell = createTableCell(context, String(widths[offset]));
            inheritTableCellAppearance(context, cell, target.cell);
            if (sizes[offset] > 1) setTableCellGridSpan(context, cell, sizes[offset]);
            if (merge) setTableCellVerticalMerge(context, cell, merge);
            owner.children.splice(insertionPoint++, 0, cell);
            fragments.push(cell);
        }
        distributeCellEdges(context, fragments);
    }
}

function splitUnmergedWordTableCell(context, table, rows, grid, columns, rowIndex, target, rowCount, columnCount, ratio) {
    const row = rows[rowIndex];
    const gridColumn = columns[target.start];
    const originalWidth = Number(getOoxmlAttribute(gridColumn, context.wordNamespace, 'w'));
    const width = Number.isInteger(originalWidth) && originalWidth >= columnCount ? originalWidth : 2400;
    const base = Math.floor(width / columnCount);
    const widths = Array.from({ length: columnCount }, (_, offset) => base + Number(offset < width % columnCount));
    if(ratio!==undefined){
        widths[0]=Math.max(1,Math.min(width-1,Math.round(width*ratio)));
        widths[1]=width-widths[0];
    }
    if (columnCount > 1) {
        const additions = widths.slice(1).map(value => wordElement(context, 'gridCol', [wordAttribute(context, 'w', String(value))]));
        const point = grid.children.indexOf(gridColumn);
        grid.children.splice(point + 1, 0, ...additions);
        setOoxmlAttribute(gridColumn, wordName(context, 'w'), String(widths[0]));
        for (const other of rows) {
            if (other === row) continue;
            const neighbor = tableCellAtGridColumn(other, target.start, columns.length);
            if (neighbor) {
                setTableCellGridSpan(context, neighbor.cell, tableCellGridSpan(neighbor.cell) + columnCount - 1);
                continue;
            }
            const shape = wordTableRowGrid(other, columns.length);
            if (target.start < shape.before) changeWordRowGap(context, other, 'Before', shape.before + columnCount - 1, 0);
            else if (shape.after) changeWordRowGap(context, other, 'After', shape.after + columnCount - 1, 0);
        }
        setCellGridWidth(context, target.cell, widths[0]);
    }
    const added = widths.slice(1).map(width => {
        const cell = createTableCell(context, String(width));
        inheritTableCellAppearance(context, cell, target.cell);
        return cell;
    });
    const cellOwner = findParent(row, target.cell);
    cellOwner.children.splice(cellOwner.children.indexOf(target.cell) + 1, 0, ...added);
    distributeCellEdges(context, [target.cell, ...added]);
    if (rowCount === 1) return;
    const selected = new Set([target.cell, ...added]);
    const gridColumns = childOoxmlElements(grid).filter(column => isWord(column, 'gridCol'));
    const shape = wordTableRowGrid(row, gridColumns.length);
    let cursor = shape.before;
    const cellSpecs = shape.cells.map(cell => {
        const span = tableCellGridSpan(cell);
        const width = gridColumns.slice(cursor, cursor + span)
            .reduce((sum, column) => sum + Number(getOoxmlAttribute(column, context.wordNamespace, 'w') ?? '2400'), 0);
        cursor += span;
        const continues = !selected.has(cell);
        if (continues && tableCellVerticalMerge(cell) === 'none') setTableCellVerticalMerge(context, cell, 'restart');
        return { span, width, continues, source: cell };
    });
    const properties = directWordChild(row, 'trPr');
    const rowFlags = properties && cloneOoxmlNode(properties);
    if (rowFlags) for (const name of ['ins', 'del', 'trPrChange', 'trHeight']) removeDirectWordChild(rowFlags, name);
    const rowOwner = findParent(table, row);
    const insertAt = rowOwner.children.indexOf(row) + 1;
    for (let count = 1; count < rowCount; count += 1) {
        const cells = cellSpecs.map(({ span, width, continues, source }) => {
            const cell = createTableCell(context, String(width));
            inheritTableCellAppearance(context, cell, source);
            replaceTableCellEdge(context, cell, 'top');
            if (count < rowCount - 1) replaceTableCellEdge(context, cell, 'bottom');
            if (span > 1) setTableCellGridSpan(context, cell, span);
            if (continues) setTableCellVerticalMerge(context, cell, 'continue');
            return cell;
        });
        const addedRow = wordElement(context, 'tr', [], [...(rowFlags ? [cloneOoxmlNode(rowFlags)] : []), ...cells]);
        assignNewStructuralIdentity(addedRow);
        rowOwner.children.splice(insertAt + count - 1, 0, addedRow);
    }
    for (const cell of shape.cells) replaceTableCellEdge(context, cell, 'bottom');
}

function setCellGridWidth(context, cell, twips) {
    const properties = ensureWordChild(context, cell, 'tcPr', 0);
    const previous = directWordChild(properties, 'tcW');
    if (previous) removeNode(properties, previous);
    insertWordPropertyChild(context, properties, wordElement(context, 'tcW', [
        wordAttribute(context, 'w', wordTableWidthLexical(context.wordNamespace, 'dxa', twips)), wordAttribute(context, 'type', 'dxa'),
    ]));
}
export { importWordMathAstNode, importedMathQualifiedName, existingNamespacePrefix, stableNamespacePrefix, validXmlLocalName, validatedWordHyperlink, createRun, validateWordLastRenderedPageBreakEdit, validateWordDynamicBlockEdit, wordDynamicBlockElementName, validateWordHyphenEdit, validateWordPositionalTabEdit, validateWordRubyEdit, createWordRuby, validateWordBreakEdit, createTable, setWordTableProperties, setWordTableRowProperties, setWordTableCellProperties, patchTrackedWordProperties, patchWordTableProperties, patchWordTableRowProperties, patchWordTableCellProperties, patchWordPropertyValue, patchWordPropertyToggle, patchWordTableWidth, patchWordPointMeasure, patchWordShading, patchWordBorders, patchWordCellMargins, validatedPointValue, validatedShortToken, validatedOoxmlColor, validateWordTableTextDirection, insertWordPropertyChild, insertWordTableRow, deleteWordTableRow, insertWordTableColumn, deleteWordTableColumn, nextWordStructuralRevision, markWordTableRowRevision, markWordTableCellRevision, markWordTableColumnDeletion, mergeWordTableCells, splitWordTableCell };
