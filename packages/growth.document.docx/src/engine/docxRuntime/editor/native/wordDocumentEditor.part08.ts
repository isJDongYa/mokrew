// @ts-nocheck
import { removeInkRecognition } from '../../wordInkRecognition.js';
import { activeWordElements } from './wordDocumentEditor.part04.js';
import { checkDrawingLocks } from './wordShapeGrouping.js';
import { localDiagramParts } from './wordLocalDiagram.js';
import { wordDrawingFrame } from './wordDrawingFrame.js';
import { wordNodes } from './wordNodes.js';
// Ported from Echo Ink Studio echoink.growth.document.docx/src/docxRuntime/engine/wordDocumentEditor.part08.mjs
import { nextDocumentGuid, nextDocumentIdentifierBytes } from './wordIdentifiers.js';
import { appendWordProcessNode } from './wordProcessDiagram.js';
import { diagramSources, diagramReference, editDiagramDefinition } from '../../wordDiagramOptions.js';
import { changeWordDiagramHierarchy, insertDiagramHierarchyNode, deleteDiagramHierarchyNode } from './wordDiagramHierarchy.js';
import * as path from 'node:path';
import { resolveOfficeDocumentPart } from '@mokrew/document/opc/projection/xml';
import { OOXML_NAMESPACE, childOoxmlElements, findOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/index';
import { createOoxmlPartLookup, officePackageFromArchive, readArchiveText, writeArchiveText, } from '@mokrew/document/opc/opc/package';
import { resolveOoxmlInternalRelationshipTarget } from '@mokrew/document/opc/ooxml/packageModel';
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
import { safePartExtension, sanitizePartFileName, CHART_PLOT_LOCAL_NAMES, requireWordDrawing, patchChartSeriesName, patchChartSeriesValues, replaceChartCachePoints, resizeChartFormula, validateDrawingText, directDrawingChild, ensureDrawingChild, chartElement, setElementText, textNode, textContentInEngine, chartLegendPositionValue, patchDrawingPlacementAttributes, patchDrawingExtent, reorderDrawingPlacementChildren, drawingWrapElement, drawingWrapFromPlacement, drawingOffsetFromPlacement, addImageRelationship, ensurePartRelationship, relationshipTargetById, partRelationshipById, removePartRelationship, nextWordStoryPartPath, ensureWordDocumentSetting, removeWordDocumentSetting, ensureContentTypeOverride, removeContentTypeOverride, ensureImageContentType, patchValChild, patchToggleChild, patchNumericProperty, ensureWordChild, directWordChild, removeDirectWordChild, wordElement, wordValElement, wordAttribute, wordName, attribute, unqualifiedAttribute, wordRelationshipNamespace, ensureIgnorableNamespace, ensureNamespace, isWord, insertAfter, removeNode, findParent, findAncestor, visit, descendantElementsByLocalName, decodeImage, sanitizeImageName, uniquePartPath, relationshipPartPath, assertGridSize, randomWordId, deterministicWordIdentifier, pointUpdate, pointsToTwips, pointsToEmu, pointsToSignedEmu, numberValue, normalizeColor, positiveDimension, escapeXml } from './wordDocumentEditor.part09.js';

function patchChartExSeriesName(series, name, prefix, namespaceUri) {
    validateDrawingText(name, 'chart series name');
    let text = directDrawingChild(series, 'tx');
    if (!text) {
        text = chartElement(prefix, namespaceUri, 'tx');
        series.children.unshift(text);
    }
    const value = descendantElementsByLocalName(text, 't')[0]
        ?? descendantElementsByLocalName(text, 'v')[0];
    if (value) {
        setElementText(value, name);
        return;
    }
    text.children = [chartElement(prefix, namespaceUri, 'txData', [], [
            chartElement(prefix, namespaceUri, 'v', [], [textNode(name)]),
        ])];
}

function ensureChartExSeriesData(chartData, series, prefix, namespaceUri) {
    let dataIdElement = directDrawingChild(series, 'dataId');
    let dataId = getOoxmlAttribute(dataIdElement, undefined, 'val');
    const dataParts = childOoxmlElements(chartData).filter(({ name }) => name.localName === 'data');
    let data = dataParts.find((candidate) => getOoxmlAttribute(candidate, undefined, 'id') === dataId);
    if (data)
        return data;
    const usedIds = dataParts.map((candidate) => Number(getOoxmlAttribute(candidate, undefined, 'id')))
        .filter(Number.isSafeInteger);
    dataId = String(Math.max(-1, ...usedIds) + 1);
    data = chartElement(prefix, namespaceUri, 'data', [unqualifiedAttribute('id', dataId)]);
    insertBeforeDrawingChildren(chartData, data, new Set(['extLst']));
    if (!dataIdElement) {
        dataIdElement = chartElement(prefix, namespaceUri, 'dataId');
        insertBeforeDrawingChildren(series, dataIdElement, new Set(['layoutPr', 'axisId', 'extLst']));
    }
    setOoxmlAttribute(dataIdElement, ooxmlName('', 'val', ''), dataId);
    return data;
}

function patchChartExDimension(data, localName, dimensionType, values, numeric, prefix, namespaceUri) {
    if (values.length < 1 || values.length > 1_000_000) {
        throw new TypeError(`ChartEx ${dimensionType} must contain between 1 and 1,000,000 values`);
    }
    if (numeric && values.some((value) => typeof value !== 'number' || !Number.isFinite(value))) {
        throw new TypeError(`ChartEx ${dimensionType} contains a non-finite number`);
    }
    if (!numeric && values.some((value) => typeof value !== 'string' || value.length > 32_767)) {
        throw new TypeError(`ChartEx ${dimensionType} contains an invalid label`);
    }
    let dimension = childOoxmlElements(data).find((candidate) => (candidate.name.localName === localName
        && getOoxmlAttribute(candidate, undefined, 'type') === dimensionType));
    if (!dimension) {
        dimension = chartElement(prefix, namespaceUri, localName, [unqualifiedAttribute('type', dimensionType)]);
        insertBeforeDrawingChildren(data, dimension, new Set(['extLst']));
    }
    const formula = directDrawingChild(dimension, 'f');
    if (formula)
        setElementText(formula, resizeChartFormula(textContentInEngine(formula), values.length));
    let level = childOoxmlElements(dimension).find(({ name }) => name.localName === 'lvl');
    if (!level) {
        level = chartElement(prefix, namespaceUri, 'lvl');
        insertBeforeDrawingChildren(dimension, level, new Set(['extLst']));
    }
    replaceChartExLevelPoints(level, values, prefix, namespaceUri);
    if (!numeric) {
        for (const otherLevel of childOoxmlElements(dimension)
            .filter(({ name }) => name.localName === 'lvl')
            .filter((candidate) => candidate !== level)) {
            const existing = childOoxmlElements(otherLevel).filter(({ name }) => name.localName === 'pt')
                .map((point) => textContentInEngine(point));
            const resized = Array.from({ length: values.length }, (_, index) => existing[index] ?? existing.at(-1) ?? '');
            replaceChartExLevelPoints(otherLevel, resized, prefix, namespaceUri);
        }
    }
}

function replaceChartExLevelPoints(level, values, prefix, namespaceUri) {
    level.children = level.children.filter((node) => node.kind !== 'element' || node.name.localName !== 'pt');
    setOoxmlAttribute(level, ooxmlName('', 'ptCount', ''), String(values.length));
    const insertionIndex = level.children.findIndex((node) => node.kind === 'element' && node.name.localName === 'extLst');
    level.children.splice(insertionIndex < 0 ? level.children.length : insertionIndex, 0, ...values.map((value, index) => chartElement(prefix, namespaceUri, 'pt', [
        unqualifiedAttribute('idx', String(index)),
    ], [textNode(String(value))])));
}

function insertBeforeDrawingChildren(parent, child, beforeNames) {
    const index = parent.children.findIndex((node) => node.kind === 'element' && beforeNames.has(node.name.localName));
    parent.children.splice(index < 0 ? parent.children.length : index, 0, child);
}

function resolveWordDiagramPart(entries, partChanges, source, id, kind) {
    if (!id) return undefined;
    const relation = partRelationshipById(entries, source, id, false, partChanges);
    if (!relation?.type.endsWith('/' + kind)) return undefined;
    const target = resolveOoxmlInternalRelationshipTarget(source, relation.target);
    return createOoxmlPartLookup(partChanges)(target);
}

export function writeLocalWordDiagram(entries,partPath,context,command){
    const changes=context.partChanges;
    const strict=context.wordNamespace===OOXML_NAMESPACE.strictWordprocessingml;
    const a=strict?OOXML_NAMESPACE.strictDrawingml:OOXML_NAMESPACE.drawingml;
    const wp=strict?OOXML_NAMESPACE.strictWordprocessingDrawing:OOXML_NAMESPACE.wordprocessingDrawing;
    const r=strict?OOXML_NAMESPACE.strictRelationshipAttributes:OOXML_NAMESPACE.relationshipAttributes;
    const dgm=a.replace(/\/main$/u,'/diagram');
    const {node,declarations}=wordNodes({a,wp,r,dgm});
    if(command.kind==='word.editLocalDiagram'){
        const existing=openWordDiagram(entries,partPath,context,command.drawingId);
        const cache=openWordDiagramCache(entries,changes,partPath,existing.dataPartPath,existing.root);
        const local=part=>/(?:^|\/)diagrams\/mokrew-/u.test(part);
        if(!cache||!local(existing.dataPartPath)||!local(cache.drawingPart))
            throw new Error('不能替换外部图示的布局');
        const id=getOoxmlAttribute(descendantElementsByLocalName(existing.root,'dataModelExt')[0],undefined,'relId');
        const parts=localDiagramParts(command.layout,command.items,id,a,existing.size.width,existing.size.height);
        changes.write(existing.dataPartPath,{kind:'document',children:[parts.data]});
        changes.write(cache.drawingPart,{kind:'document',children:[parts.drawing]});
        return;
    }
    const cx=pointsToEmu(384),cy=pointsToEmu(command.layout==='mind'?204:94);
    const ids={},paths={};
    for(const [key,slot,name] of [['data','dm','Data'],['layout','lo','Layout'],['quickStyle','qs','QuickStyle'],['colors','cs','Colors'],['drawing','drawing','Drawing']]){
        const directory=path.posix.join(path.posix.dirname(partPath),'diagrams');
        const target=uniquePartPath(changes,directory,'mokrew-'+key+'1.xml');
        paths[key]=target;
        const rel=(key==='drawing'?'http://schemas.microsoft.com/office/2007/relationships':r)+'/diagram'+name;
        const mime=key==='drawing'?'application/vnd.ms-office.drawingml.diagramDrawing+xml':
            'application/vnd.openxmlformats-officedocument.drawingml.diagram'+(key==='quickStyle'?'Style':name)+'+xml';
        ensureContentTypeOverride(entries,'/'+target,mime,changes);
        ids[slot]=ensurePartRelationship(entries,partPath,rel,path.posix.relative(path.posix.dirname(partPath),target),undefined,changes);
    }
    const parts=localDiagramParts(command.layout,command.items,ids.drawing,a,cx,cy);
    for(const [key,part] of Object.entries(parts))changes.write(paths[key],{kind:'document',children:[part]});
    const occupied=new Set(descendantElementsByLocalName(context.root,'docPr').map(n=>getOoxmlAttribute(n,undefined,'id')));
    const id=nextNumericId(occupied,1);
    const frame=wordDrawingFrame(node,{},cx,cy,[node('wp:docPr',{id,name:'Mokrew '+command.layout}),
        node('a:graphic',{},[node('a:graphicData',{uri:dgm},[node('dgm:relIds',{'r:dm':ids.dm,'r:lo':ids.lo,'r:qs':ids.qs,'r:cs':ids.cs})])])]);
    const drawing=wordElement(context,'drawing',node('wp:inline',declarations).attributes,[frame]);
    const paragraph=createParagraph(context,[]);
    paragraph.children.push(wordElement(context,'r',[],[drawing]));
    insertBodyBlock(context,command.afterParagraphId,paragraph);
}

function openWordDiagram(entries, documentPartPath, context, drawingId, readOnly = false) {
    const { partChanges } = context;
    const drawing = requireWordDrawing(context, drawingId, 'relIds');
    const reference = descendantElementsByLocalName(drawing, 'relIds')[0];
    const dataId = getOoxmlAttribute(reference, undefined, 'dm');
    const dataPartPath = resolveWordDiagramPart(entries, partChanges, documentPartPath, dataId, 'diagramData');
    if (!dataPartPath) throw new Error(`DOCX diagram data part does not exist: ${drawingId}`);
    const document = readOnly ? partChanges.inspect(dataPartPath) : partChanges.read(dataPartPath);
    const root = document.children.find(node => node.kind === 'element');
    if (!root || root.name.localName !== 'dataModel') throw new Error(`DOCX diagram data XML is invalid: ${dataPartPath}`);
    const extent = directDrawingChild(drawing, 'extent');
    const size = { width: Number(getOoxmlAttribute(extent, '', 'cx')), height: Number(getOoxmlAttribute(extent, '', 'cy')) };
    return { document, root, dataPartPath, size };
}

function updateWordDiagram(entries, documentPartPath, context, command) {
    if (command.definition !== undefined) {
        const source=diagramSources.find(item=>item.part===command.definition?.part);
        if (!source || Object.keys(command).some(k=>!['kind','drawingId','definition'].includes(k))) {
            throw new Error('Edit one DOCX diagram definition at a time');
        }
        const drawing=requireWordDrawing(context,command.drawingId,'relIds');
        const reference=descendantElementsByLocalName(drawing,'relIds')[0];
        const changes=context.partChanges;
        const info=diagramReference(drawing,reference,id=>
            partRelationshipById(entries,documentPartPath,id,false,changes)?.type);
        if (info.issue) throw new Error('Invalid DOCX diagram relationship: '+info.issue);
        const rel=getOoxmlAttribute(reference,info.rel,source.slot);
        const path=resolveWordDiagramPart(entries,changes,documentPartPath,rel,source.relation);
        if (!path) throw new Error('Missing diagram part');
        const doc=changes.read(path);
        editDiagramDefinition(doc.children.find(node=>node.kind==='element'),source,reference.name.namespaceUri,
            command.definition.options);
        changes.write(path,doc);
        return;
    }
    if (!Array.isArray(command.nodes) || command.nodes.length < 1 || command.nodes.length > 10_000) {
        throw new TypeError('DOCX diagram edit must contain between 1 and 10,000 nodes');
    }
    const { document, root, dataPartPath } = openWordDiagram(entries, documentPartPath, context, command.drawingId);
    editWordDiagramLabels(root, command.nodes);
    context.partChanges.write(dataPartPath, document);
    writeWordDiagramCache(entries, context.partChanges, documentPartPath, dataPartPath, root);
}

function editWordDiagramLabels(root, edits) {
    const points = new Map();
    const list = directDrawingChild(root, 'ptLst');
    for (const point of childOoxmlElements(list, root.name.namespaceUri, 'pt')) {
        const id = getOoxmlAttribute(point, undefined, 'modelId');
        if (!id) continue;
        if (points.has(id)) throw new Error('DOCX diagram model id is not unique');
        points.set(id, point);
    }
    const editedIds = new Set();
    for (const edit of edits) {
        if (!edit.id || edit.id.length > 512 || editedIds.has(edit.id)) {
            throw new TypeError(`DOCX diagram node id is invalid or duplicated: ${edit.id}`);
        }
        editedIds.add(edit.id);
        validateDrawingText(edit.text, 'diagram node');
        const point = points.get(edit.id);
        if (!point)
            throw new Error(`DOCX diagram node does not exist: ${edit.id}`);
        // An edit replaces the whole label. Preserve the run structure just
        // as for the associated presentation cache, including split labels.
        const label = directDrawingChild(point, 't');
        if (label && directDrawingChild(label, 'p')) {
            if (!refreshDiagramLabel(label, edit.text.split(/\r\n?|\n/u)))
                throw new Error('DOCX diagram label contains a field');
            continue;
        }
        const diagramNamespace = point.name.namespaceUri;
        const diagramPrefix = point.name.prefix || 'dgm';
        const drawingNamespace = diagramNamespace.includes('purl.oclc.org')
            ? OOXML_NAMESPACE.strictDrawingml
            : OOXML_NAMESPACE.drawingml;
        const drawingPrefix = 'a';
        let textBody = directDrawingChild(point, 't');
        if (!textBody) {
            textBody = ooxmlElement(ooxmlName(diagramPrefix, 't', diagramNamespace));
            point.children.push(textBody);
        }
        textBody.children = [ooxmlElement(ooxmlName(drawingPrefix, 'p', drawingNamespace), [], [
                ooxmlElement(ooxmlName(drawingPrefix, 'r', drawingNamespace), [], [
                    ooxmlElement(ooxmlName(drawingPrefix, 't', drawingNamespace), [], [textNode(edit.text)]),
                ]),
            ])];
    }
}

export function refreshWordDiagramDrawing(entries, documentPartPath, context, command) {
    const { root, dataPartPath } = openWordDiagram(entries, documentPartPath, context, command.drawingId, true);
    if (!writeWordDiagramCache(entries, context.partChanges, documentPartPath, dataPartPath, root)) {
        throw new Error('A compatible native SmartArt drawing was not found');
    }
}

export function editWordDiagramTree(entries, documentPartPath, context, command) {
    const { document, root, dataPartPath, size } = openWordDiagram(entries, documentPartPath, context, command.drawingId);
    const cache = openWordDiagramCache(entries, context.partChanges, documentPartPath, dataPartPath, root);
    if (!cache) throw new Error('A compatible native SmartArt drawing was not found');
    if (command.kind === 'word.insertDiagramNode') {
        if (command.nodeId === undefined && command.position === undefined) {
            appendWordProcessNode(root, cache.drawing, command.text, undefined, nextDocumentGuid);
        } else {
            if (!['child','before','after'].includes(command.position) || typeof command.nodeId !== 'string'
                || typeof command.text !== 'string' || !command.text.trim()) throw new TypeError('Invalid SmartArt node insertion');
            const id = insertDiagramHierarchyNode(root, cache.drawing, size, command, nextDocumentGuid);
            // Use the same native run and cache writer as a subsequent edit.
            editWordDiagramLabels(root, [{id, text:command.text}]);
            if (!refreshWordDiagramLabels(root, cache.drawing)) throw new Error('Cannot label this SmartArt node');
        }
    } else if (command.kind === 'word.deleteDiagramNode') {
        deleteDiagramHierarchyNode(root, cache.drawing, size, command.nodeId);
    } else {
        changeWordDiagramHierarchy(root, cache.drawing, size, command);
    }
    context.partChanges.write(dataPartPath, document);
    context.partChanges.write(cache.drawingPart, cache.document);
}

function openWordDiagramCache(entries, partChanges, documentPartPath, dataPartPath, root) {
    const diagramNamespace = 'http://schemas.microsoft.com/office/drawing/2008/diagram';
    const extension = descendantElementsByLocalName(root, 'dataModelExt').find(node => node.name.namespaceUri === diagramNamespace);
    const id = getOoxmlAttribute(extension, undefined, 'relId');
    if (!id) return undefined;
    const drawingPart = resolveWordDiagramPart(entries, partChanges, documentPartPath, id, 'diagramDrawing')
        ?? resolveWordDiagramPart(entries, partChanges, dataPartPath, id, 'diagramDrawing');
    if (!drawingPart) return undefined;
    const document = partChanges.read(drawingPart);
    const drawing = document.children.find(node => node.kind === 'element' && node.name.namespaceUri === diagramNamespace && node.name.localName === 'drawing');
    return drawing ? { drawing, document, drawingPart } : undefined;
}

function writeWordDiagramCache(entries, partChanges, documentPartPath, dataPartPath, root) {
    const cache = openWordDiagramCache(entries, partChanges, documentPartPath, dataPartPath, root);
    if (!cache) return false;
    if (!refreshWordDiagramLabels(root, cache.drawing)) return false;
    partChanges.write(cache.drawingPart, cache.document);
    return true;
}

function refreshWordDiagramLabels(root, drawing) {
    const visible = new Map(childOoxmlElements(directDrawingChild(root, 'ptLst')).flatMap(point => {
        const type = getOoxmlAttribute(point, undefined, 'type');
        if (type && !['node', 'norm', 'asst'].includes(type)) return [];
        const id = getOoxmlAttribute(point, undefined, 'modelId');
        const label = directDrawingChild(point, 't');
        const lines = childOoxmlElements(label).filter(node => node.name.localName === 'p').map(paragraph =>
            descendantElementsByLocalName(paragraph, 't').map(textContentInEngine).join(''));
        return id && lines.length ? [[id, lines]] : [];
    }));
    const targets = new Map();
    for (const relation of childOoxmlElements(directDrawingChild(root, 'cxnLst'))) {
        if (getOoxmlAttribute(relation, undefined, 'type') !== 'presOf') continue;
        const source = visible.get(getOoxmlAttribute(relation, undefined, 'srcId'));
        const dest = getOoxmlAttribute(relation, undefined, 'destId');
        const order = Number(getOoxmlAttribute(relation, undefined, 'destOrd'));
        if (!source || !dest || !Number.isSafeInteger(order) || order < 0) continue;
        const selected = targets.get(dest) ?? [];
        selected.push({ source, order });
        targets.set(dest, selected);
    }
    let refreshed = false;
    for (const shape of descendantElementsByLocalName(drawing, 'sp')) {
        const values = targets.get(getOoxmlAttribute(shape, undefined, 'modelId'));
        if (!values) continue;
        const lines = values.sort((left, right) => left.order - right.order).flatMap(item => item.source);
        const body = directDrawingChild(shape, 'txBody');
        if (!body || !refreshDiagramLabel(body, lines)) continue;
        refreshed = true;
    }
    return refreshed;
}

// The diagram's presentation text is a cache. Change its text, not the
// semantic point list or layout. Keep per-run formatting and reuse the last
// paragraph's style when the refreshed label needs additional paragraphs.
function refreshDiagramLabel(body, lines) {
    const paragraphs = childOoxmlElements(body).filter(node => node.name.localName === 'p');
    if (!paragraphs.length || !lines.length) return false;
    const runs = paragraph => childOoxmlElements(paragraph).filter(node => node.name.localName === 'r');
    const textNodes = paragraph => runs(paragraph).map(run => directDrawingChild(run, 't')).filter(Boolean);
    if (paragraphs.some(p => childOoxmlElements(p).some(item => item.name.localName === 'fld'))) return false;
    const last = paragraphs.at(-1);
    const name = local => ooxmlName(last.name.prefix, local, last.name.namespaceUri);
    for (const [i, line] of lines.entries()) {
        let paragraph = paragraphs[i];
        if (!paragraph) {
            const props = directDrawingChild(last, 'pPr');
            paragraph = ooxmlElement(name('p'), [], props ? [structuredClone(props)] : []);
            const previous = paragraphs.at(-1);
            body.children.splice(body.children.indexOf(previous) + 1, 0, paragraph);
            paragraphs.push(paragraph);
        }
        const nodes = textNodes(paragraph);
        if (!nodes.length) {
            const style = directDrawingChild(runs(last)[0], 'rPr');
            const run = ooxmlElement(name('r'), [], [...(style ? [structuredClone(style)] : []),
                ooxmlElement(name('t'), [], [textNode(line)])]);
            const end = directDrawingChild(paragraph, 'endParaRPr');
            paragraph.children.splice(end ? paragraph.children.indexOf(end) : paragraph.children.length, 0, run);
            continue;
        }
        if (nodes.map(textContentInEngine).join('') === line) continue;
        const chars = Array.from(line);
        let at = 0;
        for (const [index, node] of nodes.entries()) {
            const end = index === nodes.length - 1 ? chars.length : at + Array.from(textContentInEngine(node)).length;
            setElementText(node, chars.slice(at, end).join(''));
            at = end;
        }
    }
    for (const paragraph of paragraphs.slice(lines.length)) body.children.splice(body.children.indexOf(paragraph), 1);
    return true;
}

const WORDPROCESSING_INK_URI = 'http://schemas.microsoft.com/office/word/2010/wordprocessingInk';

const INKML_NAMESPACE = 'http://www.w3.org/2003/InkML';

function insertWordInk(entries, documentPartPath, context, command) {
    validateWordInkEdit(command.brush, command.traces);
    const width = positiveDimension(command.width, 180);
    const height = positiveDimension(command.height, 72);
    const partPath = uniquePartPath(entries, 'customXml', 'itemInk1.xml');
    const partChanges = context.partChanges;
    const channels = inkChannelsForTraces(command.traces);
    const ink = createInkMlPart(command.brush, command.traces, channels);
    if (partChanges) partChanges.write(partPath, ink);
    else writeArchiveText(entries, partPath, serializeOoxmlXml(ink));
    ensureContentTypeOverride(entries, `/${partPath}`, 'application/inkml+xml', partChanges);
    const relationshipType = context.wordNamespace === OOXML_NAMESPACE.strictWordprocessingml
        ? 'http://purl.oclc.org/ooxml/officeDocument/relationships/customXml'
        : 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml';
    const relationshipId = ensurePartRelationship(entries, documentPartPath, relationshipType,
        path.posix.relative(path.posix.dirname(documentPartPath), partPath), undefined, partChanges);
    const relationshipNamespace = context.wordNamespace === OOXML_NAMESPACE.strictWordprocessingml
        ? OOXML_NAMESPACE.strictRelationshipAttributes
        : OOXML_NAMESPACE.relationshipAttributes;
    const drawingNamespace = context.wordNamespace === OOXML_NAMESPACE.strictWordprocessingml
        ? OOXML_NAMESPACE.strictDrawingml
        : OOXML_NAMESPACE.drawingml;
    const wordDrawingNamespace = context.wordNamespace === OOXML_NAMESPACE.strictWordprocessingml
        ? OOXML_NAMESPACE.strictWordprocessingDrawing
        : OOXML_NAMESPACE.wordprocessingDrawing;
    ensureNamespace(context.root, 'w14', OOXML_NAMESPACE.word2010);
    ensureNamespace(context.root, 'r', relationshipNamespace);
    ensureNamespace(context.root, 'a', drawingNamespace);
    ensureNamespace(context.root, 'wp', wordDrawingNamespace);
    const usedIds = new Set(descendantElementsByLocalName(context.root, 'docPr')
        .concat(descendantElementsByLocalName(context.root, 'cNvPr'))
        .map((element) => getOoxmlAttribute(element, undefined, 'id'))
        .filter((id) => Boolean(id)));
    const drawingId = nextNumericId(usedIds, 1);
    usedIds.add(drawingId);
    const contentId = nextNumericId(usedIds, Number(drawingId) + 1);
    const cx = pointsToEmu(width);
    const cy = pointsToEmu(height);
    const name = validatedOptionalDrawingText(command.name, 'ink name') ?? 'Ink';
    const alt = validatedOptionalDrawingText(command.alt, 'ink alternative text');
    const drawing = wordElement(context, 'drawing', [], [
        ooxmlElement(ooxmlName('wp', 'inline', wordDrawingNamespace), [
            unqualifiedAttribute('distT', '0'), unqualifiedAttribute('distB', '0'),
            unqualifiedAttribute('distL', '0'), unqualifiedAttribute('distR', '0'),
        ], [
            ooxmlElement(ooxmlName('wp', 'extent', wordDrawingNamespace), [
                unqualifiedAttribute('cx', String(cx)), unqualifiedAttribute('cy', String(cy)),
            ]),
            ooxmlElement(ooxmlName('wp', 'docPr', wordDrawingNamespace), [
                unqualifiedAttribute('id', drawingId), unqualifiedAttribute('name', name),
                ...(alt ? [unqualifiedAttribute('descr', alt)] : []),
            ]),
            ooxmlElement(ooxmlName('a', 'graphic', drawingNamespace), [], [
                ooxmlElement(ooxmlName('a', 'graphicData', drawingNamespace), [
                    unqualifiedAttribute('uri', WORDPROCESSING_INK_URI),
                ], [
                    ooxmlElement(ooxmlName('w14', 'contentPart', OOXML_NAMESPACE.word2010), [
                        attribute(ooxmlName('r', 'id', relationshipNamespace), relationshipId),
                    ], [
                        ooxmlElement(ooxmlName('w14', 'nvContentPartPr', OOXML_NAMESPACE.word2010), [], [
                            ooxmlElement(ooxmlName('w14', 'cNvPr', OOXML_NAMESPACE.word2010), [
                                unqualifiedAttribute('id', contentId), unqualifiedAttribute('name', `${name} content`),
                            ]),
                            ooxmlElement(ooxmlName('w14', 'cNvContentPartPr', OOXML_NAMESPACE.word2010)),
                        ]),
                        ooxmlElement(ooxmlName('w14', 'xfrm', OOXML_NAMESPACE.word2010), [], [
                            ooxmlElement(ooxmlName('a', 'off', drawingNamespace), [
                                unqualifiedAttribute('x', '0'), unqualifiedAttribute('y', '0'),
                            ]),
                            ooxmlElement(ooxmlName('a', 'ext', drawingNamespace), [
                                unqualifiedAttribute('cx', String(cx)), unqualifiedAttribute('cy', String(cy)),
                            ]),
                        ]),
                    ]),
                ]),
            ]),
        ]),
    ]);
    if (command.placement==='floating') {
        const {node}=wordNodes({wp:wordDrawingNamespace});
        drawing.children[0]=wordDrawingFrame(node,command,cx,cy,drawing.children[0].children.slice(1));
        const anchor=requireParagraph(context,command.afterParagraphId);
        anchor.children.push(wordElement(context,'r',[],[drawing]));
    } else {
        const paragraph = createParagraph(context, []);
        paragraph.children.push(wordElement(context, 'r', [], [drawing]));
        insertBodyBlock(context, command.afterParagraphId, paragraph);
    }
}

function updateWordInk(entries, documentPartPath, context, command) {
    const single = command.traceId !== undefined;
    const removing = command.removeRecognition !== undefined;
    if (removing) {
        if (Object.keys(command).some(key=>!['kind','drawingId','removeRecognition'].includes(key)))
            throw new TypeError('请单独移除墨迹识别结果');
    } else if (single) {
        if (command.brush !== undefined || command.traces !== undefined || typeof command.traceId !== 'string')
            throw new TypeError('A DOCX ink trace edit takes one traceId and points');
        validateInkTraces([{id:command.traceId,points:command.points}]);
    } else {
        validateWordInkEdit(command.brush, command.traces);
        if (command.traces.some(trace=>trace.brush!==undefined))
            throw new Error('Keep existing brush references when updating ink traces');
    }
    const target = requireWordInkTarget(entries, documentPartPath, context, command.drawingId);
    const partChanges = context.partChanges;
    const document = partChanges?.read(target.partPath) ?? parseOoxmlXml(readArchiveText(entries, target.partPath), target.partPath);
    const root = document.children.find((node) => node.kind === 'element' && node.name.namespaceUri === INKML_NAMESPACE && node.name.localName === 'ink');
    if (!root)
        throw new Error(`DOCX InkML root is invalid: ${target.partPath}`);
    if (removing) {
        const drawing = findParent(context.root, target.placement);
        const rel = partRelationshipById(entries, documentPartPath, target.relationshipId, false, partChanges);
        const {relationshipAttributes,strictRelationshipAttributes,word2010,wordprocessingDrawing,strictWordprocessingDrawing} = OOXML_NAMESPACE;
        if (!drawing || !activeWordElements(context).has(drawing) || !isWord(drawing,'drawing') ||
            ![word2010,wordprocessingDrawing,strictWordprocessingDrawing,context.wordNamespace].includes(target.contentPart.name.namespaceUri) ||
            ![relationshipAttributes+'/customXml',strictRelationshipAttributes+'/customXml'].includes(rel?.type) ||
            ['true','1'].includes(getOoxmlAttribute(target.placement,'','locked')) ||
            descendantElementsByLocalName(target.contentPart,'cpLocks').some(n=>['true','1'].includes(getOoxmlAttribute(n,'','noSelect'))))
            throw new Error('当前墨迹不可编辑');
        checkDrawingLocks(target.placement,['noSelect']);
        removeInkRecognition(root,command.removeRecognition);
        partChanges.write(target.partPath,document);
        return;
    }
    const channels = inkTraceFormatChannels(root);
    const formats = descendantElementsByLocalName(root, 'traceFormat').filter(n=>n.name.namespaceUri===INKML_NAMESPACE);
    if (!channels.length) channels.push('X','Y');
    if (formats.length > 1 || !channels.includes('X') || !channels.includes('Y') ||
        channels.some(name=>!['X','Y','F','T'].includes(name))) {
        throw new Error('DOCX ink channel layout cannot be rewritten without loss');
    }
    const traces = single ? [{ id:command.traceId, points:command.points }] : command.traces;
    const add = inkChannelsForTraces(traces).filter(name=>!channels.includes(name));
    if (add.length) {
        const format = formats[0];
        if (single || !format) throw new Error('Adding an ink channel requires a full trace update with a trace format');
        for (const name of add) {
            const channel = ooxmlElement(ooxmlName(format.name.prefix,'channel',INKML_NAMESPACE), [
                unqualifiedAttribute('name',name),unqualifiedAttribute('type','decimal'),
                ...(name === 'F' ? [unqualifiedAttribute('min','0'),unqualifiedAttribute('max','1')] : []),
            ]);
            format.children.push(channel);
            channels.push(name);
        }
    }
    if (single) {
        const targets = descendantElementsByLocalName(root,'trace').filter(n=>n.name.namespaceUri===INKML_NAMESPACE
            && getOoxmlAttribute(n,OOXML_NAMESPACE.xml,'id')===command.traceId);
        if (targets.length!==1) throw new Error('DOCX ink trace is missing or ambiguous');
        targets[0].children=[textNode(inkTraceText(traces[0],channels))];
    } else {
        patchInkMlBrush(root, command.brush);
        patchInkMlTraces(root, command.traces, channels);
    }
    if (partChanges) partChanges.write(target.partPath, document);
    else writeArchiveText(entries, target.partPath, serializeOoxmlXml(document));
}

function deleteWordInkDrawing(entries, documentPartPath, context, drawingId) {
    const targets = findWordInkTargets(entries, documentPartPath, context, drawingId);
    if (targets.length === 0)
        return false;
    if (targets.length > 1)
        throw new Error(`DOCX ink drawingId is not unique: ${drawingId}`);
    const target = targets[0];
    const drawing = closestAncestorByLocalName(context.root, target.contentPart, 'drawing') ?? target.contentPart;
    const parent = findParent(context.root, drawing);
    if (!parent)
        throw new Error(`DOCX ink drawing parent does not exist: ${drawingId}`);
    removeNode(parent, drawing);
    if (isWord(parent, 'r') && !parent.children.some((node) => node.kind === 'element'
        || (node.kind === 'text' && Boolean(node.value.trim())))) {
        const runParent = findParent(context.root, parent);
        if (runParent)
            removeNode(runParent, parent);
    }
    removeUnusedWordDrawingRelationships(entries, documentPartPath, context, new Set([target.relationshipId]));
    return true;
}

export function deleteWordDrawingPlacement(entries, documentPartPath, context, drawingId) {
    const matches = descendantElementsByLocalName(context.root, 'docPr')
        .filter(properties => getOoxmlAttribute(properties, undefined, 'id') === drawingId)
        .map(properties => findParent(context.root, properties))
        .filter(node => node && ['inline', 'anchor'].includes(node.name.localName));
    if (!matches.length) return false;
    if (matches.length !== 1) throw new Error(`DOCX drawingId is not unique: ${drawingId}`);
    const placement = matches[0];
    const drawing = findParent(context.root, placement);
    if (!drawing || !isWord(drawing, 'drawing')) throw new Error(`DOCX drawing parent does not exist: ${drawingId}`);
    const relations = new Set();
    visit(placement, node => {
        for (const { name, value } of node.attributes) {
            if (name.namespaceUri === OOXML_NAMESPACE.relationshipAttributes || name.namespaceUri === OOXML_NAMESPACE.strictRelationshipAttributes) {
                relations.add(value);
            }
        }
    });
    removeNode(drawing, placement);
    if (!childOoxmlElements(drawing).length) {
        const run = findParent(context.root, drawing);
        if (run) {
            removeNode(run, drawing);
            if (isWord(run, 'r') && childOoxmlElements(run).every(child => isWord(child, 'rPr'))) {
                const owner = findParent(context.root, run);
                if (owner) removeNode(owner, run);
            }
        }
    }
    removeUnusedWordDrawingRelationships(entries, documentPartPath, context, relations);
    return true;
}

function requireWordInkTarget(entries, documentPartPath, context, drawingId) {
    if (!drawingId || drawingId.length > 512)
        throw new TypeError('DOCX ink drawingId is invalid');
    const targets = findWordInkTargets(entries, documentPartPath, context, drawingId);
    if (targets.length !== 1)
        throw new Error(targets.length === 0
            ? `DOCX ink drawing was not found: ${drawingId}`
            : `DOCX ink drawingId is not unique: ${drawingId}`);
    return targets[0];
}

function findWordInkTargets(entries, documentPartPath, context, drawingId) {
    const partChanges = context.partChanges;
    return descendantElementsByLocalName(context.root, 'contentPart').flatMap((contentPart) => {
        const relationshipId = getRelationshipId(contentPart);
        if (!relationshipId)
            return [];
        const partPath = relationshipTargetById(entries, documentPartPath, relationshipId, partChanges);
        if (!partPath || !entries.has(partPath))
            return [];
        const placement = closestAncestorByLocalName(context.root, contentPart, 'inline')
            ?? closestAncestorByLocalName(context.root, contentPart, 'anchor');
        if (!placement)
            return [];
        const docPr = descendantElementsByLocalName(placement, 'docPr')[0];
        const contentProperties = descendantElementsByLocalName(contentPart, 'cNvPr')[0];
        if ((getOoxmlAttribute(docPr, undefined, 'id')
            ?? getOoxmlAttribute(contentProperties, undefined, 'id')
            ?? relationshipId) !== drawingId)
            return [];
        const inkDocument = partChanges?.inspect(partPath) ?? parseOoxmlXml(readArchiveText(entries, partPath), partPath);
        const inkRoot = inkDocument.children.find((node) => node.kind === 'element');
        if (inkRoot?.name.namespaceUri !== INKML_NAMESPACE || inkRoot.name.localName !== 'ink')
            return [];
        return [{ contentPart, placement, relationshipId, partPath }];
    });
}

function validateInkBrush(brush) {
    validatedDrawingColor(brush.color, 'ink color');
    if (!Number.isFinite(brush.width) || brush.width <= 0 || brush.width > 1_000
        || !Number.isFinite(brush.height) || brush.height <= 0 || brush.height > 1_000) {
        throw new TypeError('DOCX ink brush dimensions must be between 0 and 1000');
    }
    if (brush.tip !== 'ellipse' && brush.tip !== 'rectangle')
        throw new TypeError('DOCX ink brush tip is invalid');
}

function validateWordInkEdit(brush, traces) {
    validateInkBrush(brush);
    validateInkTraces(traces);
    for (const trace of traces) if (trace.brush !== undefined) validateInkBrush(trace.brush);
}

function validateInkTraces(traces) {
    if (!Array.isArray(traces) || traces.length < 1 || traces.length > 100_000) {
        throw new TypeError('DOCX ink must contain between 1 and 100000 traces');
    }
    const ids = new Set();
    let pointCount = 0;
    for (const [index,trace] of traces.entries()) {
        const id = trace.id ?? ('trace'+(index+1));
        if (!/^[A-Za-z_][A-Za-z0-9._-]{0,127}$/u.test(id) || ids.has(id)) {
            throw new TypeError(`DOCX ink trace id is invalid or duplicated: ${trace.id}`);
        }
        ids.add(id);
        if (!Array.isArray(trace.points) || trace.points.length < 1)
            throw new TypeError('DOCX ink trace must contain at least one point');
        pointCount += trace.points.length;
        for (const point of trace.points) {
            if (!Number.isFinite(point.x) || !Number.isFinite(point.y) || point.pressure < 0 || point.pressure > 1)
                throw new TypeError('Invalid DOCX ink coordinates or pressure');
            for (const [name, value] of Object.entries(point)) {
                if (value !== undefined && (!Number.isFinite(value) || Math.abs(value) > 1_000_000_000)) {
                    throw new TypeError(`DOCX ink point ${name} is invalid`);
                }
            }
        }
    }
    if (pointCount > 1_000_000)
        throw new TypeError('DOCX ink point count exceeds 1000000');
}

function createInkMlPart(brush, traces, channels) {
    const ink = (name, attributes = [], children = []) => ooxmlElement(ooxmlName('', name, INKML_NAMESPACE), attributes, children);
    const id = value => attribute(ooxmlName('xml', 'id', OOXML_NAMESPACE.xml), value);
    // Keep each pen selection with the strokes drawn under it. All xml:id
    // values share one namespace, including explicit user trace identifiers.
    const taken = new Set(traces.map((trace,index)=>trace.id ?? 'trace'+(index+1)));
    const freeId = name => {
        let suffix=1;
        while (taken.has(name+suffix)) suffix++;
        taken.add(name+suffix);
        return name+suffix;
    };
    const formatId=freeId('format'),contextId=freeId('ctx');
    const ids=new Map(),brushes=[];
    let nextBrush=1;
    const brushId = pen => {
        const fields=inkBrushProperties(pen);
        const key=JSON.stringify(fields);
        if (ids.has(key)) return ids.get(key);
        while (taken.has('brush'+nextBrush)) nextBrush++;
        const name='brush'+nextBrush++;
        ids.set(key,name);
        const properties=fields.map(({name,value,units})=>ink('brushProperty',[
            unqualifiedAttribute('name',name),unqualifiedAttribute('value',value),
            ...(units?[unqualifiedAttribute('units',units)]:[]),
        ]));
        brushes.push(ink('brush',[id(name)],properties));
        return name;
    };
    const primary=brushId(brush);
    const channelNodes = channels.map(name => ink('channel', [
        unqualifiedAttribute('name', name), unqualifiedAttribute('type', 'decimal'),
        ...(name === 'F' ? [unqualifiedAttribute('min', '0'), unqualifiedAttribute('max', '1')] : []),
    ]));
    const traceNodes = traces.map((trace,index) => {
        const pen=trace.brush===undefined ? primary : brushId(trace.brush);
        return ink('trace', [
            id(trace.id ?? 'trace'+(index+1)), unqualifiedAttribute('contextRef','#'+contextId),
            ...(pen===primary ? [] : [unqualifiedAttribute('brushRef','#'+pen)]),
        ],[textNode(inkTraceText(trace,channels))]);
    });
    return {
        kind: 'document', declaration: { version: '1.0', encoding: 'UTF-8', standalone: 'yes' },
        children: [ink('ink', [attribute(ooxmlName('', 'xmlns', OOXML_NAMESPACE.xmlns), INKML_NAMESPACE)], [
            ink('definitions', [], [ink('traceFormat', [id(formatId)], channelNodes), ...brushes]),
            ink('context', [id(contextId), unqualifiedAttribute('traceFormatRef', '#'+formatId), unqualifiedAttribute('brushRef', '#'+primary)]),
            ...traceNodes,
        ])],
    };
}

function patchInkMlBrush(root, brush) {
    let brushElement = descendantElementsByLocalName(root, 'brush')
        .find((element) => element.name.namespaceUri === INKML_NAMESPACE);
    if (!brushElement) {
        let definitions = childOoxmlElements(root, INKML_NAMESPACE, 'definitions')[0];
        if (!definitions) {
            definitions = ooxmlElement(ooxmlName(root.name.prefix, 'definitions', INKML_NAMESPACE));
            root.children.unshift(definitions);
        }
        brushElement = ooxmlElement(ooxmlName(root.name.prefix, 'brush', INKML_NAMESPACE), [
            attribute(ooxmlName('xml', 'id', OOXML_NAMESPACE.xml), 'brush1'),
        ]);
        definitions.children.push(brushElement);
    }
    for (const property of inkBrushProperties(brush)) {
        let target = childOoxmlElements(brushElement, INKML_NAMESPACE, 'brushProperty')
            .find((element) => getOoxmlAttribute(element, undefined, 'name') === property.name);
        if (!target) {
            target = ooxmlElement(ooxmlName(root.name.prefix, 'brushProperty', INKML_NAMESPACE));
            brushElement.children.push(target);
        }
        setOoxmlAttribute(target, ooxmlName('', 'name', ''), property.name);
        setOoxmlAttribute(target, ooxmlName('', 'value', ''), property.value);
        setOoxmlAttribute(target, ooxmlName('', 'units', ''), property.units);
    }
}

function patchInkMlTraces(root, traces, channels) {
    const existing = descendantElementsByLocalName(root, 'trace')
        .filter((element) => element.name.namespaceUri === INKML_NAMESPACE);
    traces.forEach((trace, index) => {
        let target = existing[index];
        if (!target) {
            target = ooxmlElement(ooxmlName(root.name.prefix, 'trace', INKML_NAMESPACE));
            root.children.push(target);
        }
        setOoxmlAttribute(target, ooxmlName('xml', 'id', OOXML_NAMESPACE.xml), trace.id ?? `trace${index + 1}`);
        if (trace.contextRef !== undefined)
            setOoxmlAttribute(target, ooxmlName('', 'contextRef', ''), trace.contextRef);
        else if (!getOoxmlAttribute(target, undefined, 'contextRef'))
            setOoxmlAttribute(target, ooxmlName('', 'contextRef', ''), '#ctx1');
        if (trace.brushRef !== undefined)
            setOoxmlAttribute(target, ooxmlName('', 'brushRef', ''), trace.brushRef);
        target.children = [textNode(inkTraceText(trace, channels))];
    });
    for (const target of existing.slice(traces.length)) {
        const parent = findParent(root, target);
        if (parent)
            removeNode(parent, target);
    }
}

function inkBrushProperties(brush) {
    return [
        { name: 'color', value: validatedDrawingColor(brush.color, 'ink color') },
        { name: 'width', value: formatInkNumber(brush.width), units: 'pt' },
        { name: 'height', value: formatInkNumber(brush.height), units: 'pt' },
        { name: 'tip', value: brush.tip },
    ];
}

function inkTraceFormatChannels(root) {
    const format = descendantElementsByLocalName(root, 'traceFormat')
        .find((element) => element.name.namespaceUri === INKML_NAMESPACE);
    return format ? childOoxmlElements(format, INKML_NAMESPACE, 'channel')
        .map((channel) => getOoxmlAttribute(channel, undefined, 'name') ?? '')
        .filter(Boolean) : [];
}

function inkChannelsForTraces(traces) {
    const points = traces.flatMap(({ points }) => points);
    return ['X', 'Y', ...(points.some(({ pressure }) => pressure !== undefined) ? ['F'] : []),
        ...(points.some(({ time }) => time !== undefined) ? ['T'] : [])];
}

function inkTraceText(trace, channels) {
    return trace.points.map((point, index) => channels.map((channel) => {
        if (channel === 'X')
            return formatInkNumber(point.x);
        if (channel === 'Y')
            return formatInkNumber(point.y);
        if (channel === 'F')
            return formatInkNumber(point.pressure ?? 0.5);
        if (channel === 'T')
            return formatInkNumber(point.time ?? index);
        return '?';
    }).join(' ')).join(', ');
}

function formatInkNumber(value) {
    return String(Math.round(value * 1_000_000) / 1_000_000);
}

function validatedOptionalDrawingText(value, label) {
    if (value === undefined)
        return undefined;
    validateDrawingText(value, label);
    return value;
}

function updateWordLegacyDrawing(entries, documentPartPath, context, command) {
    const target = requireWordLegacyDrawing(context, command.drawingId);
    const shape = target.shape;
    const parentCoordinateSpace = vmlParentGroupCoordinateSpace(context.root, shape);
    if (command.name !== undefined) {
        validateDrawingText(command.name, 'drawing name');
        setOoxmlAttribute(shape, ooxmlName('', 'title', ''), command.name);
        const image = descendantElementsByLocalName(shape, 'imagedata')[0];
        if (image)
            setOoxmlAttribute(image, ooxmlName('o', 'title', OOXML_NAMESPACE.officeVml), command.name);
    }
    patchVmlShapeStyle(shape, command, parentCoordinateSpace);
    if (command.fillColor !== undefined) {
        setOoxmlAttribute(shape, ooxmlName('', 'fillcolor', ''), validatedDrawingColor(command.fillColor, 'fillColor'));
    }
    if (command.strokeColor !== undefined) {
        setOoxmlAttribute(shape, ooxmlName('', 'strokecolor', ''), validatedDrawingColor(command.strokeColor, 'strokeColor'));
    }
    if (command.strokeWidth !== undefined) {
        setOoxmlAttribute(shape, ooxmlName('', 'strokeweight', ''), `${validatedDrawingLength(command.strokeWidth, 'strokeWidth')}pt`);
    }
    if (!parentCoordinateSpace && command.wrap !== undefined)
        patchVmlWrap(context, shape, command.wrap);
    const textBox = childOoxmlElements(shape, OOXML_NAMESPACE.vml, 'textbox')[0];
    if (command.text !== undefined) {
        if (!textBox)
            throw new Error(`DOCX VML drawing is not a text box: ${command.drawingId}`);
        validateDrawingText(command.text, 'VML text box');
        patchVmlTextBoxText(context, textBox, command.text);
    }
    if (textBox)
        patchVmlTextBoxProperties(textBox, command);
    if (target.object) {
        if (command.programId !== undefined) {
            validateDrawingText(command.programId, 'OLE program id');
            setOoxmlAttribute(target.object, ooxmlName('', 'ProgID', ''), command.programId);
        }
        if (command.drawAspect !== undefined) {
            setOoxmlAttribute(target.object, ooxmlName('', 'DrawAspect', ''), command.drawAspect === 'icon' ? 'Icon' : 'Content');
        }
        const currentObjectType = getOoxmlAttribute(target.object, undefined, 'Type')?.toLowerCase();
        if (command.objectType === 'link' || command.linkTarget !== undefined) {
            if (command.objectFile || command.objectType === 'embed') {
                throw new TypeError('DOCX OLE linkTarget cannot be combined with an embedded object file');
            }
            if (command.objectType !== 'link' && currentObjectType !== 'link') {
                throw new TypeError('DOCX OLE linkTarget requires objectType link');
            }
            if (command.linkTarget === undefined) {
                throw new TypeError('DOCX OLE objectType link requires linkTarget');
            }
            replaceWordOleLinkTarget(entries, documentPartPath, target.object, command.linkTarget, context.partChanges);
            setOoxmlAttribute(target.object, ooxmlName('', 'Type', ''), 'Link');
        }
        else if (command.objectType === 'embed' || command.objectFile) {
            if (!command.objectFile && currentObjectType === 'link') {
                throw new TypeError('DOCX OLE objectType embed requires objectFile when converting a link');
            }
            if (command.objectFile)
                replaceWordOlePart(entries, documentPartPath, target.object, command.objectFile, context.partChanges);
            setOoxmlAttribute(target.object, ooxmlName('', 'Type', ''), 'Embed');
        }
        if (command.previewImage) {
            replaceWordOlePreview(entries, documentPartPath, context, shape, command.previewImage);
        }
    }
    else if (command.objectFile || command.previewImage || command.programId !== undefined
        || command.objectType !== undefined || command.linkTarget !== undefined || command.drawAspect !== undefined) {
        throw new Error(`DOCX drawing is not an OLE object: ${command.drawingId}`);
    }
}

function deleteWordLegacyDrawing(entries, documentPartPath, context, drawingId) {
    const target = requireWordLegacyDrawing(context, drawingId);
    const container = target.object
        ? closestAncestor(context.root, target.object, 'object') ?? target.shape
        : target.shape;
    const relationshipIds = new Set();
    for (const element of [container, ...(container === target.shape ? [] : [target.shape])]) {
        for (const descendant of [element, ...descendantElementsByLocalName(element, 'imagedata'),
            ...descendantElementsByLocalName(element, 'OLEObject')]) {
            const relationshipId = getOoxmlAttribute(descendant, OOXML_NAMESPACE.relationshipAttributes, 'id')
                ?? getOoxmlAttribute(descendant, OOXML_NAMESPACE.strictRelationshipAttributes, 'id');
            if (relationshipId)
                relationshipIds.add(relationshipId);
        }
    }
    const parent = findParent(context.root, container);
    if (!parent)
        throw new Error(`DOCX drawing parent does not exist: ${drawingId}`);
    removeNode(parent, container);
    pruneEmptyLegacyContainers(context.root, parent);
    removeUnusedWordDrawingRelationships(entries, documentPartPath, context, relationshipIds);
}

function removeUnusedWordDrawingRelationships(entries, documentPartPath, context, candidates) {
    if (!candidates.size) return;
    visit(context.root, node => {
        for (const { name, value } of node.attributes) {
            if (name.namespaceUri === OOXML_NAMESPACE.relationshipAttributes || name.namespaceUri === OOXML_NAMESPACE.strictRelationshipAttributes) {
                candidates.delete(value);
            }
        }
    });
    for (const id of candidates) removeRelationshipAndUnusedPart(entries, documentPartPath, id, context.partChanges);
}

function requireWordLegacyDrawing(context, drawingId) {
    if (!drawingId || drawingId.length > 254)
        throw new TypeError('DOCX legacy drawingId is invalid');
    const shapes = descendantElementsByLocalName(context.root, 'shape')
        .concat(...['arc', 'curve', 'group', 'line', 'oval', 'polyline', 'rect', 'roundrect']
        .map((name) => descendantElementsByLocalName(context.root, name)))
        .filter((element) => element.name.namespaceUri === OOXML_NAMESPACE.vml)
        .filter((element) => getOoxmlAttribute(element, undefined, 'id') === drawingId);
    if (shapes.length !== 1) {
        throw new Error(shapes.length === 0
            ? `DOCX legacy drawing was not found: ${drawingId}`
            : `DOCX legacy drawingId is not unique: ${drawingId}`);
    }
    const object = descendantElementsByLocalName(context.root, 'OLEObject').find((element) => (getOoxmlAttribute(element, undefined, 'ShapeID')
        ?? getOoxmlAttribute(element, undefined, 'shapeId')) === drawingId);
    return { shape: shapes[0], ...(object ? { object } : {}) };
}

function patchVmlShapeStyle(shape, command, coordinateSpace) {
    const patch = new Map();
    if (command.width !== undefined)
        patch.set('width', coordinateSpace
            ? String(roundVmlCoordinate(validatedDrawingLength(command.width, 'width') / coordinateSpace.width * coordinateSpace.coordinateWidth))
            : `${validatedDrawingLength(command.width, 'width')}pt`);
    if (command.height !== undefined)
        patch.set('height', coordinateSpace
            ? String(roundVmlCoordinate(validatedDrawingLength(command.height, 'height') / coordinateSpace.height * coordinateSpace.coordinateHeight))
            : `${validatedDrawingLength(command.height, 'height')}pt`);
    if (!coordinateSpace && command.placement !== undefined) {
        patch.set('position', command.placement === 'floating' ? 'absolute' : 'relative');
    }
    if (command.horizontalOffset !== undefined) {
        patch.set(coordinateSpace ? 'left' : 'margin-left', coordinateSpace
            ? String(roundVmlCoordinate(validatedDrawingOffset(command.horizontalOffset, 'horizontalOffset') / coordinateSpace.width * coordinateSpace.coordinateWidth))
            : `${validatedDrawingOffset(command.horizontalOffset, 'horizontalOffset')}pt`);
        if (coordinateSpace)
            patch.set('margin-left', undefined);
    }
    if (command.verticalOffset !== undefined) {
        patch.set(coordinateSpace ? 'top' : 'margin-top', coordinateSpace
            ? String(roundVmlCoordinate(validatedDrawingOffset(command.verticalOffset, 'verticalOffset') / coordinateSpace.height * coordinateSpace.coordinateHeight))
            : `${validatedDrawingOffset(command.verticalOffset, 'verticalOffset')}pt`);
        if (coordinateSpace)
            patch.set('margin-top', undefined);
    }
    if (command.rotation !== undefined)
        patch.set('rotation', String(validatedDrawingRotation(command.rotation)));
    if (command.zIndex !== undefined) {
        if (!Number.isSafeInteger(command.zIndex) || command.zIndex < -2_147_483_648 || command.zIndex > 2_147_483_647) {
            throw new TypeError('DOCX drawing zIndex must be a 32-bit integer');
        }
        patch.set('z-index', String(command.zIndex));
    }
    if (command.flipHorizontal !== undefined || command.flipVertical !== undefined) {
        patch.set('flip', command.flipHorizontal && command.flipVertical
            ? 'xy'
            : command.flipHorizontal ? 'x' : command.flipVertical ? 'y' : undefined);
    }
    if (command.verticalTextAlignment !== undefined)
        patch.set('v-text-anchor', command.verticalTextAlignment);
    patchVmlStyleAttribute(shape, patch);
}

function vmlParentGroupCoordinateSpace(root, shape) {
    let parent = findParent(root, shape);
    while (parent && !(parent.name.namespaceUri === OOXML_NAMESPACE.vml && parent.name.localName === 'group')) {
        parent = findParent(root, parent);
    }
    return parent ? vmlGroupCoordinateSpace(root, parent) : undefined;
}

function vmlGroupCoordinateSpace(root, group) {
    const parentSpace = vmlParentGroupCoordinateSpace(root, group);
    const style = parseVmlStyleDeclarations(getOoxmlAttribute(group, undefined, 'style'));
    const width = engineVmlLayoutLength(style.get('width'), 'horizontal', parentSpace);
    const height = engineVmlLayoutLength(style.get('height'), 'vertical', parentSpace);
    if (width === undefined || height === undefined || width <= 0 || height <= 0)
        return undefined;
    const coordinates = (getOoxmlAttribute(group, undefined, 'coordsize') ?? '21600,21600')
        .split(/[\s,]+/u).filter(Boolean).map(Number);
    const coordinateWidth = Number.isFinite(coordinates[0]) && coordinates[0] > 0 ? coordinates[0] : 21600;
    const coordinateHeight = Number.isFinite(coordinates[1]) && coordinates[1] > 0 ? coordinates[1] : 21600;
    return { width, height, coordinateWidth, coordinateHeight };
}

function parseVmlStyleDeclarations(value) {
    const output = new Map();
    for (const declaration of value?.split(';') ?? []) {
        const separator = declaration.indexOf(':');
        if (separator < 1)
            continue;
        const name = declaration.slice(0, separator).trim().toLowerCase();
        const propertyValue = declaration.slice(separator + 1).trim();
        if (name && propertyValue)
            output.set(name, propertyValue);
    }
    return output;
}

function engineVmlLayoutLength(value, axis, coordinateSpace) {
    const normalized = value?.trim();
    if (coordinateSpace && /^-?(?:\d+(?:\.\d*)?|\.\d+)$/u.test(normalized ?? '')) {
        const coordinate = Number(normalized);
        return coordinate / (axis === 'horizontal' ? coordinateSpace.coordinateWidth : coordinateSpace.coordinateHeight)
            * (axis === 'horizontal' ? coordinateSpace.width : coordinateSpace.height);
    }
    const match = normalized?.match(/^(-?(?:\d+(?:\.\d*)?|\.\d+))(emu|px|pt|pc|in|cm|mm)?$/iu);
    if (!match)
        return undefined;
    const factors = {
        pt: 1, pc: 12, in: 72, cm: 72 / 2.54, mm: 72 / 25.4, px: 72 / 96, emu: 1 / 12_700,
    };
    return Number(match[1]) * (factors[match[2]?.toLowerCase() ?? 'pt'] ?? 1);
}

function roundVmlCoordinate(value) {
    return Math.round(value * 1000) / 1000;
}

function patchVmlTextBoxProperties(textBox, command) {
    if (command.textInsets) {
        const { left, top, right, bottom } = command.textInsets;
        setOoxmlAttribute(textBox, ooxmlName('', 'inset', ''), [left, top, right, bottom]
            .map((value, index) => `${validatedDrawingLength(value, `textInsets[${index}]`)}pt`).join(','));
    }
    if (command.textDirection !== undefined) {
        const patch = new Map();
        patch.set('layout-flow', command.textDirection === 'horizontal' ? 'horizontal'
            : command.textDirection === 'stacked' ? 'vertical-ideographic' : 'vertical');
        patch.set('mso-layout-flow-alt', command.textDirection === 'vertical-270' ? 'bottom-to-top' : undefined);
        patchVmlStyleAttribute(textBox, patch);
    }
}

function patchVmlTextBoxText(context, textBox, text) {
    // v:textbox admits a local foreign payload as well as w:txbxContent.
    // Only a single Word story is a text editing target.
    const children = childOoxmlElements(textBox);
    const [content] = children;
    if (children.length !== 1 || content.name.namespaceUri !== context.wordNamespace || content.name.localName !== 'txbxContent')
        throw new Error('DOCX VML text box requires one w:txbxContent story');
    const textNodes = descendantElementsByLocalName(content, 't')
        .filter((element) => element.name.namespaceUri === context.wordNamespace);
    if (textNodes.length > 0) {
        setElementText(textNodes[0], text);
        for (const node of textNodes.slice(1))
            setElementText(node, '');
        return;
    }
    content.children.push(createParagraph(context, [{ text }]));
}

function patchVmlWrap(context, shape, wrap) {
    let element = descendantElementsByLocalName(shape, 'wrap')
        .find((candidate) => candidate.name.namespaceUri === OOXML_NAMESPACE.wordVml);
    if (!element) {
        ensureNamespace(context.root, 'w10', OOXML_NAMESPACE.wordVml);
        element = ooxmlElement(ooxmlName('w10', 'wrap', OOXML_NAMESPACE.wordVml));
        shape.children.push(element);
    }
    const value = wrap === 'top-bottom' ? 'topAndBottom' : wrap;
    setOoxmlAttribute(element, ooxmlName('', 'type', ''), value);
}

function patchVmlStyleAttribute(element, patch) {
    const entries = [];
    for (const declaration of (getOoxmlAttribute(element, undefined, 'style') ?? '').split(';')) {
        const separator = declaration.indexOf(':');
        if (separator < 1)
            continue;
        const name = declaration.slice(0, separator).trim().toLowerCase();
        const value = declaration.slice(separator + 1).trim();
        if (name && value && !entries.some(([candidate]) => candidate === name))
            entries.push([name, value]);
    }
    for (const [name, value] of patch) {
        const index = entries.findIndex(([candidate]) => candidate === name);
        if (value === undefined) {
            if (index >= 0)
                entries.splice(index, 1);
        }
        else if (index >= 0) {
            entries[index] = [name, value];
        }
        else {
            entries.push([name, value]);
        }
    }
    setOoxmlAttribute(element, ooxmlName('', 'style', ''), entries.map(([name, value]) => `${name}:${value}`).join(';'));
}

function replaceWordOlePart(entries, documentPartPath, object, file, partChanges?) {
    const relationshipId = getRelationshipId(object);
    if (!relationshipId)
        throw new Error('DOCX OLE relationship is missing');
    const extension = safePartExtension(file.fileName, 'bin');
    const fileName = sanitizePartFileName(file.fileName, `object-${nextDocumentIdentifierBytes(4).toString('hex')}.${extension}`);
    const partPath = uniquePartPath(entries, path.posix.join(path.posix.dirname(documentPartPath), 'embeddings'), fileName);
    entries.set(partPath, decodeBinaryPart(file.base64, 'OLE object'));
    const oldPartPath = replacePartRelationshipTarget(entries, documentPartPath, relationshipId,
        path.posix.relative(path.posix.dirname(documentPartPath), partPath), false, partChanges);
    ensureContentTypeOverride(entries, `/${partPath}`, validatedMimeType(file.mimeType), partChanges);
    removePartIfUnreferenced(entries, oldPartPath, partChanges);
}

function replaceWordOleLinkTarget(entries, documentPartPath, object, value, partChanges?) {
    const linkTarget = value.trim();
    if (!linkTarget || linkTarget.length > 8_192 || /[\u0000-\u001F\u007F]/u.test(linkTarget)) {
        throw new TypeError('DOCX OLE linkTarget is invalid');
    }
    const relationshipId = getRelationshipId(object);
    if (!relationshipId)
        throw new Error('DOCX OLE relationship is missing');
    const oldPartPath = replacePartRelationshipTarget(entries, documentPartPath, relationshipId, linkTarget, true, partChanges);
    removePartIfUnreferenced(entries, oldPartPath, partChanges);
}

function replaceWordOlePreview(entries, documentPartPath, context, shape, picture) {
    const type = picture?.mimeType;
    const extension = type === 'image/png' ? 'png' : type === 'image/jpeg' ? 'jpg' : type === 'image/gif' ? 'gif' : undefined;
    if (!extension) throw new TypeError('DOCX fallback picture must be PNG, JPEG or GIF');
    const bytes = Buffer.from(decodeImage(picture.base64));
    const valid = extension === 'png' ? bytes.subarray(0, 8).equals(Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]))
        : extension === 'jpg' ? bytes.subarray(0, 3).equals(Buffer.from([255, 216, 255]))
        : ['GIF87a', 'GIF89a'].includes(bytes.subarray(0, 6).toString('ascii'));
    if (!valid) throw new TypeError('DOCX fallback picture does not match its declared format');
    let image = childOoxmlElements(shape, OOXML_NAMESPACE.vml, 'imagedata')[0];
    if (!image) {
        ensureNamespace(context.root, 'v', OOXML_NAMESPACE.vml);
        image = ooxmlElement(ooxmlName('v', 'imagedata', OOXML_NAMESPACE.vml));
        shape.children.unshift(image);
    }
    const oldId = getRelationshipId(image);
    const relationshipNamespace = wordRelationshipNamespace(context);
    const prefix = image.attributes.find(attr => attr.name.namespaceUri === relationshipNamespace && attr.name.localName === 'id')?.name.prefix || 'r';
    ensureNamespace(image, prefix, relationshipNamespace);
    const fileName = sanitizeImageName(picture.fileName, extension);
    const directory = path.posix.dirname(documentPartPath);
    const partPath = uniquePartPath(entries, path.posix.join(directory, 'media'), fileName);
    entries.set(partPath, bytes);
    const partChanges = context.partChanges;
    ensureImageContentType(entries, extension, type, partPath, partChanges);
    const newId = addImageRelationship(entries, documentPartPath, path.posix.relative(directory, partPath), context.wordNamespace, partChanges);
    setOoxmlAttribute(image, ooxmlName(prefix, 'id', relationshipNamespace), newId);

    if (oldId) removeUnusedWordDrawingRelationships(entries, documentPartPath, context, new Set([oldId]));
}

function replacePartRelationshipTarget(entries, sourcePartPath, relationshipId, target, external = false, partChanges?) {
    const oldPartPath = relationshipTargetById(entries, sourcePartPath, relationshipId, partChanges);
    const relationshipsPath = relationshipPartPath(sourcePartPath);
    const document = partChanges?.read(relationshipsPath) ?? parseOoxmlXml(readArchiveText(entries, relationshipsPath), relationshipsPath);
    const relationship = descendantElementsByLocalName(document.children.find((node) => node.kind === 'element'), 'Relationship').find((element) => getOoxmlAttribute(element, undefined, 'Id') === relationshipId);
    if (!relationship)
        throw new Error(`DOCX relationship does not exist: ${relationshipId}`);
    setOoxmlAttribute(relationship, ooxmlName('', 'Target', ''), target);
    setOoxmlAttribute(relationship, ooxmlName('', 'TargetMode', ''), external ? 'External' : undefined);
    if (partChanges) partChanges.write(relationshipsPath, document);
    else writeArchiveText(entries, relationshipsPath, serializeOoxmlXml(document));
    return oldPartPath;
}

// Only follow the chart's active, internal workbook edge. An archive can also
// contain unknown vendor attachments, unused relationships and original orphans.
function ownedChartWorkbook(entries, target, partChanges) {
    const root = partChanges?.peek(target)?.children.find(node => node.kind === 'element');
    if (root?.name.localName !== 'chartSpace'
        || ![OOXML_NAMESPACE.chart, OOXML_NAMESPACE.strictChart].includes(root.name.namespaceUri)) return;
    const data = childOoxmlElements(root, root.name.namespaceUri, 'externalData')[0];
    const id = data && getRelationshipId(data);
    const link = id && partRelationshipById(entries, target, id, false, partChanges);
    if (!link || ![OOXML_NAMESPACE.relationshipAttributes, OOXML_NAMESPACE.strictRelationshipAttributes]
        .some(namespace => link.type === namespace + '/package')) return;
    const resolved = resolveOoxmlInternalRelationshipTarget(target, link.target);
    if (/\.xlsx$/iu.test(resolved)) return createOoxmlPartLookup(partChanges)(resolved);
}

function removeRelationshipAndUnusedPart(entries, sourcePartPath, relationshipId, partChanges?) {
    const target = relationshipTargetById(entries, sourcePartPath, relationshipId, partChanges);
    const workbook = target && ownedChartWorkbook(entries, target, partChanges);
    removePartRelationship(entries, sourcePartPath, relationshipId, partChanges);
    removePartIfUnreferenced(entries, target, partChanges);
    if (workbook && !partChanges.has(target)) removePartIfUnreferenced(entries, workbook, partChanges);
}

function removePartIfUnreferenced(entries, partPath, partChanges?) {
    const candidate = partPath?.split(/[?#]/u, 1)[0];
    if (!candidate) return;
    const parts = partChanges ?? entries;
    const lookup = createOoxmlPartLookup(parts);
    const target = lookup(candidate);
    if (archivePartIsReferenced(entries, target ?? candidate, partChanges)) return;
    if (target) {
        const relationships = lookup(relationshipPartPath(target));
        parts.delete(target);
        if (relationships) parts.delete(relationships);
    }
    // A missing image can still have its own media type declaration.
    removeContentTypeOverride(entries, '/'+(target ?? candidate), partChanges);
}

function archivePartIsReferenced(entries, partPath, partChanges?) {
    const parts = partChanges ?? entries;
    // Compare against the intended part name even if the package omits its bytes.
    const lookup = createOoxmlPartLookup(new Set([partPath]));
    for (const relationshipsPath of parts.keys()) {
        if (!/\.rels$/iu.test(relationshipsPath))
            continue;
        const sourcePartPath = sourcePartPathFromRelationships(relationshipsPath);
        const document = partChanges?.inspect(relationshipsPath) ?? parseOoxmlXml(readArchiveText(entries, relationshipsPath), relationshipsPath);
        const root = document.children.find((node) => node.kind === 'element');
        if (!root)
            continue;
        for (const relationship of childOoxmlElements(root).filter(({ name }) => name.localName === 'Relationship')) {
            if (getOoxmlAttribute(relationship, undefined, 'TargetMode') === 'External')
                continue;
            const target = getOoxmlAttribute(relationship, undefined, 'Target');
            if (!target)
                continue;
            const resolved = resolveOoxmlInternalRelationshipTarget(sourcePartPath, target).split(/[?#]/u, 1)[0];
            if (lookup(resolved) === partPath)
                return true;
        }
    }
    return false;
}

function sourcePartPathFromRelationships(relationshipsPath) {
    if (relationshipsPath.toLowerCase() === '_rels/.rels')
        return '';
    return path.posix.join(path.posix.dirname(path.posix.dirname(relationshipsPath)), path.posix.basename(relationshipsPath).replace(/\.rels$/iu, ''));
}

function getRelationshipId(element) {
    return getOoxmlAttribute(element, OOXML_NAMESPACE.relationshipAttributes, 'id')
        ?? getOoxmlAttribute(element, OOXML_NAMESPACE.strictRelationshipAttributes, 'id');
}

function closestAncestor(root, element, localName) {
    let current = element;
    while (current) {
        if (current.name.namespaceUri === root.name.namespaceUri && current.name.localName === localName)
            return current;
        current = findParent(root, current);
    }
    return undefined;
}

function closestAncestorByLocalName(root, element, localName) {
    let current = element;
    while (current) {
        if (current.name.localName === localName)
            return current;
        current = findParent(root, current);
    }
    return undefined;
}

function pruneEmptyLegacyContainers(root, start) {
    let current = start;
    while (current && ['object', 'pict', 'r', 'p'].includes(current.name.localName)) {
        const parent = findParent(root, current);
        if (!parent || current.children.some((node) => node.kind === 'element'
            || (node.kind === 'text' && Boolean(node.value.trim()))))
            return;
        removeNode(parent, current);
        current = parent;
    }
}

function validatedDrawingLength(value, name) {
    if (!Number.isFinite(value) || value < 0 || value > 169_093) {
        throw new TypeError(`DOCX drawing ${name} must be between 0 and 169093 points`);
    }
    return Math.round(value * 1000) / 1000;
}

function validatedDrawingOffset(value, name) {
    if (!Number.isFinite(value) || value < -169_093 || value > 169_093) {
        throw new TypeError(`DOCX drawing ${name} must be between -169093 and 169093 points`);
    }
    return Math.round(value * 1000) / 1000;
}

function validatedDrawingRotation(value) {
    if (!Number.isFinite(value) || value < -360_000 || value > 360_000) {
        throw new TypeError('DOCX drawing rotation is invalid');
    }
    return Math.round(value * 1000) / 1000;
}

function validatedDrawingColor(value, name) {
    const normalized = value.trim();
    if (!/^#[0-9A-F]{6}$/iu.test(normalized) && !/^[A-Za-z][A-Za-z0-9_-]{0,63}$/u.test(normalized)) {
        throw new TypeError(`DOCX drawing ${name} is invalid`);
    }
    return normalized.startsWith('#') ? normalized.toUpperCase() : normalized;
}

function validatedMimeType(value) {
    const normalized = value.trim().toLowerCase();
    if (!/^[a-z0-9!#$&^_.+-]+\/[a-z0-9!#$&^_.+-]+$/u.test(normalized)) {
        throw new TypeError('DOCX embedded object MIME type is invalid');
    }
    return normalized;
}

function decodeBinaryPart(base64, label) {
    if (!base64 || base64.length > 350_000_000)
        throw new TypeError(`DOCX ${label} payload is empty or too large`);
    const buffer = Buffer.from(base64, 'base64');
    if (buffer.byteLength === 0)
        throw new TypeError(`DOCX ${label} payload is invalid`);
    return new Uint8Array(buffer);
}
export { patchChartExSeriesName, ensureChartExSeriesData, patchChartExDimension, replaceChartExLevelPoints, insertBeforeDrawingChildren, updateWordDiagram, WORDPROCESSING_INK_URI, INKML_NAMESPACE, insertWordInk, updateWordInk, deleteWordInkDrawing, requireWordInkTarget, findWordInkTargets, validateWordInkEdit, createInkMlPart, patchInkMlBrush, patchInkMlTraces, inkBrushProperties, inkTraceFormatChannels, inkChannelsForTraces, inkTraceText, formatInkNumber, validatedOptionalDrawingText, updateWordLegacyDrawing, deleteWordLegacyDrawing, requireWordLegacyDrawing, patchVmlShapeStyle, vmlParentGroupCoordinateSpace, vmlGroupCoordinateSpace, parseVmlStyleDeclarations, engineVmlLayoutLength, roundVmlCoordinate, patchVmlTextBoxProperties, patchVmlTextBoxText, patchVmlWrap, patchVmlStyleAttribute, replaceWordOlePart, replaceWordOleLinkTarget, replaceWordOlePreview, replacePartRelationshipTarget, removeRelationshipAndUnusedPart, removePartIfUnreferenced, archivePartIsReferenced, sourcePartPathFromRelationships, getRelationshipId, closestAncestor, closestAncestorByLocalName, pruneEmptyLegacyContainers, validatedDrawingLength, validatedDrawingOffset, validatedDrawingRotation, validatedDrawingColor, validatedMimeType, decodeBinaryPart };
