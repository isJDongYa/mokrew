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
import { omitUndefined, hasKey, optionalField, itemAt } from '@mokrew/contracts/field-values';
import type { ParseContext, InlineContext, ParseLocation, WordRelationships, RunProperties, InlineResult, InlineState, Mark, WordField, WordDrawing, WordControl, WordRun } from './model.js';
import type { TableLook, TableProperties, TableStyle } from './model.js';
import type { OfficePackage, OoxmlXmlElement, OoxmlXmlNode, OoxmlXmlParent, Relationship } from '@mokrew/document/opc/ooxml/index';
import {readModel} from '../wordModel3d.js';
import {inkRecognitions} from '../wordInkRecognition.js';
import {drawingExtensions,gvmlRelationship} from '../wordDrawingExtensions.js';
import { extendedSymbol } from '../wordExtendedSymbol.js';
import { activeDrawingBlips, shapeVisibility } from '../wordHiddenAppearance.js';
import { retainedDrawingCommands } from './wordDrawingCommands.js';
import { decorativeDrawing, pictureResolution } from './wordOfficeFeatures.js';
import { wordVmlImage, vmlImageReference } from './wordVmlImage.js';
import { diagramReference } from '../wordDiagramOptions.js';
import { chartExRoot } from './wordChartEx.js';
import { chartExNamespace, wordChartReferenceIssue } from '../wordChartDrawing.js';
import { themedWordSurface } from './wordTheme.js';
import { shapeStyleReferences } from './wordThemeFormats.js';
import { internalDocxTarget } from '../opc/internalTarget.js';
import { pictureSources } from './wordPictureSources.js';
import { parseInkMl, parseInkElement, parseInkTraceSamples, inkTracePoints, xmlId, finiteNumber } from '@mokrew/document/opc/ooxml/ink-ml';
import { parseOfficeMathElement } from '@mokrew/document/opc/ooxml/office-math';
import { wordMathLinearSource } from '../wordMathLinear.js';
import { hasWordMathRevision, isWordMathRoot } from '../wordMathStructure.js';
import { OOXML_NAMESPACE, childOoxmlElements, firstOoxmlElement, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import './wordAltChunk.js';
import { wordInfrastructureAst } from './wordInfrastructure.js';
import './wordExtension.js';
import '@mokrew/document/opc/projection/xml';
import { parseWordChartContent, parseWordDiagramContent } from './wordDrawing.js';
import { readWordDrawingGroup } from './wordGroupDrawing.js';
import { readWordTextBox, shapeCaption } from './wordTextBox.js';
import { isDrawingLinePreset } from '@mokrew/document/drawing/drawing-line';
import { hasDrawingShapePreset } from '@mokrew/document/drawing/shape-geometry-core';
import { readWordShapeGeometry } from './wordShapeGeometry.js';
import { paint } from './wordDiagramDrawing.js';
import { stableWordNodeId, syntheticWordStructuralId, wordSupplementarySymbolMarker } from '../wordIdentifiers.js';
import { wordTableCellSpan, wordTableMembers, wordTableRowGrid } from '../wordTableGrid.js';
import { wordBoolean, wordHex } from './wordSchemaValues.js';
import { readWordPictureCrop, readWordPictureStyle, readWordAspectLock, wordPictureMask, wordPicturePart } from '../wordPictures.js';
import { readWordDrawingAnchor, readInlineDrawingMargins } from '../wordAnchor.js';
import './customXmlBinding.js';
import {
  wordRevisionMarkers, wordNamespaces, INKML_NAMESPACE, wordToggleEnabled, resolveLinkedStyle,
  mergeTableStyle, mergeTableSurface, mergeTableCellSurface, parseWordBlocks,
} from './word.part01.js';
import {
  parseTableWidth, tableMeasurePoints, parseTableBorders, parseShading, parseCellMargins, twipPoints,
  onOffElement, registerContentControl, onOffAttribute, mergeParagraphFormats,
} from './word.part03.js';
import {
  parseRunProperties, directWordChild, directWordChildren, descendantsByLocalName, allElements, isWord,
  wordAttribute, relationshipAttribute, elementText, visibleText, descendantTextByLocalName,
  revisionKind, mergeInline, wordDrawingWrap, drawingPositionOffset, drawingRotation, elementAttribute,
  isVmlDrawable, directVmlChildren, topLevelVmlDrawables, parseVmlDrawingSurface, wordSymbol,
  halfPoints, emuPoints, optional,
} from './word.part04.js';

function parseInlineNodes(nodes: OoxmlXmlNode[], state: InlineState, context: InlineContext | ParseContext, sourcePartPath = context.documentPart, location: ParseLocation = {}): InlineResult {
    const runs: WordRun[] = [];
    const images: WordDrawing[] = [];
    for (const node of nodes) {
        if (node.kind !== 'element')
            continue;
        if (isWord(node, 'pPr'))
            continue;
        if (isWord(node, 'r')) {
            const runResult = parseRun(node, state, context, sourcePartPath);
            runs.push(...runResult.runs);
            images.push(...runResult.images);
            continue;
        }
        if (isWord(node, 'hyperlink')) {
            const relationshipId = relationshipAttribute(node, 'id');
            const anchor = wordAttribute(node, 'anchor');
            const linkTip = wordAttribute(node, 'tooltip');
            const linkHistory = wordAttribute(node, 'history') === undefined ? undefined : onOffAttribute(node,'history');
            const href = relationshipId ? state.relationships.get(relationshipId)?.target : anchor ? `#${anchor}` : undefined;
            mergeInline(runs, images, parseInlineNodes(node.children, { ...state, ...(href ? { href, ...optionalField('linkTip', linkTip), ...optionalField('linkHistory', linkHistory) } : {}) }, context, sourcePartPath, location));
            continue;
        }
        const revisionType = revisionKind(node);
        if (revisionType) {
            const revision: Mark = {
                type: revisionType,
                ...optional('id', wordAttribute(node, 'id')),
                ...optional('author', wordAttribute(node, 'author')),
                ...optional('date', wordAttribute(node, 'date')),
            };
            const children = parseInlineNodes(node.children, { ...state, revision }, context, sourcePartPath, location);
            // A nested run can carry its own visible change while still belonging to this source revision.
            if (revision.id) for (const run of children.runs) {
                if (run.revision?.id !== revision.id) {
                    run.reviewContainers = [...(run.reviewContainers ?? []), revision];
                }
            }
            mergeInline(runs, images, children);
            continue;
        }
        if (isWordMathRoot(node)) {
            if (!('pkg' in context)) throw new Error('Math requires a full paragraph parse');
            const text = descendantTextByLocalName(node, 't');
            const ordinal = location.mathRoots?.get(node);
            const linear = ordinal === undefined || state.revision || hasWordMathRevision(node) ? undefined : wordMathLinearSource(node);
            runs.push({
                text,
                ...state.paragraphRun,
                ...linkMetadata(state),
                ...(state.revision ? { revision: state.revision } : {}),
                math: {
                    id: `word:math:${context.mathIndex++}`,
                    display: node.name.localName === 'oMathPara' ? 'block' : 'inline',
                    ...(ordinal !== undefined ? { ordinal } : {}),
                    ...(linear !== undefined ? { linear } : {}),
                    text,
                    ast: parseOfficeMathElement(node),
                },
            });
            continue;
        }
        if (isWord(node, 'sdt')) {
            if (!('pkg' in context)) throw new Error('Content controls require a full paragraph parse');
            const control = registerContentControl(node, context, sourcePartPath, location, 'inline');
            const content = directWordChild(node, 'sdtContent');
            if (content) {
                const children = parseInlineNodes(content.children, state, context, sourcePartPath, {
                    ...location, parentContentControlId: control.contentControlId,
                });
                for (const run of children.runs) run.contentControl ??= { id: control.contentControlId, type: control.type, ...optionalField('title', control.title) };
                mergeInline(runs, images, children);
            }
            continue;
        }
        if (isWord(node, 'fldSimple')) {
            const field = wordAttribute(node, 'instr')?.trim();
            const result = parseInlineNodes(node.children, state, context, sourcePartPath, location);
            const detail = context.simpleFieldNodes.get(node);
            mergeInline(runs, images, field ? {
                ...result,
                runs: (result.runs.length ? result.runs : [{ text: '' }]).map((run, index) =>
                    ({ ...run, ...fieldRunMetadata(detail, index > 0, field) })),
            } : result);
            continue;
        }
        if (['smartTag', 'customXml', 'dir', 'bdo', 'subDoc'].some((name) => isWord(node, name))) {
            mergeInline(runs, images, parseInlineNodes(node.children, state, context, sourcePartPath, location));
        }
    }
    return { runs, images };
}

function resolveRunFormat(properties: OoxmlXmlElement | undefined, paragraphRun: RunProperties, context: InlineContext) {
    const direct = parseRunProperties(properties, context.themeFonts);
    const reviewMarkers = wordRevisionMarkers(properties);
    const characterStyleId = wordAttribute(directWordChild(properties, 'rStyle'), 'val');
    const characterStyleDefinition = characterStyleId
        ? resolveLinkedStyle(context.styles, characterStyleId, 'character')
        : undefined;
    const characterStyle = characterStyleDefinition?.run;
    const format: import('./model.js').RunProperties & { openTypeEnabled?: boolean; styleId?: string; directFormat: typeof direct; reviewMarkers?: typeof reviewMarkers } = {
        ...paragraphRun,
        ...(characterStyle ?? {}),
        ...direct,
        ...(characterStyleId ? { styleId: characterStyleDefinition?.summary.id ?? characterStyleId } : {}),
        directFormat: direct,
        ...(reviewMarkers.length ? { reviewMarkers } : {}),
    };
    if (format.openType) {
        format.openType = { ...paragraphRun?.openType, ...characterStyle?.openType, ...direct.openType };
        format.openTypeEnabled = context.openTypeEnabled === true;
    }
    // A direct East Asian font supplies a fallback alias within rPr, but
    // does not replace the Latin family inherited from a character style.
    if (direct.eastAsiaFont && !direct.asciiFont && !direct.highAnsiFont) {
        format.fontFamily = format.asciiFont ?? format.highAnsiFont ?? direct.eastAsiaFont;
    }
    // w:color replaces the entire inherited color. A fixed RGB has no theme
    // reference, and explicit auto has no resolved RGB to inherit either.
    if (properties && (format.color || format.themeColor) && directWordChild(properties, 'color')) {
        for (const key of ['color','themeColor','themeTint','themeShade'] as const) {
            if (!Object.hasOwn(direct, key)) delete format[key];
        }
    }
    return format;
}

function parseRun(run: OoxmlXmlParent, state: InlineState, context: InlineContext | ParseContext, sourcePartPath: string): InlineResult {
    const format = resolveRunFormat(directWordChild(run, 'rPr'), state.paragraphRun, context);
    const direct = format.directFormat;
    const runs: WordRun[] = [];
    const images: WordDrawing[] = [];
    const textParts: string[] = [];
    const pushText = () => {
        const text = textParts.splice(0).join('');
        if (!text)
            return;
        const supplemental = text.length === 2 && direct.asciiFont && childOoxmlElements(run).length === 2 &&
            wordSupplementarySymbolMarker(directWordChild(run,'t'),text);
        runs.push({
            text,
            ...format,
            ...(supplemental?{symbol:{...optionalField('codePoint', text.codePointAt(0)),character:text,...optionalField('fontFamily', direct.asciiFont)}}:{}),
            ...linkMetadata(state),
            ...(state.revision ? { revision: state.revision } : {}),
        });
    };
    let customMarkNode: OoxmlXmlElement | undefined;
    // A bracketed automatic mark is one editable object of source length two.
    // Keep its native brackets, without counting either as another note.
    const marked=run.children.length>=3 && run.children.some(child=>child.kind==='element' &&
        ['footnoteReference','endnoteReference','footnoteRef','endnoteRef'].includes(child.name.localName))
        ? childOoxmlElements(run).filter(child=>!isWord(child,'rPr')) : undefined;
    const brackets=marked?.length===3 && isWord(itemAt(marked, 0),'t') && isWord(itemAt(marked, 2),'t') &&
        elementText(marked[0])==='[' && elementText(marked[2])===']' && !wordAttribute(marked[1],'customMarkFollows');
    for (const child of run.children) {
        if (child.kind !== 'element' || child === customMarkNode || brackets && (child===marked[0] || child===marked[2]))
            continue;
        if (isWord(child, 't') || isWord(child, 'delText')) {
            if (context.hiddenFieldText.has(child)) continue;
            const binding = context.fieldResultNodes.get(child);
            if (binding) {
                pushText();
                runs.push({ text: elementText(child), ...format, ...fieldRunMetadata(binding.field, binding.continuation),
                    ...(!binding.field.href ? linkMetadata(state) : {}),
                    ...(state.revision ? { revision: state.revision } : {}) });
            } else textParts.push(elementText(child));
        }
        else if (isWord(child, 'fldChar') && context.emptyFieldBoundaries.has(child)) {
            pushText();
            runs.push({ text: '', ...format, ...fieldRunMetadata(context.emptyFieldBoundaries.get(child)) });
        }
        else if (isWord(child, 'drawing') || isWord(child, 'pict') || isWord(child, 'object')) {
            pushText();
            if (!('pkg' in context)) throw new Error('Images require a full paragraph parse');
            for (const image of parseRunImages(child, state.relationships, context, sourcePartPath)) {
                if (image.inParagraph && image.placement === 'inline') image.baseline = format.position ?? 0;
                images.push(image);
                if (image.inParagraph) runs.push({
                    text: '', image,
                    ...linkMetadata(state),
                    ...(state.revision ? { revision: state.revision } : {}),
                });
            }
        }
        else if (isWord(child, 'tab')) {
            if (context.hiddenFieldText.has(child)) continue;
            const binding = context.fieldResultNodes.get(child);
            if (binding) {
                pushText();
                runs.push({ text: '\t', ...format, ...fieldRunMetadata(binding.field, binding.continuation),
                    ...(!binding.field.href ? linkMetadata(state) : {}),
                    ...(state.revision ? { revision: state.revision } : {}) });
            } else textParts.push('\t');
        }
        else if (isWord(child, 'ptab')) {
            pushText();
            const positionalTab = parseWordPositionalTab(child);
            runs.push({
                text: '\t',
                ...format,
                ...(positionalTab ? { positionalTab } : {}),
                ...linkMetadata(state),
                ...(state.revision ? { revision: state.revision } : {}),
            });
        }
        else if (isWord(child, 'br') || isWord(child, 'cr')) {
            if (context.hiddenFieldText.has(child)) continue;
            const binding = context.fieldResultNodes.get(child);
            pushText();
            const source = child.name.localName === 'cr' ? 'cr' : 'br';
            const requestedType = source === 'br' ? wordAttribute(child, 'type') : undefined;
            const kind = requestedType === 'page' || requestedType === 'column'
                ? requestedType
                : 'line';
            const requestedClear = source === 'br' ? wordAttribute(child, 'clear') : undefined;
            const clear = requestedClear === 'none' || requestedClear === 'left'
                || requestedClear === 'right' || requestedClear === 'all'
                ? requestedClear
                : undefined;
            runs.push({
                text: '\n',
                ...format,
                break: { kind, source, ...(clear ? { clear } : {}) },
                ...(kind !== 'line' ? { ...optionalField('hardBreakOrdinal', state.hardBreaks?.get(child)) } : {}),
                ...(binding ? fieldRunMetadata(binding.field, binding.continuation) : {}),
                ...(!binding?.field.href ? linkMetadata(state) : {}),
                ...(state.revision ? { revision: state.revision } : {}),
            });
        }
        else if (isWord(child, 'lastRenderedPageBreak')) {
            pushText();
            runs.push({
                text: '',
                ...format,
                lastRenderedPageBreak: true,
                ...(state.revision ? { revision: state.revision } : {}),
            });
        }
        else if (wordDynamicBlockKind(child)) {
            pushText();
            runs.push({
                text: '\uFFFC',
                ...format,
                dynamicBlock: { ...optionalField('kind', wordDynamicBlockKind(child)) },
                ...linkMetadata(state),
                ...(state.revision ? { revision: state.revision } : {}),
            });
        }
        else if (isWord(child, 'noBreakHyphen') || isWord(child, 'softHyphen')) {
            pushText();
            const optionalHyphen = child.name.localName === 'softHyphen';
            runs.push({
                text: optionalHyphen ? '\u00AD' : '\u2011',
                ...format,
                hyphen: { kind: optionalHyphen ? 'optional' : 'non-breaking' },
                ...linkMetadata(state),
                ...(state.revision ? { revision: state.revision } : {}),
            });
        }
        else if (isWord(child, 'sym') || child.name.namespaceUri === OOXML_NAMESPACE.word2015Symex && child.name.localName==='symEx') {
            pushText();
            const symbol = isWord(child,'sym') ? wordSymbol(child) : extendedSymbol(child);
            if (symbol) {
                runs.push({
                    text: symbol.character,
                    ...format,
                    symbol,
                    ...linkMetadata(state),
                    ...(state.revision ? { revision: state.revision } : {}),
                });
            }
        }
        else if (isWord(child, 'footnoteReference') || isWord(child, 'endnoteReference')) {
            pushText();
            const noteId = wordAttribute(child, 'id');
            if (noteId) {
                const following: OoxmlXmlNode | undefined = run.children.slice(run.children.indexOf(child)+1).find(node=>node.kind==='element');
                customMarkNode = ['1','true','on'].includes(wordAttribute(child,'customMarkFollows') ?? '') && following && isWord(following,'t') ? following : undefined;
                const customMark = customMarkNode ? elementText(customMarkNode) : '';
                runs.push({
                    text: brackets?'[]':customMark,
                    ...format,
                    verticalAlign: 'superscript',
                    noteReference: {
                        noteType: child.name.localName === 'footnoteReference' ? 'footnote' : 'endnote',
                        noteId, ...(customMark ? {customMark} : {}), ...(brackets?{brackets:true}:{}),
                    },
                    ...linkMetadata(state),
                    ...(state.revision ? { revision: state.revision } : {}),
                });
            }
        }
        else if (isWord(child, 'annotationRef') || isWord(child, 'footnoteRef') || isWord(child, 'endnoteRef')) {
            pushText();
            const kind = isWord(child, 'annotationRef') ? 'annotation' : isWord(child, 'footnoteRef') ? 'footnote' : 'endnote';
            runs.push({
                text: brackets?'[]':'',
                ...format,
                storyReferenceMark: { kind, ...(brackets?{brackets:true}:{}) },
                ...(state.revision ? { revision: state.revision } : {}),
            });
        }
        else if (isWord(child, 'separator') || isWord(child, 'continuationSeparator')) {
            pushText();
            runs.push({
                text: '',
                ...format,
                noteSeparatorMark: {
                    kind: child.name.localName === 'separator'
                        ? 'separator'
                        : 'continuation-separator',
                },
                ...(state.revision ? { revision: state.revision } : {}),
            });
        }
        else if (isWord(child, 'ruby')) {
            pushText();
            const ruby = parseWordRuby(child, state, context);
            if (ruby) {
                runs.push({
                    text: ruby.baseRuns.map(({ text }) => text).join(''),
                    ...format,
                    ruby,
                    ...linkMetadata(state),
                    ...(state.revision ? { revision: state.revision } : {}),
                });
            }
            else {
                const base = directWordChild(child, 'rubyBase');
                if (base)
                    runs.push(...parseInlineNodes(base.children, state, context).runs);
            }
        }
    }
    pushText();
    return { runs, images };
}

function linkMetadata(state?: Pick<InlineState,'href'|'linkTip'|'linkHistory'>) {
    return state?.href ? {
        href:state.href,
        ...optional('linkTip',state.linkTip),
        ...optional('linkHistory',state.linkHistory),
    } : {};
}

function fieldRunMetadata(field: WordField | undefined, continuation = false, instruction = field?.instruction) {
    return { ...optional('field',instruction), ...(field ? { fieldId: field.id } : {}), ...(field?.locked ? { fieldLocked: true } : {}),
        ...(field?.code ? { fieldCode: field.code } : {}), ...(continuation ? { fieldContinuation: true } : {}),
        ...linkMetadata(field),
        ...(field?.directive ? { fieldDirective: field.directive } : {}),
        ...(field?.interactive?.kind === 'autoTextList' && field.interactive.tip ? { fieldTip: field.interactive.tip } : {}) };
}

function wordDynamicBlockKind(element: OoxmlXmlElement) {
    if (!wordNamespaces.has(element.name.namespaceUri))
        return undefined;
    const kinds = {
        dayShort: 'day-short',
        dayLong: 'day-long',
        monthShort: 'month-short',
        monthLong: 'month-long',
        yearShort: 'year-short',
        yearLong: 'year-long',
        pgNum: 'page-number',
    };
    return hasKey(kinds, element.name.localName) ? kinds[element.name.localName] : undefined;
}

function parseWordPositionalTab(element: OoxmlXmlElement) {
    const alignment = wordAttribute(element, 'alignment');
    const relativeTo = wordAttribute(element, 'relativeTo');
    const leader = wordAttribute(element, 'leader');
    if ((alignment !== 'left' && alignment !== 'center' && alignment !== 'right')
        || (relativeTo !== 'margin' && relativeTo !== 'indent')
        || (leader !== 'none' && leader !== 'dot' && leader !== 'hyphen'
            && leader !== 'underscore' && leader !== 'middleDot'))
        return undefined;
    return { alignment, relativeTo, leader };
}

function parseWordRuby(element: OoxmlXmlParent, state: InlineState, context: InlineContext | ParseContext) {
    const properties = directWordChild(element, 'rubyPr');
    const annotation = directWordChild(element, 'rt');
    const base = directWordChild(element, 'rubyBase');
    if (!properties || !annotation || !base)
        return undefined;
    const alignment = wordAttribute(directWordChild(properties, 'rubyAlign'), 'val');
    const language = wordAttribute(directWordChild(properties, 'lid'), 'val');
    const fontSize = halfPoints(wordAttribute(directWordChild(properties, 'hps'), 'val'));
    const raise = halfPoints(wordAttribute(directWordChild(properties, 'hpsRaise'), 'val'));
    const baseFontSize = halfPoints(wordAttribute(directWordChild(properties, 'hpsBaseText'), 'val'));
    if ((alignment !== 'center' && alignment !== 'distributeLetter'
        && alignment !== 'distributeSpace' && alignment !== 'left'
        && alignment !== 'right' && alignment !== 'rightVertical')
        || !language || fontSize === undefined || raise === undefined || baseFontSize === undefined) {
        return undefined;
    }
    const annotationRuns = parseInlineNodes(annotation.children, state, context).runs;
    const baseRuns = parseInlineNodes(base.children, state, context).runs;
    const dirtyElement = directWordChild(properties, 'dirty');
    return {
        alignment,
        fontSize,
        raise,
        baseFontSize,
        language,
        ...(dirtyElement ? { dirty: wordToggleEnabled(dirtyElement) } : {}),
        annotationRuns,
        baseRuns,
    };
}

// Drawings in a text box own their placement, blip and transform. A lookup
// on the enclosing shape must not consume a descendant's picture metadata.
function withoutBoxContents(node: OoxmlXmlElement): OoxmlXmlElement {
    if (isWord(node, 'txbxContent')) return { ...node, children: [] };
    return { ...node, children: node.children.map(child=>child.kind==='element' ? withoutBoxContents(child) : child) };
}

function parseRunImages(run: OoxmlXmlElement, relationships: ReadonlyMap<string, Relationship>, context: ParseContext, sourcePartPath = context.storyOwner ?? context.documentPart): WordDrawing[] {
    const output: (WordDrawing & { ink?: ReturnType<typeof parseWordInkContent> })[] = [];
    const source = run;
    if (isWord(run, 'drawing') && descendantsByLocalName(run, 'txbxContent').length)
        run = withoutBoxContents(run);
    const drawingElement = isWord(run, 'drawing') ? run : descendantsByLocalName(run, 'drawing')[0];
    const placementContainer = descendantsByLocalName(drawingElement ?? run, 'inline')[0]
        ?? descendantsByLocalName(drawingElement ?? run, 'anchor')[0];
    const placement = placementContainer?.name.localName === 'anchor' ? 'floating' : 'inline';
    const extent = descendantsByLocalName(placementContainer ?? drawingElement ?? run, 'extent')
        .find((element: OoxmlXmlElement) => getOoxmlAttribute(element, undefined, 'cx'));
    const docPr = descendantsByLocalName(placementContainer ?? drawingElement ?? run, 'docPr')[0]
        ?? descendantsByLocalName(run, 'cNvPr')[0];
    const drawingId = getOoxmlAttribute(docPr, undefined, 'id');
    const name = getOoxmlAttribute(docPr, undefined, 'name');
    const drawingHidden = getOoxmlAttribute(docPr, undefined, 'hidden');
    const visibility: {hidden?:boolean;unsupportedShapePresets?:string[]} = docPr?.name.localName === 'docPr' && drawingHidden !== undefined
        ? { hidden: ['1', 'true'].includes(drawingHidden) } : {};
    Object.assign(visibility, readInlineDrawingMargins(placementContainer), decorativeDrawing(docPr), retainedDrawingCommands(docPr));
    const alt = getOoxmlAttribute(docPr, undefined, 'descr') ?? getOoxmlAttribute(docPr, undefined, 'title');
    // Keep unsupported presets intact, including alternate markup and group
    // children. A future Office preset can still be round-tripped losslessly.
    if (drawingElement) {
        const unknown = new Set<string>();
        for (const item of descendantsByLocalName(drawingElement, 'prstGeom')) {
            if (!([OOXML_NAMESPACE.drawingml, OOXML_NAMESPACE.strictDrawingml]).some(uri => uri === item.name.namespaceUri)) continue;
            const preset = getOoxmlAttribute(item, undefined, 'prst');
            if (preset !== undefined && !hasDrawingShapePreset(preset)) unknown.add(preset);
        }
        if (unknown.size) {
            visibility.unsupportedShapePresets = [...unknown];
            for (const preset of unknown) context.partDiagnostics?.push({
                part: context.storyOwner ?? context.documentPart, code: 'unsupported-shape-preset',
                drawingId, preset, recovery: 'source-retained',
            });
        }
    }
    const picture = wordPicturePart(placementContainer);
    // The transient outline can be restored while cycling wrapping modes.
    // It is not the active exclusion polygon and must not affect layout.
    const placementSource: import('../wordAnchor.js').WordPlacement | undefined = placementContainer;
    const savedOutline=picture && placementSource && [...childOoxmlElements(placementSource),...(placementSource.formerAnchor?.children??[])].some(
        node=>node.name.localName.startsWith('wrap') && (('formerOutline' in node && node.formerOutline) || childOoxmlElements(node,node.name.namespaceUri,'wrapPolygon').length));
    const measure = (key: string) => {
        const source = getOoxmlAttribute(extent, undefined, key);
        if (!picture) return emuPoints(source);
        const emu = Number(source);
        return Number.isFinite(emu) && emu > 0 ? emu / 12700 : undefined;
    };
    const width = measure('cx');
    const height = measure('cy');
    const wrap = wordDrawingWrap(placementContainer);
    const anchor = readWordDrawingAnchor(placementContainer);
    const horizontalOffset = drawingPositionOffset(placementContainer, 'positionH');
    const verticalOffset = drawingPositionOffset(placementContainer, 'positionV');
    const rotation = drawingRotation(run);
    const inkTarget=(id: string)=>{
        const rel=relationships.get(id);
        if (rel?.type!==OOXML_NAMESPACE.relationshipAttributes+'/customXml'&&rel?.type!==OOXML_NAMESPACE.strictRelationshipAttributes+'/customXml')return;
        const target=internalDocxTarget(rel);
        if (target && context.pkg.partTypes && context.pkg.partTypes.get(target)?.split(';')[0]?.trim().toLowerCase()!=='application/inkml+xml') return;
        return target;
    };
    // Group parsing walks direct members. It needs the original caption story,
    // independent of the masked placement used by broad picture lookups.
    const groupContainer = source !== run && placementContainer
        ? childOoxmlElements(source, placementContainer.name.namespaceUri, placementContainer.name.localName)[0] : placementContainer;
    const gvmlTarget=(id: string)=>{
        const rel=relationships.get(id);
        const target=gvmlRelationship(rel) && internalDocxTarget(rel);
        return target && context.pkg.hasPart(target) ? target : undefined;
    };
    const originalNode=(node: OoxmlXmlElement)=>context.sourceNodes?.get(node)?.source??node;
    const extensions=drawingExtensions(groupContainer && originalNode(groupContainer),id=>!!gvmlTarget(id));
    const model=readModel(groupContainer,context.pkg,relationships);
    if (model) {
        const preview=model.blip && pictureSources(model.blip,context.pkg,relationships,context.addResource);
        return [{type:'drawing' as const,id:'word:drawing:'+context.drawingIndex++,drawingKind:'model3d',model3d:model.info,
            inParagraph:true,placement,...visibility,...optional('drawingId',drawingId),...optional('name',name),...optional('alt',alt),
            ...optional('drawingExtensions',extensions),...optional('width',width),...optional('height',height),...optional('wrap',wrap),
            ...optional('horizontalOffset',horizontalOffset),...optional('verticalOffset',verticalOffset),...optional('anchor',anchor),
            ...optional('resourceId',preview?.resourceId),...optional('pictureUnavailable',preview?.pictureUnavailable??(!preview?'missing-poster':undefined)),
        }];
    }
    const labelStyle = (id?: string) => {
        const style = id ? resolveLinkedStyle(context.styles, id, 'paragraph') : context.defaultParagraphStyle;
        return { paragraph: mergeParagraphFormats(context.defaultParagraph,style?.paragraph),
            run: {...context.defaultRun,...style?.run} };
    };
    const group = groupContainer && readWordDrawingGroup(groupContainer, { ...optionalField('width', width), ...optionalField('height', height) }, id => {
        const target = internalDocxTarget(relationships.get(id));
        const resourceId = target && context.addResource(target);
        return resourceId ? { resourceId, relationshipId: id } : undefined;
    }, (kind, id) => {
        const partPath = kind==='gvmlInk'?gvmlTarget(id):kind==='ink'?inkTarget(id):internalDocxTarget(relationships.get(id));
        if(partPath && kind==='gvmlInk' && context.pkg.partTypes?.get(partPath)?.split(';')[0]?.trim().toLowerCase()!=='application/inkml+xml')return;
        if (!partPath || !context.pkg.hasPart(partPath)) return;
        const model = kind === 'ink' || kind==='gvmlInk' ? parseWordInkContent(context.pkg, partPath) : parseWordChartContent(context.pkg, partPath, context.themeFonts?.drawingPalette);
        return model ? { partPath, model } : undefined;
    }, labelStyle, context.themeFonts?.drawingPalette, context.themeFonts?.themePalette?.formats,originalNode);
    if (group) return [{
        type: 'drawing' as const,
        id: `word:drawing:${context.drawingIndex++}`,
        drawingKind: group.kind,
        ...optional('drawingExtensions',extensions),
        inParagraph: true,
        placement,
        ...optional('drawingId', drawingId),
        ...visibility,
        ...optional('name', name),
        ...optional('alt', alt),
        ...optional('width', width),
        ...optional('height', height),
        ...optional('wrap', wrap),
        ...optional('horizontalOffset', horizontalOffset),
        ...optional('verticalOffset', verticalOffset),
        ...optional('anchor', anchor),
        group,
    }];
    for (const contentPart of descendantsByLocalName(run, 'contentPart')) {
        if (!([OOXML_NAMESPACE.word2010, OOXML_NAMESPACE.wordprocessingDrawing, OOXML_NAMESPACE.strictWordprocessingDrawing,
            OOXML_NAMESPACE.wordprocessingml, OOXML_NAMESPACE.strictWordprocessingml]).some(uri => uri === contentPart.name.namespaceUri)) continue;
        const relationshipId = relationshipAttribute(contentPart, 'id');
        const partPath = relationshipId ? inkTarget(relationshipId) : undefined;
        if (!partPath || !context.pkg.hasPart(partPath))
            continue;
        const ink = parseWordInkContent(context.pkg, partPath);
        if (!ink)
            continue;
        const contentDrawingProperties = descendantsByLocalName(contentPart, 'cNvPr')[0];
        output.push({
            type: 'drawing' as const,
            id: `word:drawing:${context.drawingIndex++}`,
            drawingKind: 'ink',
            inParagraph: true,
            placement,
            ...optional('drawingId', drawingId ?? getOoxmlAttribute(contentDrawingProperties, undefined, 'id') ?? relationshipId),
            ...optional('name', name ?? getOoxmlAttribute(contentDrawingProperties, undefined, 'name')),
            ...optional('alt', alt),
            ...(width !== undefined ? { width } : {}),
            ...(height !== undefined ? { height } : {}),
            ...optional('wrap', wrap),
            ...optional('horizontalOffset', horizontalOffset),
            ...optional('verticalOffset', verticalOffset),
            ...optional('rotation', rotation),
            ...optional('relationshipId', relationshipId),
            ...optional('anchor', anchor),
            partPath,
            ink,
        });
    }
    for (const blip of activeDrawingBlips(run)) {
        const primary = picture?.blip === blip ? picture : undefined;
        const sources = pictureSources(blip, context.pkg, relationships, context.addResource);
        if (!primary && !sources.resourceId) continue;
        const primaryTransform = primary && descendantsByLocalName(primary.picture,'xfrm')[0];
        const crop = primary && readWordPictureCrop(primary.fill);
        const pictureProperties = primary && descendantsByLocalName(primary.picture, 'cNvPr')[0];
        const click=primary&&docPr&&childOoxmlElements(docPr,blip.name.namespaceUri,'hlinkClick')[0];
        const clickId = click && relationshipAttribute(click,'id');
        const active = clickId ? relationships.get(clickId) : undefined;
        const pictureLink=active?.type.endsWith('/hyperlink')&&active.targetMode==='External'
          ? {href:active.target,...optional('tip',getOoxmlAttribute(click,'','tooltip')),
             ...optional('history',getOoxmlAttribute(click,'','history')===undefined?undefined:
               ['true','1'].includes(getOoxmlAttribute(click,'','history') ?? ''))} : undefined;
        if (primary && drawingId && savedOutline && !anchor?.polygon &&
            sourcePartPath === context.documentPart && (!context.storyOwner || context.storyOwner === context.documentPart)) {
            context.pkg.restorableBodyOutlines?.add(drawingId);
        }
        // Preserve the deferred raster properties on this fresh image.
        output.push(Object.assign(sources, {
            type: 'image' as const,
            ...optional('pictureLink',pictureLink),
            ...optional('drawingExtensions',primary&&extensions),
            ...pictureResolution(blip, primary?.fill, context.defaultDpi),
            placement,
            ...optional('drawingId', drawingId),
            ...visibility,
            ...optional('name', name),
            ...optional('alt', alt ?? getOoxmlAttribute(pictureProperties, undefined, 'descr')),
            ...(width !== undefined ? { width } : {}),
            ...(height !== undefined ? { height } : {}),
            ...optional('wrap', wrap),
            ...optional('horizontalOffset', horizontalOffset),
            ...optional('verticalOffset', verticalOffset),
            ...optional('rotation', rotation),
            ...(primary ? { inParagraph: true } : {}),
            ...(['1','true'].includes(getOoxmlAttribute(primaryTransform,undefined,'flipH') ?? '') ? { flipH:true } : {}),
            ...(['1','true'].includes(getOoxmlAttribute(primaryTransform,undefined,'flipV') ?? '') ? { flipV:true } : {}),
            ...optional('anchor', anchor),
            ...optional('crop', crop),
            ...(primary && wordPictureMask(primary)),
            ...(primary && readWordAspectLock(primary) ? {lockAspect:true} : {}),
            ...optional('pictureStyle',primary && readWordPictureStyle(primary)),
        }));
    }
    const vmlShapes = allElements(run).filter((element: OoxmlXmlElement) => element.name.namespaceUri === OOXML_NAMESPACE.vml && isVmlDrawable(element));
    const vmlShapeById = new Map<string,OoxmlXmlElement>();
    for (const shape of vmlShapes) {
        for (const role of ['fill', 'stroke']) {
            for (const child of directVmlChildren(shape, role))
                wordVmlImage(child, relationships, context, sourcePartPath, role);
        }
        const shapeId = getOoxmlAttribute(shape, undefined, 'id');
        if (shapeId)
            vmlShapeById.set(shapeId.toLowerCase(), shape);
    }
    const oleObjects = descendantsByLocalName(run, 'OLEObject');
    const oleShapeIds = new Set(oleObjects.map((object) => elementAttribute(object, 'ShapeID', 'shapeId')?.toLowerCase()).filter(Boolean));
    for (const shape of topLevelVmlDrawables(run)) {
        const shapeId = getOoxmlAttribute(shape, undefined, 'id');
        if (shapeId && oleShapeIds.has(shapeId.toLowerCase()))
            continue;
        const surface = parseVmlDrawingSurface(shape);
        const imageData = directVmlChildren(shape, 'imagedata').filter(vmlImageReference);
        for (const image of imageData) {
            const link = wordVmlImage(image, relationships, context, sourcePartPath, 'imagedata');
            if (!link) continue;
            const { id: relationshipId, path: target } = link;
            const resourceId = context.addResource(target);
            if (!resourceId) continue;
            const title = getOoxmlAttribute(image, OOXML_NAMESPACE.officeVml, 'title')
                ?? getOoxmlAttribute(image, '', 'title');
            output.push({
                type: 'image' as const,
                resourceId,
                partPath: target,
                relationshipId,
                compatibilityMode: 'vml',
                inParagraph: true,
                placement: surface.placement,
                ...optional('drawingId', shapeId),
                ...optional('name', title),
                ...optional('alt', title),
                ...optional('width', surface.width),
                ...optional('height', surface.height),
                ...optional('wrap', surface.wrap),
                ...optional('horizontalOffset', surface.horizontalOffset),
                ...optional('verticalOffset', surface.verticalOffset),
                ...optional('rotation', surface.rotation),
                ...optional('anchor', surface.anchor),
            });
        }
        if (imageData.length > 0)
            continue;
        output.push({
            ...surface,
            type: 'drawing' as const,
            id: `word:drawing:${context.drawingIndex++}`,
            ...(surface.drawingKind === 'shape' && (['rect', 'roundrect', 'oval'].includes(surface.geometry)
                || surface.geometry === 'line' && surface.points?.length === 2) ? { inParagraph: true } : {}),
            ...optional('drawingId', shapeId),
        });
    }
    for (const object of oleObjects) {
        const relationshipId = relationshipAttribute(object, 'id');
        const relationship = relationshipId ? relationships.get(relationshipId) : undefined;
        const partPath = internalDocxTarget(relationship);
        const linkTarget = relationship?.targetMode === 'External' ? relationship.target : undefined;
        const shapeId = elementAttribute(object, 'ShapeID', 'shapeId');
        const shape = shapeId ? vmlShapeById.get(shapeId.toLowerCase()) : undefined;
        const surface = shape ? parseVmlDrawingSurface(shape) : undefined;
        const preview = shape ? directVmlChildren(shape, 'imagedata')[0] : undefined;
        // Never show an embedded object payload as the fallback image.
        const previewLink = wordVmlImage(preview, relationships, context, sourcePartPath, 'preview');
        const previewPath = previewLink?.path !== partPath ? previewLink?.path : undefined;
        const type = elementAttribute(object, 'Type', 'type')?.toLowerCase();
        const aspect = elementAttribute(object, 'DrawAspect', 'dvAspect')?.toLowerCase();
        const programId = elementAttribute(object, 'ProgID', 'progId');
        const attachmentName = object.name.namespaceUri === OOXML_NAMESPACE.officeVml
            && programId?.toLowerCase() === 'package' && type === 'embed'
            && relationship?.type === OOXML_NAMESPACE.relationshipAttributes + '/oleObject'
            && partPath && context.pkg.hasPart(partPath) ? getOoxmlAttribute(shape, '', 'alt') : undefined;
        output.push({
            ...(surface ?? { placement: 'inline' }),
            type: 'drawing' as const,
            id: `word:drawing:${context.drawingIndex++}`,
            drawingKind: 'embedded-object',
            compatibilityMode: 'vml',
            ...optional('drawingId', shapeId ?? elementAttribute(object, 'ObjectID', 'objectId') ?? relationshipId),
            ...optional('relationshipId', relationshipId),
            ...optional('partPath', partPath),
            ...optional('objectResourceId', partPath ? context.addResource(partPath) : undefined),
            ...optional('linkTarget', linkTarget),
            ...optional('previewResourceId', previewPath ? context.addResource(previewPath) : undefined),
            ...optional('shapeId', shapeId),
            ...optional('name', attachmentName || (linkTarget && getOoxmlAttribute(shape,'','alt')) || getOoxmlAttribute(preview, undefined, 'title')
                || getOoxmlAttribute(shape, undefined, 'title') || programId),
            ...optional('attachmentName', attachmentName),
            ...optional('programId', programId),
            ...optional('objectId', elementAttribute(object, 'ObjectID', 'objectId')),
            ...(type === 'embed' || type === 'link' ? { objectType: type } : {}),
            ...(aspect === 'content' || aspect === 'icon' ? { drawAspect: aspect } : {}),
            ...optional('classId', elementAttribute(object, 'ClassID', 'classId')),
        });
    }
    for (const chart of descendantsByLocalName(run, 'chart')) {
        const relationshipId = relationshipAttribute(chart, 'id');
        const relation = relationshipId ? relationships.get(relationshipId) : undefined;
        const issue = wordChartReferenceIssue(placementContainer,chart,relation?.type);
        if (issue) {
            context.partDiagnostics?.push({code:issue,part:context.storyOwner ?? context.documentPart,
                drawingId,relationshipId,recovery:'source-retained'});
            continue;
        }
        const partPath = relation ? internalDocxTarget(relation) : undefined;
        if (chart.name.namespaceUri===chartExNamespace && !chartExRoot(context.pkg,partPath)) {
            context.partDiagnostics?.push({code:'chart-extension-target',part:context.storyOwner ?? context.documentPart,
                drawingId,relationshipId,recovery:'source-retained'});
            continue;
        }
        const chartContent = partPath ? parseWordChartContent(context.pkg, partPath, context.themeFonts?.drawingPalette) : undefined;
        if (chartContent?.userShapes?.issue)
            context.partDiagnostics?.push({code:chartContent.userShapes.issue,...optionalField('part', chartContent.userShapes.partPath??partPath),
                drawingId,relationshipId:chartContent.userShapes.relationshipId,recovery:'source-retained'});
        output.push({
            type: 'drawing' as const,
            id: `word:drawing:${context.drawingIndex++}`,
            ...optional('drawingId', drawingId),
            ...visibility,
            drawingKind: 'chart',
            inParagraph: true,
            placement,
            ...optional('name', name),
            ...optional('alt', alt),
            ...(width !== undefined ? { width } : {}),
            ...(height !== undefined ? { height } : {}),
            ...optional('wrap', wrap),
            ...optional('horizontalOffset', horizontalOffset),
            ...optional('verticalOffset', verticalOffset),
            ...optional('rotation', rotation),
            ...optional('relationshipId', relationshipId),
            ...optional('partPath', partPath),
            ...optional('anchor', anchor),
            ...(chartContent ? { chart: chartContent } : {}),
        });
    }
    for (const relIds of descendantsByLocalName(run, 'relIds')) {
        const reference = diagramReference(placementContainer, relIds, id => relationships.get(id)?.type);
        if (reference.issue) {
            context.partDiagnostics?.push({code:reference.issue,part:context.storyOwner ?? context.documentPart,
                drawingId,relationshipId:reference.id,slot:reference.slot,recovery:'source-retained'});
            if (reference.issue !== 'diagram-relationship') continue;
        }
        const relationshipId = relationshipAttribute(relIds, 'dm');
        const partPath = relationshipId ? internalDocxTarget(relationships.get(relationshipId)) : undefined;
        const layoutRelationshipId = relationshipAttribute(relIds, 'lo');
        const quickStyleRelationshipId = relationshipAttribute(relIds, 'qs');
        const colorsRelationshipId = relationshipAttribute(relIds, 'cs');
        const diagramContent = parseWordDiagramContent(context.pkg, {
            namespace: relIds.name.namespaceUri,
            ...optionalField('palette', context.themeFonts?.themePalette?.authored ? context.themeFonts.drawingPalette : undefined),
            ...optionalField('data', partPath),
            relationships,
            size: { width: (width ?? 0) * 12_700, height: (height ?? 0) * 12_700 },
            ...optionalField('layout', layoutRelationshipId ? internalDocxTarget(relationships.get(layoutRelationshipId)) : undefined),
            ...optionalField('quickStyle', quickStyleRelationshipId ? internalDocxTarget(relationships.get(quickStyleRelationshipId)) : undefined),
            ...optionalField('colors', colorsRelationshipId ? internalDocxTarget(relationships.get(colorsRelationshipId)) : undefined),
        });
        for (const definition of diagramContent?.definitions ?? []) {
            if (definition.issue && diagramContent) context.partDiagnostics?.push({code:definition.issue,...optional('part',hasKey(diagramContent.parts,definition.part) ? diagramContent.parts[definition.part] : undefined),
                drawingId,recovery:'source-retained'});
        }
        output.push({
            type: 'drawing' as const,
            id: `word:drawing:${context.drawingIndex++}`,
            ...optional('drawingId', drawingId),
            ...visibility,
            drawingKind: 'diagram',
            inParagraph: true,
            placement,
            ...optional('name', name),
            ...optional('alt', alt),
            ...(width !== undefined ? { width } : {}),
            ...(height !== undefined ? { height } : {}),
            ...optional('wrap', wrap),
            ...optional('horizontalOffset', horizontalOffset),
            ...optional('verticalOffset', verticalOffset),
            ...optional('rotation', rotation),
            ...optional('relationshipId', relationshipId),
            ...optional('partPath', partPath),
            ...optional('anchor', anchor),
            ...(diagramContent ? { diagram: diagramContent } : {}),
        });
    }
    if (drawingElement
        && output.length === 0
        && (descendantsByLocalName(run, 'wsp').length > 0 || descendantsByLocalName(run, 'sp').length > 0
            || descendantsByLocalName(run, 'cxnSp').length > 0)) {
        const theme = context.themeFonts?.drawingPalette;
        const story = readWordTextBox(isWord(source, 'drawing') ? source : drawingElement, theme, (child) => {
            const placement = childOoxmlElements(child).find(n => ['anchor', 'inline'].includes(n.name.localName));
            if (wordPicturePart(placement)) return parseRunImages(child, relationships, context, sourcePartPath)[0];
            return undefined;
        }, context.numbering, {
            paragraph: labelStyle,
            run: (properties, defaults) => resolveRunFormat(properties, defaults, context),
        });
        const text = descendantsByLocalName(source, 'txbxContent').map(visibleText).join('\n');
        const geometry = getOoxmlAttribute(descendantsByLocalName(run, 'prstGeom')[0], undefined, 'prst');
        const shape = descendantsByLocalName(run, 'wsp')[0] ?? descendantsByLocalName(run, 'sp')[0] ?? descendantsByLocalName(run, 'cxnSp')[0];
        const properties = shape && childOoxmlElements(shape, undefined, 'spPr')[0];
        const line = properties && childOoxmlElements(properties, undefined, 'ln')[0];
        const transform = properties && childOoxmlElements(properties,undefined,'xfrm')[0];
        const marker = (name: string) => {
            const end = line && childOoxmlElements(line,line.name.namespaceUri,name)[0];
            if (!end) return;
            return {type:getOoxmlAttribute(end,undefined,'type'),length:getOoxmlAttribute(end,undefined,'len'),
                width:getOoxmlAttribute(end,undefined,'w')};
        };
        const label = shapeCaption(story,labelStyle);
        const box = label ? undefined : story;
        const isBox = Boolean(box || (text && !label));
        const detail = (!isBox || box && box.geometry !== 'rect') &&
            readWordShapeGeometry(properties, (width ?? 0) * 12_700, (height ?? 0) * 12_700);
        const geometryDetail = !isBox && detail;
        const refs=shapeStyleReferences(shape,properties,theme,context.themeFonts?.themePalette?.formats);
        const connection = shape && childOoxmlElements(shape, OOXML_NAMESPACE.wordprocessingShape, 'cNvCnPr')[0];
        const readEndpoint = (name: string) => {
            const endpoint = connection && childOoxmlElements(connection, undefined, name)[0];
            const targetId = endpoint && getOoxmlAttribute(endpoint, undefined, 'id');
            const index = endpoint && Number(getOoxmlAttribute(endpoint, undefined, 'idx'));
            return targetId && index !== undefined && Number.isSafeInteger(index) && index >= 0 ? { targetId, index } : undefined;
        };
        const locks = shape ? descendantsByLocalName(shape, 'spLocks') : [];
        const locked = (name: string) => locks.some((node: OoxmlXmlElement) => ['1', 'true'].includes(getOoxmlAttribute(node, undefined, name) ?? ''));
        output.push({
            type: 'drawing' as const,
            id: `word:drawing:${context.drawingIndex++}`,
            ...optional('drawingId', drawingId),
            ...visibility,
            drawingKind: isBox ? 'text-box' : 'shape',
            ...optional('shapeVisibility',!isBox ? shapeVisibility(properties) : undefined),
            ...(!isBox && !isDrawingLinePreset(geometry) && shape?.name.namespaceUri === OOXML_NAMESPACE.wordprocessingShape && !locked('noTextEdit')
                && childOoxmlElements(shape, OOXML_NAMESPACE.wordprocessingShape, 'cNvSpPr').length
                ? { canEditShapeText:true } : {}),
            ...(label ? { shapeLabel:label } : {}),
            ...(box ? { box: detail ? { ...box, geometryDetail:detail } : box, inParagraph: true } : {}),
            placement,
            ...optional('name', name),
            ...optional('alt', alt),
            ...(width !== undefined ? { width } : {}),
            ...(height !== undefined ? { height } : {}),
            ...optional('wrap', wrap),
            ...optional('horizontalOffset', horizontalOffset),
            ...optional('verticalOffset', verticalOffset),
            ...optional('rotation', rotation),
            ...optional('text', text || undefined),
            ...optional('geometry', geometry),
            ...(connection ? { connector: { start: readEndpoint('stCxn'), end: readEndpoint('endCxn') } } : {}),
            ...(locked('noAdjustHandles') ? { noAdjustHandles: true } : {}),
            ...(locked('noEditPoints') ? { noEditPoints: true } : {}),
            ...(locked('noResize') ? { noResize: true } : {}),
            ...(locked('noRot') ? { noRotate: true } : {}),
            ...(geometryDetail ? { geometryDetail, inParagraph: true, ...refs,
                ...optional('headEnd',marker('headEnd')), ...optional('tailEnd',marker('tailEnd')),
                fill: paint(properties, theme) ?? refs.fill, stroke: paint(line, theme) ?? refs.stroke,
                strokeWidth: Number(getOoxmlAttribute(line, undefined, 'w')) || refs.strokeWidth || 0 } : {}),
            ...(['1','true'].includes(getOoxmlAttribute(transform,undefined,'flipH') ?? '') ? { flipH:true } : {}),
            ...(['1','true'].includes(getOoxmlAttribute(transform,undefined,'flipV') ?? '') ? { flipV:true } : {}),
            ...optional('anchor', anchor),
        });
    }
    if (!output.length && drawingElement && placementContainer) {
        const data = descendantsByLocalName(placementContainer, 'graphicData')[0];
        output.push({
            type: 'drawing' as const, id: `word:drawing:${context.drawingIndex++}`, drawingKind: 'retained',
            placement, width: width ?? 36, height: height ?? 18, ...visibility,
            ...optional('drawingId', drawingId), ...optional('name', name), ...optional('alt', alt),
            ...optional('graphicUri', getOoxmlAttribute(data, undefined, 'uri')),
            ...optional('anchor', anchor), ...optional('wrap', wrap),
        });
    }
    return output;
}

function borderDeclarations(node: OoxmlXmlElement | undefined) {
    return node && wordInfrastructureAst(node);
}

function parseWordInkContent(pkg: OfficePackage, partPath: string) {
    if (!pkg.hasPart(partPath) || !pkg.readXmlPart) return;
    const document = pkg.readXmlPart(partPath).tree;
    const model = parseInkMl(document,partPath);
    if (!model) return;
    const root = firstOoxmlElement(document,INKML_NAMESPACE,'ink');
    const recognitions = root ? inkRecognitions(root) : [];
    return recognitions.length ? {...model,recognitions} : model;
}

// Use the same logical tracks and leading header extent for rendering and
// for the conditional selectors written after a change to this table.
export function tableRegionGrid(table: OoxmlXmlElement, grid: OoxmlXmlElement | undefined, resolvedStyle: TableStyle, tableSurface: TableProperties, multirowHeaderStyle: boolean | undefined, wrappers: Map<OoxmlXmlElement, OoxmlXmlElement[]>) {
    const rows = wordTableMembers(table, 'tr', wrappers);
    // Repetition is always driven by the leading tblHeader rows. The
    // compatibility switch only extends their first-row formatting.
    let styledHeaders = 1;
    if (multirowHeaderStyle) {
        const end = rows.findIndex((row: OoxmlXmlParent) => {
            const flag = directWordChild(directWordChild(row, 'trPr'), 'tblHeader');
            return !(flag ? onOffElement(flag) : resolvedStyle.row?.repeatHeader);
        });
        styledHeaders = Math.max(1, end < 0 ? rows.length : end);
    }
    // A table can retain a style's conditional definitions while removing tblLook.
    // Keep the base and wholeTable formats, without inventing active regions.
    const look = tableSurface.look ?? {
        firstRow: false, lastRow: false, firstColumn: false, lastColumn: false,
        horizontalBanding: false, verticalBanding: false,
    };
    const authored = directWordChildren(grid, 'gridCol').map(column => twipPoints(wordAttribute(column, 'w')));
    const rowGrids = rows.map((row) => wordTableRowGrid(row, authored.length || undefined, wordTableMembers(row, 'tc', wrappers)));
    const columnCount = rowGrids.reduce((count, row) => Math.max(count, row.before + row.occupied + row.after), authored.length);
    return { rows, rowGrids, styledHeaders, authored, columnCount, look };
}

function parseTable(table: OoxmlXmlElement, relationships: WordRelationships, context: ParseContext, sourcePartPath = context.documentPart, location: ParseLocation = {}) {
    const tableIndex = context.tableIndex++;
    const tableAnchor = context.sourceNodes.get(table);
    const persistedTableId = getOoxmlAttribute(table, OOXML_NAMESPACE.mokrewWordIdentifiers, 'id');
    const id = stableWordNodeId('table', persistedTableId
        ?? syntheticWordStructuralId(sourcePartPath, 'table', tableAnchor?.index ?? tableIndex));
    const properties = directWordChild(table, 'tblPr');
    const grid = directWordChild(table, 'tblGrid');
    const reviewMarkers = [...wordRevisionMarkers(properties), ...wordRevisionMarkers(grid)];
    const styleId = wordAttribute(directWordChild(properties, 'tblStyle'), 'val');
    const style = styleId ? context.styles.get(styleId)?.table : undefined;
    const wholeTable = style?.conditions.get('wholeTable');
    const resolvedStyle = mergeTableStyle(style, wholeTable);
    const directTableProperties = parseTableSurface(properties);
    const inheritedTableProperties: TableProperties = { layout: 'autofit', ...resolvedStyle.table };
    const theme = context.themeFonts?.themePalette;
    const tableSurface = themedWordSurface(theme, mergeTableSurface(inheritedTableProperties, directTableProperties));
    const wrappers = new Map<OoxmlXmlElement,OoxmlXmlElement[]>();
    const registered = new Map<OoxmlXmlElement,WordControl>();
    function locate(node: OoxmlXmlElement, level: string, scope: ParseLocation) {
        const key = level === 'row' ? 'rowId' : 'cellId';
        for (const wrapper of wrappers.get(node) ?? []) {
            let control = registered.get(wrapper);
            if (!control) {
                control = registerContentControl(wrapper, context, sourcePartPath, scope, level);
                control.memberIds = [];
                registered.set(wrapper, control);
            }
            const member = scope[key];
            if (member) control.memberIds?.push(member);
            scope = { ...scope, parentContentControlId: control.contentControlId };
        }
        return scope;
    }
    const { rows, rowGrids, styledHeaders, authored, columnCount, look } =
        tableRegionGrid(table, grid, resolvedStyle, tableSurface, context.multirowHeaderStyle, wrappers);
    const columnWidths = Array.from({ length: columnCount }, (_, index) => authored[index] ?? 0);
    return {
        type: 'table' as const,
        id,
        ...optional('parentContentControlId', location.parentContentControlId),
        ...optional('sourceSpan', tableAnchor?.span),
        ...optional('caption', wordAttribute(directWordChild(properties, 'tblCaption'), 'val')),
        ...optional('description', wordAttribute(directWordChild(properties, 'tblDescription'), 'val')),
        ...(reviewMarkers.length ? { reviewMarkers } : {}),
        ...tableSurface,
        ...optional('floatingPosition', parseWordTablePosition(properties)),
        ...optional('borderDeclarations', borderDeclarations(directWordChild(properties, 'tblBorders'))),
        directTableProperties,
        inheritedTableProperties,
        columnWidths,
        look,
        lookSource: directTableProperties.look ? 'table' : inheritedTableProperties.look ? 'style' : 'absent',
        ...optional('styleId', styleId),
        rows: rows.map((row: OoxmlXmlElement, rowIndex: number) => {
            const stableRowIndex = context.rowIndex++;
            const rowAnchor = context.sourceNodes.get(row);
            const rowProperties = directWordChild(row, 'trPr');
            const exceptions = directWordChild(row, 'tblPrEx');
            const reviewMarkers = [...wordRevisionMarkers(rowProperties), ...wordRevisionMarkers(exceptions)];
            const rowExceptionProperties = themedWordSurface(theme, parseTableSurface(exceptions));
            const rowLook = rowExceptionProperties.look ?? look;
            const rowConditions = tableConditionalStyles(resolvedStyle, rowLook, rowIndex, rows.length, styledHeaders, undefined, undefined, tableSurface);
            const rowSurface = rowConditions.reduce((current, condition) => ({ ...current, ...condition.row }), { ...resolvedStyle.row });
            const shape = itemAt(rowGrids, rowIndex);
            const cells = shape.cells;
            const directRowProperties = parseTableRowSurface(rowProperties);
            let logicalColumn = shape.before;
            const rowId = stableWordNodeId('row', getOoxmlAttribute(row, OOXML_NAMESPACE.mokrewWordIdentifiers, 'id')
                ?? syntheticWordStructuralId(sourcePartPath, 'row', rowAnchor?.index ?? stableRowIndex));
            const rowLocation = locate(row, 'row', { ...location, tableId: id, rowId });
            return {
                id: rowId,
                ...optional('paraId', getOoxmlAttribute(row, OOXML_NAMESPACE.word2010, 'paraId')),
                ...optional('textId', getOoxmlAttribute(row, OOXML_NAMESPACE.word2010, 'textId')),
                ...optional('parentContentControlId', rowLocation.parentContentControlId),
                ...optional('sourceSpan', rowAnchor?.span),
                ...(reviewMarkers.length ? { reviewMarkers } : {}),
                ...rowSurface,
                ...directRowProperties,
                directRowProperties,
                inheritedRowProperties: rowSurface,
                ...(shape.before ? { gridBefore: shape.before } : {}),
                ...(shape.after ? { gridAfter: shape.after } : {}),
                ...optional('widthBefore', parseTableWidth(shape.widthBefore)),
                ...optional('widthAfter', parseTableWidth(shape.widthAfter)),
                ...(Object.keys(rowExceptionProperties).length ? { rowExceptionProperties } : {}),
                cells: cells.map((cell: OoxmlXmlElement, cellIndex: number) => {
                    const stableCellIndex = context.cellIndex++;
                    const cellAnchor = context.sourceNodes.get(cell);
                    const cellProperties = directWordChild(cell, 'tcPr');
                    const reviewMarkers = wordRevisionMarkers(cellProperties);
                    const colSpan = wordTableCellSpan(cell);
                    const gridColumnIndex = logicalColumn;
                    logicalColumn += colSpan;
                    const merge = directWordChild(cellProperties, 'vMerge');
                    const mergeValue = merge
                        ? wordAttribute(merge, 'val') === 'restart' ? 'restart' : 'continue'
                        : undefined;
                    const regions: string[] = [];
                    const cellConditions = tableConditionalStyles(resolvedStyle, rowLook, rowIndex, rows.length, styledHeaders, gridColumnIndex, columnCount, tableSurface, colSpan, regions);
                    const conditionalCell = cellConditions.reduce((current, condition) => mergeTableCellSurface(current, condition.cell), resolvedStyle.cell);
                    const margins = { ...conditionalCell?.margins, ...tableSurface.cellMargins, ...rowExceptionProperties.cellMargins };
                    const styledCell = Object.keys(margins).length ? mergeTableCellSurface(conditionalCell, { margins }) : conditionalCell;
                    const styledText = cellConditions.reduce((current, condition) => ({
                        paragraph: { ...current.paragraph, ...condition.paragraph },
                        run: { ...current.run, ...condition.run },
                    }), omitUndefined({
                        paragraph: resolvedStyle.paragraph,
                        run: resolvedStyle.run,
                    }));
                    const directCellProperties = parseTableCellSurface(cellProperties);
                    const resolvedCell = themedWordSurface(theme, mergeTableCellSurface(styledCell, directCellProperties));
                    const cellId = stableWordNodeId('cell', getOoxmlAttribute(cell, OOXML_NAMESPACE.mokrewWordIdentifiers, 'id')
                        ?? syntheticWordStructuralId(sourcePartPath, 'cell', cellAnchor?.index ?? stableCellIndex));
                    const cellLocation = locate(cell, 'cell', { ...rowLocation, cellId });
                    return {
                        id: cellId,
                        ...optional('parentContentControlId', cellLocation.parentContentControlId),
                        ...optional('sourceSpan', cellAnchor?.span),
                        ...(reviewMarkers.length ? { reviewMarkers } : {}),
                        ...resolvedCell,
                        ...optional('tableStyleBorders', styledCell?.borders && themedWordSurface(theme, styledCell).borders),
                        ...optional('borderDeclarations', borderDeclarations(directWordChild(cellProperties, 'tcBorders'))),
                        directCellProperties,
                        ...optionalField('inheritedCellProperties', styledCell),
                        styleTrace: {
                            regions,
                            lookSource: rowExceptionProperties.look ? 'row' : directTableProperties.look ? 'table'
                                : inheritedTableProperties.look ? 'style' : 'absent',
                            shadingSource: directCellProperties.shading ? 'direct'
                                : regions.findLast(region=>resolvedStyle.conditions.get(region)?.cell?.shading)
                                ?? (wholeTable?.cell?.shading ? 'wholeTable' : style?.cell?.shading ? 'style' : 'absent'),
                        },
                        gridColumnIndex,
                        blocks: parseWordBlocks(cell.children.filter(node => node !== cellProperties), relationships, context, styledText, sourcePartPath, cellLocation),
                        ...(colSpan !== undefined && colSpan > 1 ? { colSpan } : {}),
                        ...(mergeValue ? { verticalMerge: mergeValue } : {}),
                    };
                }),
            };
        }),
    };
}

function parseWordTablePosition(properties: OoxmlXmlElement | undefined) {
    const position = directWordChild(properties, 'tblpPr');
    if (!position || !position.attributes.length) return undefined;
    const h = wordAttribute(position, 'horzAnchor');
    const v = wordAttribute(position, 'vertAnchor');
    const x = twipPoints(wordAttribute(position, 'tblpX'));
    const y = twipPoints(wordAttribute(position, 'tblpY'));
    const xSpec = wordAttribute(position, 'tblpXSpec');
    const ySpec = wordAttribute(position, 'tblpYSpec');
    const distances = Object.fromEntries(['left','right','top','bottom'].flatMap(side => {
        const points = twipPoints(wordAttribute(position, side + 'FromText'));
        return points === undefined ? [] : [[side, points]];
    }));
    return {
        horizontal: { anchor: h ?? 'text', ...optional('offset', x), ...optional('align', xSpec) },
        vertical: { anchor: v ?? 'margin', ...optional('offset', y), ...optional('align', ySpec) },
        distances,
        allowOverlap: wordAttribute(directWordChild(properties, 'tblOverlap'), 'val') !== 'never',
    };
}

function parseTableSurface(properties: OoxmlXmlElement | undefined) {
    const jc = wordAttribute(directWordChild(properties, 'jc'), 'val');
    const visual = directWordChild(properties, 'bidiVisual');
    const rtl = onOffElement(visual);
    const alignment = jc === 'start' ? (rtl ? 'right' : 'left') : jc === 'end' ? (rtl ? 'left' : 'right') : jc;
    const layout = wordAttribute(directWordChild(properties, 'tblLayout'), 'type');
    return {
        ...(visual ? { bidiVisual: rtl } : {}),
        ...optional('width', parseTableWidth(directWordChild(properties, 'tblW'))),
        ...(alignment === 'left' || alignment === 'center' || alignment === 'right' ? { alignment } : {}),
        ...(layout === 'fixed' ? { layout: 'fixed' } : layout === 'autofit' ? { layout: 'autofit' } : {}),
        ...optional('indent', tableMeasurePoints(directWordChild(properties, 'tblInd'))),
        ...optional('cellSpacing', tableMeasurePoints(directWordChild(properties, 'tblCellSpacing'))),
        ...optional('shading', parseShading(directWordChild(properties, 'shd'))),
        ...optional('borders', parseTableBorders(directWordChild(properties, 'tblBorders'))),
        ...optional('rowBandSize', tableBandSize(properties, 'tblStyleRowBandSize')),
        ...optional('columnBandSize', tableBandSize(properties, 'tblStyleColBandSize')),
        ...tableLookDeclaration(directWordChild(properties, 'tblLook')),
        ...optional('borderDeclarations', borderDeclarations(directWordChild(properties, 'tblBorders'))),
        ...optional('cellMargins', parseCellMargins(directWordChild(properties, 'tblCellMar'))),
    };
}

function parseTableRowSurface(properties: OoxmlXmlElement | undefined) {
    const heightNode = directWordChild(properties, 'trHeight');
    const heightRule = wordAttribute(heightNode, 'hRule');
    const header = directWordChild(properties, 'tblHeader');
    const cantSplit = directWordChild(properties, 'cantSplit');
    return {
        ...optional('height', twipPoints(wordAttribute(heightNode, 'val'))),
        ...(heightRule === 'exact'
            ? { heightRule: 'exact' }
            : heightRule === 'atLeast'
                ? { heightRule: 'at-least' }
                : heightRule === 'auto'
                    ? { heightRule: 'auto' }
                    : {}),
        ...(header ? { repeatHeader: onOffElement(header) } : {}),
        ...(cantSplit ? { cantSplit: onOffElement(cantSplit) } : {}),
        ...optional('conditionalRegion', tableConditionalRegion(directWordChild(properties, 'cnfStyle'))),
    };
}

function parseTableCellSurface(properties: OoxmlXmlElement | undefined) {
    const verticalAlign = wordAttribute(directWordChild(properties, 'vAlign'), 'val');
    return {
        ...optional('width', parseTableWidth(directWordChild(properties, 'tcW'))),
        ...(verticalAlign && ['top', 'center', 'bottom', 'both'].includes(verticalAlign) ? { verticalAlign } : {}),
        ...optional('textDirection', wordAttribute(directWordChild(properties, 'textDirection'), 'val')),
        ...optional('shading', parseShading(directWordChild(properties, 'shd'))),
        ...optional('borders', parseTableBorders(directWordChild(properties, 'tcBorders'))),
        ...optional('margins', parseCellMargins(directWordChild(properties, 'tcMar'))),
        ...(directWordChild(properties, 'tcFitText') ? { fitText:onOffElement(directWordChild(properties, 'tcFitText')) } : {}),
        ...optional('conditionalRegion', tableConditionalRegion(directWordChild(properties, 'cnfStyle'))),
    };
}

function tableLookDeclaration(element: OoxmlXmlElement | undefined) {
    if (!element) return;
    const switches: Record<string, {authored?:string; mask?:boolean; named?:boolean; source:string; conflict:boolean}> = {};
    const raw = wordAttribute(element, 'val');
    const value = wordHex(wordAttribute(element, 'val'), 2);
    // Only Transitional admits the legacy short hex mask. 0000 is a valid
    // mask with neither noHBand nor noVBand set. A named switch wins per bit.
    const bits = element.name.namespaceUri === OOXML_NAMESPACE.wordprocessingml && value !== undefined
        ? Number.parseInt(value, 16) : undefined;
    const flag = (name: string, mask: number) => {
        const attribute = wordBoolean(wordAttribute(element, name), element.name.namespaceUri);
        const fromMask = bits === undefined ? undefined : (bits & mask) !== 0;
        const supplied = wordAttribute(element, name);
        switches[name] = {
            ...optional('authored', supplied), ...optional('mask', fromMask), ...optional('named', attribute),
            source: attribute !== undefined ? 'named' : fromMask !== undefined ? 'mask' : 'default',
            conflict: attribute !== undefined && fromMask !== undefined && attribute !== fromMask,
        };
        return attribute ?? fromMask;
    };
    const firstRow = flag('firstRow', 0x20), lastRow = flag('lastRow', 0x40);
    const firstColumn = flag('firstColumn', 0x80), lastColumn = flag('lastColumn', 0x100);
    const noHBand = flag('noHBand', 0x200), noVBand = flag('noVBand', 0x400);
    const valid = [firstRow, lastRow, firstColumn, lastColumn, noHBand, noVBand].some(option => option !== undefined);
    return {
        lookDeclaration: { ...optional('value',raw), valid, switches },
        ...(valid ? {look:{
            firstRow: firstRow ?? false, lastRow: lastRow ?? false,
            firstColumn: firstColumn ?? false, lastColumn: lastColumn ?? false,
            horizontalBanding: !noHBand, verticalBanding: !noVBand,
        }} : {}),
    };
}

function parseTableLook(element: OoxmlXmlElement | undefined) {
    return tableLookDeclaration(element)?.look;
}

export function tableBandSize(properties: OoxmlXmlElement | undefined, field: string) {
    const value = Number(wordAttribute(directWordChild(properties, field), 'val'));
    return Number.isSafeInteger(value) && value > 0 ? value : undefined;
}

// ST_Cnf order associates each named flag with its tblStylePr type.
export const tableSelectors = [
    ['firstRow', 'firstRow'], ['lastRow', 'lastRow'], ['firstColumn', 'firstCol'], ['lastColumn', 'lastCol'],
    ['oddVBand', 'band1Vert'], ['evenVBand', 'band2Vert'], ['oddHBand', 'band1Horz'], ['evenHBand', 'band2Horz'],
    ['firstRowLastColumn', 'neCell'], ['firstRowFirstColumn', 'nwCell'], ['lastRowLastColumn', 'seCell'], ['lastRowFirstColumn', 'swCell'],
] as const;

export function tableConditionalRegion(element: OoxmlXmlElement | undefined) {
    if (!element) return undefined;
    const raw = wordAttribute(element, 'val');
    const mask = element.name.namespaceUri === OOXML_NAMESPACE.wordprocessingml && /^[01]{12}$/u.test(raw ?? '') ? raw : undefined;
    const flags = Object.fromEntries(tableSelectors.flatMap(([flag], index) => {
        const value = wordBoolean(wordAttribute(element, flag), element.name.namespaceUri) ??
            (mask === undefined ? undefined : mask[index] === '1');
        return value === undefined ? [] : [[flag,value] as const];
    }));
    return { ...optional('mask', mask), flags };
}

export function tableRegionTypes(look: TableLook, rowIndex: number, rowCount: number, styledHeaders: number, cellIndex: number | undefined, cellCount: number | undefined, surface: TableProperties, span = 1, types: string[] = []) {
    const bandRowIndex = rowIndex - (look.firstRow ? styledHeaders : 0);
    if (look.horizontalBanding && bandRowIndex >= 0)
        types.push(Math.floor(bandRowIndex / (surface.rowBandSize ?? 1)) % 2 === 0 ? 'band1Horz' : 'band2Horz');
    if (cellIndex !== undefined && cellCount !== undefined) {
        const bandColumnIndex = cellIndex - (look.firstColumn ? 1 : 0);
        if (look.verticalBanding && bandColumnIndex >= 0)
            types.push(Math.floor(bandColumnIndex / (surface.columnBandSize ?? 1)) % 2 === 0 ? 'band1Vert' : 'band2Vert');
        if (look.firstColumn && cellIndex === 0)
            types.push('firstCol');
        if (look.lastColumn && cellIndex + span === cellCount)
            types.push('lastCol');
    }
    if (look.firstRow && rowIndex < styledHeaders)
        types.push('firstRow');
    if (look.lastRow && rowIndex === rowCount - 1)
        types.push('lastRow');
    if (look.firstRow && look.firstColumn && cellIndex === 0 && rowIndex === 0)
        types.push('nwCell');
    if (look.firstRow && look.lastColumn && cellIndex !== undefined && cellCount !== undefined && cellIndex + span === cellCount && rowIndex === 0)
        types.push('neCell');
    if (look.lastRow && look.firstColumn && cellIndex === 0 && rowIndex === rowCount - 1)
        types.push('swCell');
    if (look.lastRow && look.lastColumn && cellIndex !== undefined && cellCount !== undefined && cellIndex + span === cellCount && rowIndex === rowCount - 1)
        types.push('seCell');
    return types;
}

function tableConditionalStyles(style: TableStyle, look: TableLook, rowIndex: number, rowCount: number, styledHeaders: number, cellIndex: number | undefined, cellCount: number | undefined, surface = style.table, span = 1, types: string[] = []) {
    tableRegionTypes(look, rowIndex, rowCount, styledHeaders, cellIndex, cellCount, surface, span, types);
    return types.flatMap((type) => {
        const condition = style.conditions.get(type);
        return condition ? [condition] : [];
    });
}
export { parseInlineNodes, parseOfficeMathElement, parseRun, wordDynamicBlockKind, parseWordPositionalTab, parseWordRuby, parseRunImages, parseWordInkContent, parseInkElement, parseInkTraceSamples, inkTracePoints, xmlId, finiteNumber, parseTable, parseTableSurface, parseTableRowSurface, parseTableCellSurface, parseTableLook, tableConditionalStyles };
