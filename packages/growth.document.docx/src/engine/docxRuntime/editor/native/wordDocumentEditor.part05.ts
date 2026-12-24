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
import { isList, itemAt } from '@mokrew/contracts/field-values';
import type { NumberingLevel } from '../../wordTypes.js';
import type {
  WordAstContext, WordListDefinitionEdit, WordMathAstExpressionEdit, WordParagraphFormatEdit,
  WordPartChanges, WordTabStopEdit, WordTextRunEdit,
} from '../../wordTypes.js';
import type { OoxmlXmlDocument, OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { nativeParagraphName, wordAttributePrefix } from './wordAttributeNames.js';
import { nativeWordIdentifier } from '../../wordIdentifiers.js';
import { extendedSymbol } from '../../wordExtendedSymbol.js';
import { wordPicture } from './wordDrawingFrame.js';
import { newWordPart, wordNodes } from '../../ast/wordNodes.js';
import { patchWordParagraphBorders, patchWordParagraphDirection } from './paragraphSurface.js';
import * as path from 'node:path';
import { OOXML_NAMESPACE, childOoxmlElements, findOoxmlElements, getOoxmlAttribute, ooxmlName } from '@mokrew/document/opc/ooxml/index';
import { wordNamespaces } from './wordDocumentEditor.part01.js';
import { splitWordNodeAtOffset } from './wordDocumentEditor.part02.js';
import { wordSymbolCharacter, cloneWordElement, cloneOoxmlNode, wordVisibleTextLength, isMathRoot, isMathTextElement } from './wordDocumentEditor.part03.js';
import { wordPropertyRevisionKind, wordParagraphs, paragraphId, wordDynamicBlockKindFromElementName } from './wordDocumentEditor.part04.js';
import { importWordMathAstNode, validatedWordHyperlink, createRun, patchWordShading, insertWordPropertyChild } from './wordDocumentEditor.part06.js';
import { ensurePartRelationship, relationshipTargetById, removePartRelationship, ensureContentTypeOverride,
  ensureImageContentType, patchValChild, patchToggleChild, patchNumericProperty, ensureWordChild, directWordChild,
  removeDirectWordChild, wordElement, wordValElement, wordAttribute, attribute, wordRelationshipNamespace,
  ensureIgnorableNamespace, ensureNamespace, isWord, removeNode, visit, decodeImage, sanitizeImageName,
  uniquePartPath, randomWordId, pointUpdate, positiveDimension } from './wordDocumentEditor.part09.js';

function repositionWordProtectedZeroWidthRuns(context: WordAstContext, paragraph: OoxmlXmlElement, runs: readonly WordTextRunEdit[], protectedRuns: readonly WordTextRunEdit[]): void {
    if (protectedRuns.length === 0)
        return;
    paragraph.children = paragraph.children.flatMap((node) => {
        const stripped = stripWordProtectedZeroWidthRuns(context, node);
        return stripped ? [stripped] : [];
    });
    const anchors: Array<{ offset: number; run: WordTextRunEdit }> = [];
    let offset = 0;
    for (const run of runs) {
        if (run.noteReference || run.storyReferenceMark || run.noteSeparatorMark || run.lastRenderedPageBreak) {
            anchors.push({ offset, run });
        }
        else
            offset += run.text.length;
    }
    const assembled: OoxmlXmlNode[] = [];
    let remaining = paragraph.children;
    let previousOffset = 0;
    for (const anchor of anchors) {
        const split = splitWordCurrentNodesAtOffset(context, remaining, anchor.offset - previousOffset);
        assembled.push(...split.before, createEditableRunNode(context, anchor.run));
        remaining = split.after;
        previousOffset = anchor.offset;
    }
    paragraph.children = [...assembled, ...remaining];
}

function stripWordProtectedZeroWidthRuns(context: WordAstContext, node: OoxmlXmlNode): OoxmlXmlNode | undefined {
    if (node.kind !== 'element')
        return node;
    if (wordNamespaces.has(node.name.namespaceUri)
        && (node.name.localName === 'footnoteReference'
            || node.name.localName === 'endnoteReference'
            || node.name.localName === 'annotationRef'
            || node.name.localName === 'footnoteRef'
            || node.name.localName === 'endnoteRef'
            || node.name.localName === 'separator'
            || node.name.localName === 'continuationSeparator'
            || node.name.localName === 'lastRenderedPageBreak')) {
        return undefined;
    }
    node.children = node.children.flatMap((child) => {
        const stripped = stripWordProtectedZeroWidthRuns(context, child);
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

function splitWordCurrentNodesAtOffset(context: WordAstContext, nodes: readonly OoxmlXmlNode[], offset: number): Readonly<{ before: OoxmlXmlNode[]; after: OoxmlXmlNode[] }> {
    const before: OoxmlXmlNode[] = [];
    const after: OoxmlXmlNode[] = [];
    let remaining = offset;
    let boundaryReached = false;
    for (const node of nodes) {
        const length = wordCurrentTextLength(node);
        if (boundaryReached) {
            after.push(node);
        }
        else if (length === 0) {
            before.push(node);
        }
        else if (remaining === 0) {
            boundaryReached = true;
            after.push(node);
        }
        else if (remaining >= length) {
            before.push(node);
            remaining -= length;
        }
        else {
            const split = splitWordNodeAtOffset(context, node, remaining);
            if (split.before)
                before.push(split.before);
            if (split.after)
                after.push(split.after);
            boundaryReached = true;
            remaining = 0;
        }
    }
    if (remaining !== 0)
        throw new Error('DOCX note reference position exceeds current paragraph text');
    return { before, after };
}

function wordCurrentTextLength(node: OoxmlXmlNode): number {
    if (node.kind === 'element' && (isWord(node, 'del') || isWord(node, 'moveFrom')))
        return 0;
    return wordVisibleTextLength(node);
}

function commonTextAffixes(oldText: string, newText: string): Readonly<{ prefix: number; suffix: number }> {
    let prefix = 0;
    while (prefix < oldText.length && prefix < newText.length && oldText[prefix] === newText[prefix])
        prefix += 1;
    if (prefix > 0 && isLowSurrogate(oldText.charCodeAt(prefix)))
        prefix -= 1;
    let suffix = 0;
    while (suffix < oldText.length - prefix
        && suffix < newText.length - prefix
        && oldText[oldText.length - suffix - 1] === newText[newText.length - suffix - 1])
        suffix += 1;
    if (suffix > 0 && isHighSurrogate(oldText.charCodeAt(oldText.length - suffix - 1)))
        suffix -= 1;
    return { prefix, suffix };
}

function isLowSurrogate(value: number): boolean {
    return value >= 0xDC00 && value <= 0xDFFF;
}

function isHighSurrogate(value: number): boolean {
    return value >= 0xD800 && value <= 0xDBFF;
}

function sliceWordTextRunEdits(runs: readonly WordTextRunEdit[], start: number, end: number): WordTextRunEdit[] {
    if (start >= end)
        return [];
    const output: WordTextRunEdit[] = [];
    let cursor = 0;
    for (const run of runs) {
        const runStart = cursor;
        const runEnd = cursor + run.text.length;
        cursor = runEnd;
        const sliceStart = Math.max(start, runStart);
        const sliceEnd = Math.min(end, runEnd);
        if (sliceStart >= sliceEnd)
            continue;
        output.push({ ...run, text: run.text.slice(sliceStart - runStart, sliceEnd - runStart) });
    }
    return output;
}

function wordVisibleTextValue(node: OoxmlXmlNode): string {
    if (node.kind === 'element' && (isWord(node,'pPr') || isWord(node,'rPr'))) return '';
    if (node.kind === 'text' || node.kind === 'cdata')
        return '';
    if (node.kind !== 'element')
        return '';
    if (isWord(node, 't') || isWord(node, 'delText') || isMathTextElement(node)) {
        return node.children.map((child) => child.kind === 'text' || child.kind === 'cdata' ? child.value : '').join('');
    }
    if (isWord(node, 'ruby')) {
        const base = childOoxmlElements(node).find((child) => isWord(child, 'rubyBase'));
        return base ? wordVisibleTextValue(base) : '';
    }
    if (isWord(node, 'tab') || isWord(node, 'ptab'))
        return '\t';
    if (isWord(node, 'br') || isWord(node, 'cr'))
        return '\n';
    if (isWord(node, 'noBreakHyphen'))
        return '\u2011';
    if (isWord(node, 'softHyphen'))
        return '\u00AD';
    if (wordDynamicBlockKindFromElementName(node.name.localName)
        && wordNamespaces.has(node.name.namespaceUri))
        return '\uFFFC';
    const extended=extendedSymbol(node);
    if (extended) return extended.character;
    if (isWord(node, 'sym'))
        return wordSymbolCharacter(getOoxmlAttribute(node, node.name.namespaceUri, 'char'));
    if (isWord(node, 'commentReference'))
        return '';
    return node.children.map(wordVisibleTextValue).join('');
}

function revisionRuns(nodes: readonly OoxmlXmlNode[]): OoxmlXmlElement[] {
    return nodes.flatMap((node) => {
        if (node.kind !== 'element')
            return [];
        if (wordNamespaces.has(node.name.namespaceUri) && node.name.localName === 'r') {
            return [cloneOoxmlNode(node)];
        }
        return findOoxmlElements(node, node.name.namespaceUri, 'r')
            .filter((run) => wordNamespaces.has(run.name.namespaceUri))
            .map((run) => cloneOoxmlNode(run));
    });
}

function deletedWordRun(context: WordAstContext, run: OoxmlXmlElement): OoxmlXmlElement {
    const convert = (node: OoxmlXmlElement): OoxmlXmlElement => {
        const localName = isWord(node, 't')
            ? 'delText'
            : isWord(node, 'instrText')
                ? 'delInstrText'
                : node.name.localName;
        return {
            kind: 'element',
            name: localName === node.name.localName
                ? node.name
                : ooxmlName(node.name.prefix || context.wordPrefix, localName, context.wordNamespace),
            attributes: node.attributes.map(({ name, value }) => ({ name, value })),
            children: node.children.map(child => child.kind === 'element' ? convert(child) : { ...child }),
        };
    };
    return convert(run);
}

function usedWordRevisionIds(context: WordAstContext): Set<string> {
    const ids = new Set<string>();
    for (const name of [
        'ins', 'del', 'moveFrom', 'moveTo',
        'moveFromRangeStart', 'moveFromRangeEnd', 'moveToRangeStart', 'moveToRangeEnd',
        'pPrChange', 'rPrChange', 'tblPrChange', 'trPrChange', 'tcPrChange',
    ]) {
        for (const revision of findOoxmlElements(context.document, context.wordNamespace, name)) {
            const id = getOoxmlAttribute(revision, context.wordNamespace, 'id');
            if (id)
                ids.add(id);
        }
    }
    return ids;
}

function wordRevisionElement(context: WordAstContext, kind: 'ins' | 'del', id: string, author: string, date: string, children: readonly OoxmlXmlNode[]): OoxmlXmlElement {
    return wordElement(context, kind, [
        wordAttribute(context, 'id', id),
        wordAttribute(context, 'author', author),
        wordAttribute(context, 'date', date),
    ], [...children]);
}

function validatedRevisionMetadata(metadata: Readonly<{ author?: string; date?: string }>): Readonly<{ author: string; date: string }> {
    const author = (metadata.author ?? 'mokrew').trim();
    if (!author || author.length > 255) {
        throw new TypeError('DOCX revision author must contain between 1 and 255 characters');
    }
    const date = metadata.date;
    if (typeof date !== 'string' || !date.trim() || Number.isNaN(Date.parse(date))) {
        throw new TypeError('DOCX revision date must be an ISO-compatible date');
    }
    return { author, date };
}

function isEditableTextContainer(node: OoxmlXmlNode): boolean {
    if (node.kind !== 'element')
        return node.kind === 'text' && node.value.trim().length > 0;
    if (isMathRoot(node))
        return true;
    if (!wordNamespaces.has(node.name.namespaceUri))
        return false;
    if (node.name.localName === 'r')
        return !containsProtectedRunContent(node);
    if (node.name.localName === 'hyperlink')
        return !containsProtectedRunContent(node);
    return false;
}

function containsProtectedRunContent(element: OoxmlXmlElement): boolean {
    const protectedNames = new Set([
        'fldChar', 'instrText', 'drawing', 'object', 'pict', 'commentReference',
        'footnoteReference', 'endnoteReference', 'annotationRef', 'footnoteRef', 'endnoteRef', 'separator',
        'continuationSeparator', 'dayShort', 'dayLong', 'monthShort', 'monthLong',
        'yearShort', 'yearLong', 'pgNum', 'lastRenderedPageBreak',
    ]);
    let found = false;
    visit(element, (child) => {
        if (wordNamespaces.has(child.name.namespaceUri) && protectedNames.has(child.name.localName))
            found = true;
    });
    return found;
}

function patchParagraphFormat(context: WordAstContext, paragraph: OoxmlXmlElement, format: WordParagraphFormatEdit): void {
    const properties = ensureWordChild(context, paragraph, 'pPr', 0);
    const effectiveLineRule = format.lineRule === null
        ? null
        : format.lineRule ?? (format.lineSpacing === null ? null : format.lineSpacing === undefined ? undefined : 'auto');
    if (format.styleId !== undefined && format.styleId !== null && !directWordChild(properties, 'pStyle')) {
        insertWordPropertyChild(context, properties, wordValElement(context, 'pStyle', format.styleId));
    } else {
        patchValChild(context, properties, 'pStyle', format.styleId);
    }
    if (format.outlineLevel !== undefined) {
        if (!Number.isInteger(format.outlineLevel) || format.outlineLevel < 0 || format.outlineLevel > 9) throw new Error('Invalid Word outline level');
        patchValChild(context, properties, 'outlineLvl', String(format.outlineLevel));
    }
    patchValChild(context, properties, 'jc', format.alignment === 'justify' ? 'both' : format.alignment);
    const relative=(value: number | undefined,reset: boolean,signed=false)=>{
        if (value===undefined) return reset?null:undefined;
        if (value===null) return null;
        if (!Number.isFinite(value)||value<(signed?-1584:0)||value>1584) throw new Error('Invalid relative paragraph measurement');
        return String(Math.round(value*100));
    };
    const auto = (value: boolean | null | undefined, manual: number | undefined) => {
        if (value === undefined) return manual !== undefined ? '0' : undefined;
        if (value === null) return null;
        if (typeof value !== 'boolean') throw new Error('Invalid automatic paragraph spacing');
        return value ? '1' : '0';
    };
    patchToggleChild(context, properties, 'contextualSpacing', format.contextualSpacing);
    patchNumericProperty(context, properties, 'spacing', {
        beforeAutospacing:auto(format.spaceBeforeAuto,format.spaceBefore ?? format.spaceBeforeLines),
        afterAutospacing:auto(format.spaceAfterAuto,format.spaceAfter ?? format.spaceAfterLines),
        beforeLines:relative(format.spaceBeforeLines,format.spaceBefore!==undefined),
        afterLines:relative(format.spaceAfterLines,format.spaceAfter!==undefined),
        before: pointUpdate(format.spaceBefore),
        after: pointUpdate(format.spaceAfter),
        line: format.lineSpacing === null
            ? null
            : format.lineSpacing === undefined
                ? undefined
                : String(Math.round(format.lineSpacing * (effectiveLineRule === 'exact' || effectiveLineRule === 'atLeast' ? 20 : 240))),
        lineRule: effectiveLineRule,
    });
    patchNumericProperty(context, properties, 'ind', {
        start: pointUpdate(format.startIndent),
        end: pointUpdate(format.endIndent),
        left: pointUpdate(format.leftIndent),
        right: pointUpdate(format.rightIndent),
        firstLine: pointUpdate(typeof format.hangingIndent === 'number' ? null : format.firstLineIndent),
        hanging: pointUpdate(typeof format.firstLineIndent === 'number' ? null : format.hangingIndent),
        leftChars: relative(format.leftChars,format.leftIndent!==undefined,true),
        rightChars: relative(format.rightChars,format.rightIndent!==undefined,true),
        startChars: relative(format.startChars,format.startIndent!==undefined,true),
        endChars: relative(format.endChars,format.endIndent!==undefined,true),
        firstLineChars: relative(format.firstLineChars,format.firstLineIndent!==undefined||format.hangingIndent!==undefined),
        hangingChars: relative(format.hangingChars,format.firstLineIndent!==undefined||format.hangingIndent!==undefined),
    });
    patchToggleChild(context, properties, 'keepNext', format.keepWithNext);
    patchToggleChild(context, properties, 'keepLines', format.keepLines);
    patchToggleChild(context, properties, 'widowControl', format.widowControl);
    patchToggleChild(context, properties, 'pageBreakBefore', format.pageBreakBefore);
    patchWordParagraphDirection(context, properties, format.bidi);
    patchValChild(context, properties, 'textDirection', format.textDirection);
    if (format.textAlignment !== undefined && format.textAlignment !== null &&
        !['auto','top','center','baseline','bottom'].includes(format.textAlignment)) throw new Error('Invalid paragraph text alignment');
    patchValChild(context, properties, 'textAlignment', format.textAlignment);
    patchToggleChild(context, properties, 'suppressLineNumbers', format.suppressLineNumbers);
    patchToggleChild(context, properties, 'kinsoku', format.kinsoku);
    patchToggleChild(context, properties, 'suppressAutoHyphens', format.suppressAutoHyphens);
    patchToggleChild(context, properties, 'wordWrap', format.wordWrap == null ? format.wordWrap : !format.wordWrap);
    patchToggleChild(context, properties, 'overflowPunct', format.overflowPunctuation);
    patchToggleChild(context, properties, 'topLinePunct', format.topLinePunctuation);
    patchToggleChild(context, properties, 'autoSpaceDE', format.autoSpaceEastAsianLatin);
    patchToggleChild(context, properties, 'autoSpaceDN', format.autoSpaceEastAsianNumber);
    patchToggleChild(context, properties, 'snapToGrid', format.snapToGrid);
    patchToggleChild(context, properties, 'adjustRightInd', format.adjustRightIndent);
    patchWordParagraphBorders(context, properties, format.borders);
    patchWordShading(context, properties, format.shading);
    patchTabStops(context, properties, format.tabStops);
    if (format.listType !== undefined) {
        removeDirectWordChild(properties, 'numPr');
        if (format.listType !== 'none') {
            const numPr = wordElement(context, 'numPr');
            numPr.children.push(wordValElement(context, 'ilvl', String(Math.max(0, Math.min(8, Math.trunc(format.numberingLevel ?? 0))))), wordValElement(context, 'numId', requireParagraphListNumberingId(context, format)));
            properties.children.push(numPr);
        }
    }
    if (properties.children.length === 0 && properties.attributes.length === 0)
        removeNode(paragraph, properties);
}

function patchTabStops(context: WordAstContext, properties: OoxmlXmlElement, tabStops: readonly WordTabStopEdit[] | null | undefined): void {
    if (tabStops === undefined)
        return;
    removeDirectWordChild(properties, 'tabs');
    if (tabStops === null) return;
    if (!isList(tabStops) || tabStops.length > 1_000) throw new TypeError('DOCX tab stops must be an array of at most 1000 positions');
    if (!tabStops.length) return;
    const alignments = new Set(['left', 'start', 'center', 'right', 'end', 'decimal', 'bar', 'num', 'clear']);
    const leaders = new Set(['none', 'dot', 'hyphen', 'underscore', 'heavy', 'middleDot']);
    const positions = new Set<number>();
    const tabs = wordElement(context, 'tabs');
    const sorted: WordTabStopEdit[] = [...tabStops];
    for (const stop of sorted.sort((left, right) => left.position - right.position)) {
        const position = Math.round(stop?.position * 20);
        if (!Number.isFinite(stop?.position) || Math.abs(position) > 31680 || positions.has(position)
            || !alignments.has(stop.alignment) || stop.leader !== undefined && !leaders.has(stop.leader)) {
            throw new TypeError('DOCX tab stops require a unique valid position, alignment and leader');
        }
        positions.add(position);
        const strictAlign = stop.alignment === 'left' ? 'start' : stop.alignment === 'right' ? 'end' : stop.alignment;
        tabs.children.push(wordElement(context, 'tab', [
            wordAttribute(context, 'val', context.wordNamespace === OOXML_NAMESPACE.strictWordprocessingml ? strictAlign : stop.alignment),
            wordAttribute(context, 'pos', String(position)),
            ...(stop.leader && stop.leader !== 'none'
                ? [wordAttribute(context, 'leader', stop.leader)]
                : []),
        ]));
    }
    insertWordPropertyChild(context, properties, tabs);
}

function patchTrackedParagraphFormat(context: WordAstContext, paragraph: OoxmlXmlElement, format: WordParagraphFormatEdit, metadata: Readonly<{ author?: string; date?: string }>): void {
    const existing = paragraph.children.find((node): node is OoxmlXmlElement => node.kind === 'element' && isWord(node, 'pPr'));
    if (existing && childOoxmlElements(existing).some((node) => isWord(node, 'pPrChange'))) {
        throw new Error('DOCX paragraph contains an unresolved paragraph format revision');
    }
    const snapshot = existing
        ? cloneWordElement(existing, existing.children.map(cloneOoxmlNode))
        : wordElement(context, 'pPr');
    const before = wordPropertyState(snapshot);
    patchParagraphFormat(context, paragraph, format);
    const properties = paragraph.children.find((node): node is OoxmlXmlElement => node.kind === 'element' && isWord(node, 'pPr'));
    const after = wordPropertyState(properties);
    if (before === after)
        return;
    const target = properties ?? ensureWordChild(context, paragraph, 'pPr', 0);
    const { author, date } = validatedRevisionMetadata(metadata);
    const ids = usedWordRevisionIds(context);
    target.children.push(wordElement(context, 'pPrChange', [
        wordAttribute(context, 'id', nextNumericId(ids, 0)),
        wordAttribute(context, 'author', author),
        wordAttribute(context, 'date', date),
    ], [snapshot]));
}

function wordPropertyState(properties: OoxmlXmlElement | undefined): string {
    if (!properties)
        return '{"attributes":[],"children":[]}';
    return JSON.stringify({
        attributes: properties.attributes,
        children: properties.children.filter((node) => !(node.kind === 'element'
            && wordPropertyRevisionKind(node) !== undefined)),
    });
}

function requireListNumberingId(context: WordAstContext, type: Exclude<WordParagraphFormatEdit['listType'], undefined | 'none'>): string {
    const id = context.listNumberingIds?.[type];
    if (!id)
        throw new Error(`DOCX ${type} numbering infrastructure is unavailable`);
    return id;
}

function requireParagraphListNumberingId(context: WordAstContext, format: WordParagraphFormatEdit): string {
    if (format.listType === 'none' || format.listType === undefined) {
        throw new TypeError('DOCX list numbering requires a bullet or number list type');
    }
    if (!format.listDefinition)
        return requireListNumberingId(context, format.listType);
    if ((format.listDefinition.kind === 'number' && format.listType !== 'number')
        || (format.listDefinition.kind !== 'number' && format.listType !== 'bullet')) {
        throw new TypeError('DOCX list definition kind does not match its paragraph list type');
    }
    return ensureWordCustomListDefinition(context, format.listDefinition, Math.max(0, Math.min(8, Math.trunc(format.numberingLevel ?? 0))));
}

function ensureWordListDefinitions(documentPartPath: string, context: WordAstContext): Readonly<{ bullet: string; number: string }> {
    const wordDirectory = path.posix.dirname(documentPartPath);
    const partChanges = context.partChanges;
    const conventional = path.posix.join(wordDirectory, 'numbering.xml');
    const related = partChanges.definitionPart('numbering', conventional);
    const numberingPath = related ?? conventional;
    const numberingDocument = openWordNumberingDraft(context, numberingPath);
    const root = numberingDocument.children.find((node): node is OoxmlXmlElement => node.kind === 'element' && node.name.localName === 'numbering');
    if (!root)
        throw new Error(`DOCX numbering root is missing: ${numberingPath}`);
    const usedAbstractIds = new Set(childOoxmlElements(root)
        .filter((element) => element.name.localName === 'abstractNum')
        .map((element) => getOoxmlAttribute(element, context.wordNamespace, 'abstractNumId'))
        .filter((value) => Boolean(value)));
    const usedNumberingIds = new Set(childOoxmlElements(root)
        .filter((element) => element.name.localName === 'num')
        .map((element) => getOoxmlAttribute(element, context.wordNamespace, 'numId'))
        .filter((value) => Boolean(value)));
    const ensure = (format: 'bullet' | 'number', preferred: number) => {
        const existing = findCompatibleNumbering(root, context.wordNamespace, format);
        if (existing)
            return existing;
        const abstractId = nextNumericId(usedAbstractIds, preferred);
        usedAbstractIds.add(abstractId);
        const numId = nextNumericId(usedNumberingIds, preferred);
        usedNumberingIds.add(numId);
        insertWordNumberingChild(root, createListAbstract(context, abstractId, format), 'num', 'numIdMac');
        insertWordNumberingChild(root, wordElement(context, 'num', [wordAttribute(context, 'numId', numId)], [
            wordValElement(context, 'abstractNumId', abstractId),
        ]), 'numIdMac');
        return numId;
    };
    const ids = Object.freeze({
        bullet: ensure('bullet', 9001),
        number: ensure('number', 9002),
    });
    partChanges.write(numberingPath, numberingDocument);
    if (!related) ensurePartRelationship(partChanges, documentPartPath, context.wordNamespace === OOXML_NAMESPACE.strictWordprocessingml
        ? 'http://purl.oclc.org/ooxml/officeDocument/relationships/numbering'
        : 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering', path.posix.relative(wordDirectory, numberingPath), undefined);
    ensureContentTypeOverride(partChanges, `/${numberingPath}`, 'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml');
    return ids;
}

function ensureWordCustomListDefinition(context: WordAstContext, definition: WordListDefinitionEdit, levelIndex: number): string {
    validateWordListDefinition(definition);
    const wordDirectory = path.posix.dirname(context.partPath);
    const partChanges = context.partChanges;
    const conventional = path.posix.join(wordDirectory, 'numbering.xml');
    const related = partChanges.definitionPart('numbering', conventional);
    const numberingPath = related ?? conventional;
    const numberingDocument = openWordNumberingDraft(context, numberingPath);
    const root = numberingDocument.children.find((node): node is OoxmlXmlElement => node.kind === 'element' && node.name.localName === 'numbering');
    if (!root)
        throw new Error(`DOCX numbering root is missing: ${numberingPath}`);
    const existing = definition.kind === 'picture'
        ? undefined
        : findMatchingListDefinition(root, context.wordNamespace, definition, levelIndex);
    if (existing)
        return existing;
    const usedAbstractIds = new Set(childOoxmlElements(root)
        .filter(({ name }) => name.localName === 'abstractNum')
        .map((element) => getOoxmlAttribute(element, context.wordNamespace, 'abstractNumId'))
        .filter((value) => Boolean(value)));
    const usedNumberingIds = new Set(childOoxmlElements(root)
        .filter(({ name }) => name.localName === 'num')
        .map((element) => getOoxmlAttribute(element, context.wordNamespace, 'numId'))
        .filter((value) => Boolean(value)));
    const abstractId = nextNumericId(usedAbstractIds, 9100);
    const numId = nextNumericId(usedNumberingIds, 9100);
    let pictureId: string | undefined;
    if (definition.kind === 'picture') {
        pictureId = addNumberingPictureBullet(context, root, numberingPath, definition.picture);
    }
    const abstract = wordElement(context, 'abstractNum', [
        wordAttribute(context, 'abstractNumId', abstractId),
    ], [wordValElement(context, 'multiLevelType', 'hybridMultilevel')]);
    const level = wordElement(context, 'lvl', [
        wordAttribute(context, 'ilvl', String(levelIndex)),
    ]);
    const numberFormat = definition.kind === 'picture'
        ? 'bullet'
        : definition.numberFormat ?? (definition.kind === 'bullet' ? 'bullet' : 'decimal');
    const formatElement = wordElement(context, 'numFmt', [
        wordAttribute(context, 'val', numberFormat),
        ...(definition.kind !== 'picture' && definition.customNumberFormat
            ? [wordAttribute(context, 'format', definition.customNumberFormat)]
            : []),
    ]);
    const defaultText = definition.kind === 'picture'
        ? 'X'
        : definition.kind === 'bullet' ? '•' : `%${levelIndex + 1}.`;
    level.children.push(wordValElement(context, 'start', String(definition.kind === 'picture' ? 1 : definition.start ?? 1)), formatElement,
        ...(definition.kind !== 'picture' && definition.restartAfterLevel !== undefined
        ? [wordValElement(context, 'lvlRestart', definition.restartAfterLevel === null ? '0' : String(definition.restartAfterLevel + 1))]
        : []), wordValElement(context, 'lvlText', definition.levelText ?? defaultText), ...(pictureId ? [wordValElement(context, 'lvlPicBulletId', pictureId)] : []),
        wordValElement(context, 'lvlJc', 'left'), wordElement(context, 'pPr', [], [
        wordElement(context, 'tabs', [], [wordElement(context, 'tab', [
                wordAttribute(context, 'val', 'num'),
                wordAttribute(context, 'pos', String(720 * (levelIndex + 1))),
            ])]),
        wordElement(context, 'ind', [
            wordAttribute(context, 'left', String(720 * (levelIndex + 1))),
            wordAttribute(context, 'hanging', '360'),
        ]),
    ]));
    abstract.children.push(level);
    insertWordNumberingChild(root, abstract, 'num', 'numIdMac');
    insertWordNumberingChild(root, wordElement(context, 'num', [wordAttribute(context, 'numId', numId)], [
        wordValElement(context, 'abstractNumId', abstractId),
    ]), 'numIdMac');
    partChanges.write(numberingPath, numberingDocument);
    if (!related) ensurePartRelationship(partChanges, context.partPath, context.wordNamespace === OOXML_NAMESPACE.strictWordprocessingml
        ? 'http://purl.oclc.org/ooxml/officeDocument/relationships/numbering'
        : 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering', path.posix.relative(wordDirectory, numberingPath), undefined);
    ensureContentTypeOverride(partChanges, `/${numberingPath}`, 'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml');
    return numId;
}

function openWordNumberingDraft({ partChanges, wordNamespace }: WordAstContext, path: string): OoxmlXmlDocument {
    return partChanges.has(path) ? partChanges.read(path) : newWordPart(wordNamespace, 'numbering');
}

function insertWordNumberingChild(root: OoxmlXmlElement, child: OoxmlXmlElement, ...following: string[]) {
    const index = root.children.findIndex(node => node.kind === 'element' && following.includes(node.name.localName));
    root.children.splice(index < 0 ? root.children.length : index, 0, child);
}

function validateWordListDefinition(definition: WordListDefinitionEdit): void {
    if (definition.levelText !== undefined && definition.levelText.length > 256) {
        throw new TypeError('DOCX list level text exceeds 256 characters');
    }
    if (definition.kind === 'picture')
        return;
    if (definition.numberFormat !== undefined && (!definition.numberFormat || definition.numberFormat.length > 128)) {
        throw new TypeError('DOCX numbering format must contain between 1 and 128 characters');
    }
    if (definition.customNumberFormat !== undefined && (!definition.customNumberFormat || definition.customNumberFormat.length > 4_096)) {
        throw new TypeError('DOCX custom numbering format must contain between 1 and 4096 characters');
    }
    if (definition.numberFormat === 'custom' && !definition.customNumberFormat) {
        throw new TypeError('DOCX custom numbering requires a format sequence');
    }
    if (definition.customNumberFormat && definition.numberFormat !== 'custom') {
        throw new TypeError('DOCX custom numbering sequence requires numberFormat custom');
    }
    if (definition.start !== undefined && (!Number.isSafeInteger(definition.start) || definition.start < 0)) {
        throw new TypeError('DOCX list start must be a non-negative integer');
    }
    if (definition.restartAfterLevel !== undefined && definition.restartAfterLevel !== null && (!Number.isSafeInteger(definition.restartAfterLevel)
        || definition.restartAfterLevel < 0
        || definition.restartAfterLevel > 8)) {
        throw new TypeError('DOCX list restart level must be null or an integer from 0 to 8');
    }
}

function findMatchingListDefinition(root: OoxmlXmlElement, wordNamespace: string, definition: Exclude<WordListDefinitionEdit, { kind: 'picture' }>, levelIndex: number): string | undefined {
    const expectedFormat = definition.numberFormat ?? (definition.kind === 'bullet' ? 'bullet' : 'decimal');
    const expectedText = definition.levelText ?? (definition.kind === 'bullet' ? '•' : `%${levelIndex + 1}.`);
    const abstracts = new Map(childOoxmlElements(root)
        .filter(({ name }) => name.localName === 'abstractNum')
        .flatMap((abstract) => {
        const id = getOoxmlAttribute(abstract, wordNamespace, 'abstractNumId');
        return id ? [[id, abstract]] : [];
    }));
    for (const num of childOoxmlElements(root).filter(({ name }) => name.localName === 'num')) {
        const id = getOoxmlAttribute(num, wordNamespace, 'numId');
        const abstractId = getOoxmlAttribute(childOoxmlElements(num).find(({ name }) => name.localName === 'abstractNumId'), wordNamespace, 'val');
        const abstract = abstractId ? abstracts.get(abstractId) : undefined;
        const level = abstract
            ? childOoxmlElements(abstract)
                .find((candidate) => getOoxmlAttribute(candidate, wordNamespace, 'ilvl') === String(levelIndex))
            : undefined;
        const numFmt = level && childOoxmlElements(level)
            .find(({ name }) => name.localName === 'numFmt');
        const levelText = level && childOoxmlElements(level)
            .find(({ name }) => name.localName === 'lvlText');
        if (id
            && getOoxmlAttribute(numFmt, wordNamespace, 'val') === expectedFormat
            && getOoxmlAttribute(numFmt, wordNamespace, 'format') === definition.customNumberFormat
            && getOoxmlAttribute(levelText, wordNamespace, 'val') === expectedText)
            return id;
    }
    return undefined;
}

function addNumberingPictureBullet(context: WordAstContext, root: OoxmlXmlElement, numberingPath: string, picture: Extract<WordListDefinitionEdit, { kind: 'picture' }>['picture']): string {
    const bytes = decodeImage(picture.base64);
    const extension = picture.mimeType === 'image/png' ? 'png' : picture.mimeType === 'image/jpeg' ? 'jpg' : 'gif';
    const requestedName = sanitizeImageName(picture.fileName, extension);
    const mediaDirectory = path.posix.join(path.posix.dirname(numberingPath), 'media');
    const partPath = uniquePartPath(context.entries, mediaDirectory, requestedName);
    context.entries.set(partPath, bytes);
    ensureImageContentType(context.partChanges, extension, picture.mimeType, partPath);
    const relationshipId = ensurePartRelationship(context.partChanges, numberingPath, context.wordNamespace === OOXML_NAMESPACE.strictWordprocessingml
        ? 'http://purl.oclc.org/ooxml/officeDocument/relationships/image'
        : 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image', path.posix.relative(path.posix.dirname(numberingPath), partPath), undefined);
    const strict = context.wordNamespace === OOXML_NAMESPACE.strictWordprocessingml;
    const relationshipNamespace = strict
        ? OOXML_NAMESPACE.strictRelationshipAttributes
        : OOXML_NAMESPACE.relationshipAttributes;
    ensureNamespace(root, 'r', relationshipNamespace);
    const usedIds = new Set(childOoxmlElements(root)
        .filter(({ name }) => name.localName === 'numPicBullet')
        .map((element) => getOoxmlAttribute(element, context.wordNamespace, 'numPicBulletId'))
        .filter((value) => Boolean(value)));
    const id = nextNumericId(usedIds, 1);
    const width = positiveDimension(picture.width, 12);
    const height = positiveDimension(picture.height, 12);
    const cx = Math.round(width * 12_700);
    const cy = Math.round(height * 12_700);
    const extra: Record<string, string> = strict
        ? { wp:OOXML_NAMESPACE.strictWordprocessingDrawing, a:OOXML_NAMESPACE.strictDrawingml, pic:OOXML_NAMESPACE.strictPicture }
        : { v:OOXML_NAMESPACE.vml, o:OOXML_NAMESPACE.officeVml };
    for (const [prefix, uri] of Object.entries(extra)) ensureNamespace(root, prefix, uri);
    const { node, declarations } = wordNodes({ w:context.wordNamespace, r:relationshipNamespace, ...extra });
    const bulletGraphic = strict
        ? wordPicture(node, {}, OOXML_NAMESPACE.strictPicture, relationshipId, Number(id), requestedName, cx, cy)
        : node('w:pict', {}, [
            node('v:shapetype', {
                id:'_x0000_t75', coordsize:'21600,21600', 'o:spt':'75', 'o:preferrelative':'t',
                path:'m@4@5l@4@11@9@11@9@5xe', filled:'f', stroked:'f',
            }, [
                node('v:stroke',{joinstyle:'miter'}),
                node('v:formulas',{},[
                    'if lineDrawn pixelLineWidth 0',
                    'sum @0 1 0',
                    'sum 0 0 @1',
                    'prod @2 1 2',
                    'prod @3 21600 pixelWidth',
                    'prod @3 21600 pixelHeight',
                    'sum @0 0 1',
                    'prod @6 1 2',
                    'prod @7 21600 pixelWidth',
                    'sum @8 21600 0',
                    'prod @7 21600 pixelHeight',
                    'sum @10 21600 0',
                ].map(eqn => node('v:f',{eqn}))),
                node('v:path',{'o:extrusionok':'f',gradientshapeok:'t','o:connecttype':'rect'}),
                node('o:lock',{'v:ext':'edit',aspectratio:'t'}),
            ]),
            node('v:shape', {id:'_x0000_i' + (1000 + Number(id)), type:'#_x0000_t75',
                style:'width:' + width + 'pt;height:' + height + 'pt', 'o:bullet':'t'}, [
                node('v:imagedata',{'r:id':relationshipId,'o:title':requestedName}),
            ]),
        ]);
    const element = node('w:numPicBullet', { ...declarations, 'w:numPicBulletId':id }, [bulletGraphic]);
    const firstNumberingDefinition = root.children.findIndex((node) => node.kind === 'element' && (node.name.localName === 'abstractNum' || node.name.localName === 'num'));
    root.children.splice(firstNumberingDefinition < 0 ? root.children.length : firstNumberingDefinition, 0, element);
    return id;
}

function pruneGeneratedWordListDefinitions(context: WordAstContext): void {
    const { entries: _entries, partChanges } = context;
    // The parser binds exactly one validated definition part to this owner.
    // A conventional filename may also belong to an unrelated or rejected
    // part. An ordinary text edit must neither parse nor prune that payload.
    const numberingPath = partChanges.numberingPart;
    if (!numberingPath || !partChanges.has(numberingPath))
        return;
    const document = openWordNumberingDraft(context, numberingPath);
    const root = document.children.find((node): node is OoxmlXmlElement => node.kind === 'element' && node.name.localName === 'numbering');
    if (!root)
        throw new Error(`DOCX numbering root is missing: ${numberingPath}`);
    const numbers = childOoxmlElements(root).filter(node => node.name.localName === 'num'
        && isGeneratedListId(getOoxmlAttribute(node, context.wordNamespace, 'numId')));
    if (!numbers.length)
        return;
    const usedNumberingIds = referencedWordNumberingIds(context, numberingPath);
    if (!usedNumberingIds)
        return;
    const removedAbstractIds = new Set<string>();
    const removedNumbers = new Set(numbers.filter((number) => {
        const id = getOoxmlAttribute(number, context.wordNamespace, 'numId');
        if (usedNumberingIds.has(id ?? ''))
            return false;
        const abstractId = getOoxmlAttribute(childOoxmlElements(number).find(({ name }) => name.localName === 'abstractNumId'), context.wordNamespace, 'val');
        if (abstractId)
            removedAbstractIds.add(abstractId);
        return true;
    }));
    if (removedNumbers.size === 0)
        return;
    root.children = root.children.filter(node => !(node.kind === 'element' && removedNumbers.has(node)));
    const referencedAbstractIds = new Set(childOoxmlElements(root)
        .filter(({ name }) => name.localName === 'num')
        .flatMap((number) => {
        const id = getOoxmlAttribute(childOoxmlElements(number).find(({ name }) => name.localName === 'abstractNumId'), context.wordNamespace, 'val');
        return id ? [id] : [];
    }));
    const removedPictureIds = new Set<string>();
    const removedAbstracts = new Set(childOoxmlElements(root).filter((abstract) => {
        if (abstract.name.localName !== 'abstractNum')
            return false;
        const id = getOoxmlAttribute(abstract, context.wordNamespace, 'abstractNumId');
        if (!isGeneratedListId(id) || referencedAbstractIds.has(id))
            return false;
        for (const picture of findOoxmlElements(abstract, context.wordNamespace, 'lvlPicBulletId')) {
            const pictureId = getOoxmlAttribute(picture, context.wordNamespace, 'val');
            if (pictureId)
                removedPictureIds.add(pictureId);
        }
        return true;
    }));
    root.children = root.children.filter(node => !(node.kind === 'element' && removedAbstracts.has(node)));
    const retainedPictureIds = new Set(findOoxmlElements(root, context.wordNamespace, 'lvlPicBulletId')
        .flatMap((picture) => {
        const id = getOoxmlAttribute(picture, context.wordNamespace, 'val');
        return id ? [id] : [];
    }));
    const removedRelationshipIds = new Set<string>();
    const removedPictures = new Set(childOoxmlElements(root).filter((picture) => {
        if (picture.name.localName !== 'numPicBullet')
            return false;
        const id = getOoxmlAttribute(picture, context.wordNamespace, 'numPicBulletId');
        if (!id || !removedPictureIds.has(id) || retainedPictureIds.has(id))
            return false;
        collectPictureRelationshipIds(picture, removedRelationshipIds);
        return true;
    }));
    root.children = root.children.filter(node => !(node.kind === 'element' && removedPictures.has(node)));
    const retainedRelationshipIds = new Set<string>();
    for (const picture of childOoxmlElements(root).filter(({ name }) => name.localName === 'numPicBullet')) {
        collectPictureRelationshipIds(picture, retainedRelationshipIds);
    }
    partChanges.write(numberingPath, document);
    for (const relationshipId of removedRelationshipIds) {
        if (retainedRelationshipIds.has(relationshipId))
            continue;
        const target = relationshipTargetById(partChanges, numberingPath, relationshipId);
        removePartRelationship(partChanges, numberingPath, relationshipId);
        if (target && !hasInternalRelationshipTarget(partChanges, target)) {
            partChanges.delete(target);
        }
    }
}

function referencedWordNumberingIds(context: WordAstContext, numberingPath: string): Set<string> | undefined {
    const ids = new Set<string>();
    const collect = (document: OoxmlXmlDocument) => {
        for (const node of document.children) {
            if (node.kind !== 'element')
                continue;
            visit(node, (element) => {
                if (!wordNamespaces.has(element.name.namespaceUri) || element.name.localName !== 'numId')
                    return;
                const id = getOoxmlAttribute(element, element.name.namespaceUri, 'val');
                if (id)
                    ids.add(id);
            });
        }
    };
    collect(context.document);
    for (const partPath of context.partChanges.keys()) {
        if (partPath === context.partPath
            || partPath === numberingPath
            || !partPath.startsWith(`${path.posix.dirname(context.partPath)}/`)
            || !partPath.endsWith('.xml'))
            continue;
        // An opaque part may still reference this list. Never prune without proof.
        const tree = context.partChanges.peek(partPath);
        if (!tree) return undefined;
        collect(tree);
    }
    return ids;
}

function isGeneratedListId(value: string | undefined): value is string {
    if (!value || !/^\d+$/u.test(value))
        return false;
    return Number(value) >= 9_100;
}

function collectPictureRelationshipIds(picture: OoxmlXmlElement, output: Set<string>): void {
    visit(picture, (element) => {
        for (const attribute of element.attributes) {
            if ((attribute.name.namespaceUri === OOXML_NAMESPACE.relationshipAttributes
                || attribute.name.namespaceUri === OOXML_NAMESPACE.strictRelationshipAttributes)
                && (attribute.name.localName === 'id' || attribute.name.localName === 'embed')
                && attribute.value)
                output.add(attribute.value);
        }
    });
}

function hasInternalRelationshipTarget(partChanges: WordPartChanges, targetPartPath: string): boolean {
    for (const relationshipsPath of partChanges.keys()) {
        if (!relationshipsPath.endsWith('.rels'))
            continue;
        const document = partChanges.inspect(relationshipsPath);
        const root = document.children.find((node): node is OoxmlXmlElement => node.kind === 'element' && node.name.localName === 'Relationships');
        if (!root)
            continue;
        const sourceDirectory = relationshipsPath.includes('/_rels/')
            ? path.posix.dirname(path.posix.dirname(relationshipsPath))
            : '';
        for (const relationship of childOoxmlElements(root).filter(({ name }) => name.localName === 'Relationship')) {
            if (getOoxmlAttribute(relationship, undefined, 'TargetMode') === 'External')
                continue;
            const target = getOoxmlAttribute(relationship, undefined, 'Target');
            if (!target)
                continue;
            const resolved = target.startsWith('/')
                ? target.slice(1)
                : path.posix.normalize(path.posix.join(sourceDirectory, target));
            if (resolved === targetPartPath)
                return true;
        }
    }
    return false;
}

function findCompatibleNumbering(root: OoxmlXmlElement, wordNamespace: string, format: 'bullet' | 'number'): string | undefined {
    const desired = format === 'bullet' ? 'bullet' : 'decimal';
    const abstracts = new Map<string, OoxmlXmlElement>();
    for (const abstract of childOoxmlElements(root).filter(({ name }) => name.localName === 'abstractNum')) {
        const id = getOoxmlAttribute(abstract, wordNamespace, 'abstractNumId');
        if (id)
            abstracts.set(id, abstract);
    }
    for (const num of childOoxmlElements(root).filter(({ name }) => name.localName === 'num')) {
        const id = getOoxmlAttribute(num, wordNamespace, 'numId');
        const abstractId = getOoxmlAttribute(childOoxmlElements(num).find(({ name }) => name.localName === 'abstractNumId'), wordNamespace, 'val');
        const abstract = abstractId ? abstracts.get(abstractId) : undefined;
        const level = abstract && childOoxmlElements(abstract).find(({ name }) => name.localName === 'lvl');
        const numFormat = level && childOoxmlElements(level).find(({ name }) => name.localName === 'numFmt');
        if (id && getOoxmlAttribute(numFormat, wordNamespace, 'val') === desired)
            return id;
    }
    return undefined;
}

function createListAbstract(context: WordAstContext, id: string, format: 'bullet' | 'number', definitions?: readonly NumberingLevel[]): OoxmlXmlElement {
    const abstract = wordElement(context, 'abstractNum', [wordAttribute(context, 'abstractNumId', id)]);
    abstract.children.push(wordValElement(context, 'multiLevelType', 'hybridMultilevel'));
    const bulletCharacters = ['•', 'o', '▪'];
    for (let level = 0; level < 9; level += 1) {
        const custom = definitions?.[level];
        const left = custom ? Math.round(custom.indent*20) : 720 * (level + 1);
        const levelElement = wordElement(context, 'lvl', [wordAttribute(context, 'ilvl', String(level))]);
        levelElement.children.push(wordValElement(context, 'start', String(custom?.start??1)), wordValElement(context, 'numFmt', custom?.format??(format === 'bullet' ? 'bullet' : 'decimal')),
            ...(custom && level ? [wordValElement(context,'lvlRestart',String(custom.restart))] : []),
            ...(custom?.styleId ? [wordValElement(context,'pStyle',custom.styleId)] : []),
            ...(custom ? [wordValElement(context,'suff',custom.suffix)]:[]),
            wordValElement(context, 'lvlText', (custom ? custom.pattern : format === 'bullet'
            ? itemAt(bulletCharacters, level % bulletCharacters.length)
            : Array.from({ length: level + 1 }, (_, index) => `%${index + 1}`).join('.') + '.')), wordValElement(context, 'lvlJc', 'left'), wordElement(context, 'pPr', [], [
            wordElement(context, 'tabs', [], [
                wordElement(context, 'tab', [
                    wordAttribute(context, 'val', 'num'),
                    wordAttribute(context, 'pos', String(left)),
                ]),
            ]),
            wordElement(context, 'ind', [
                wordAttribute(context, 'left', String(left)),
                wordAttribute(context, 'hanging', custom ? String(Math.round(custom.hanging*20)) : '360'),
            ]),
        ]));
        const font = custom?.font;
        if (font) {
            levelElement.children.push(wordElement(context,'rPr',[],[wordElement(context,'rFonts',
                ['ascii','hAnsi','eastAsia'].map(name=>wordAttribute(context,name,font)))]));
        } else if (format === 'bullet' && !custom) {
            levelElement.children.push(wordElement(context, 'rPr', [], [
                wordElement(context, 'rFonts', [
                    wordAttribute(context, 'ascii', 'Symbol'),
                    wordAttribute(context, 'hAnsi', 'Symbol'),
                ]),
            ]));
        }
        abstract.children.push(levelElement);
    }
    return abstract;
}

function nextNumericId(used: ReadonlySet<string | undefined>, preferred: number): string {
    let candidate = preferred;
    while (used.has(String(candidate)))
        candidate += 1;
    return String(candidate);
}

function createParagraph(context: WordAstContext, runs: readonly WordTextRunEdit[], format?: WordParagraphFormatEdit, requestedId?: string): OoxmlXmlElement {
    const id = requestedId === undefined ? randomWordId() : validatedNewParagraphIdentifier(context, requestedId);
    if (!context.root.name.prefix) context={...context,wordPrefix:wordAttributePrefix(context)};
    const identity = nativeWordIdentifier(id) ? nativeParagraphName(context.body ?? context.root, [context.root])
        : ooxmlName('mkid', 'id', OOXML_NAMESPACE.mokrewWordIdentifiers);
    if (identity.namespaceUri===OOXML_NAMESPACE.mokrewWordIdentifiers)
        ensureIgnorableNamespace(context.root, identity.prefix, identity.namespaceUri);
    const paragraph = wordElement(context, 'p', [attribute(identity, id)]);
    paragraph.children.push(...runs.map((run) => createEditableRunNode(context, run)));
    if (format)
        patchParagraphFormat(context, paragraph, format);
    return paragraph;
}

function validatedNewParagraphIdentifier(context: WordAstContext, value: string) {
    const match = /^word:para:([0-9a-f]{8})$/iu.exec(value);
    if (!match)
        throw new TypeError(`DOCX paragraph id is invalid: ${value}`);
    const id = itemAt(match, 1).toUpperCase();
    if (wordParagraphs(context).some((paragraph, index) => paragraphId(paragraph, index).toLowerCase() === `word:para:${id}`.toLowerCase())
        || findOoxmlElements(context.document, context.wordNamespace, 'tr').some(row =>
            getOoxmlAttribute(row, OOXML_NAMESPACE.word2010, 'paraId')?.toUpperCase() === id))
        throw new Error(`DOCX paragraph id already exists: ${value}`);
    return id;
}

function createEditableRunNode(context: WordAstContext, edit: WordTextRunEdit): OoxmlXmlElement {
    validateWordStructuredInlineElementExclusivity(edit);
    if (edit.math) {
        if (edit.href)
            throw new TypeError('DOCX equations cannot be wrapped in a Word hyperlink');
        return createWordMathAstExpression(context, edit.math);
    }
    const run = createRun(context, edit);
    if (!edit.href)
        return run;
    const href = validatedWordHyperlink(edit.href);
    const tip = typeof edit.linkTip === 'string' && edit.linkTip ? [wordAttribute(context, 'tooltip', edit.linkTip)] : [];
    if (edit.linkHistory !== undefined) {
        if (typeof edit.linkHistory !== 'boolean') throw new TypeError('Expected a boolean link history flag');
        tip.push(wordAttribute(context,'history',edit.linkHistory ? '1' : '0'));
    }
    if (href.startsWith('#')) {
        return wordElement(context, 'hyperlink', [
            wordAttribute(context, 'anchor', href.slice(1)), ...tip,
        ], [run]);
    }
    const relationshipType = context.wordNamespace === OOXML_NAMESPACE.strictWordprocessingml
        ? 'http://purl.oclc.org/ooxml/officeDocument/relationships/hyperlink'
        : 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';
    const relationshipId = ensurePartRelationship(context.partChanges, context.partPath, relationshipType, href, 'External');
    const relationshipNamespace = wordRelationshipNamespace(context);
    ensureNamespace(context.root, 'r', relationshipNamespace);
    return wordElement(context, 'hyperlink', [
        attribute(ooxmlName('r', 'id', relationshipNamespace), relationshipId), ...tip,
    ], [run]);
}

function validateWordStructuredInlineElementExclusivity(edit: WordTextRunEdit): void {
    const structuredElements = [
        edit.math,
        edit.symbol,
        edit.break,
        edit.noteReference,
        edit.storyReferenceMark,
        edit.noteSeparatorMark,
        edit.ruby,
        edit.positionalTab,
        edit.hyphen,
        edit.dynamicBlock,
        edit.lastRenderedPageBreak,
    ].filter((value) => value !== undefined);
    if (structuredElements.length > 1) {
        throw new TypeError('DOCX run must contain exactly one structured inline element');
    }
}

function validateWordStoryReferenceMark(context: WordAstContext, edit: WordTextRunEdit): void {
    const marker = edit.storyReferenceMark;
    if (!marker)
        throw new TypeError('DOCX story reference mark is missing');
    if (edit.text !== '')
        throw new TypeError('DOCX story reference mark run text must be empty');
    if (edit.href)
        throw new TypeError('DOCX story reference mark cannot also be a hyperlink');
    const requiredRoot = marker.kind === 'annotation'
        ? 'comments'
        : marker.kind === 'footnote'
            ? 'footnotes'
            : marker.kind === 'endnote'
                ? 'endnotes'
                : undefined;
    if (!requiredRoot)
        throw new TypeError('DOCX story reference mark kind is invalid');
    if (context.root.name.localName !== requiredRoot) {
        throw new TypeError(`DOCX ${marker.kind} story reference mark is only valid in ${requiredRoot}`);
    }
}

function wordStoryReferenceMarkElementName(kind: NonNullable<WordTextRunEdit['storyReferenceMark']>['kind']): 'annotationRef' | 'footnoteRef' | 'endnoteRef' {
    if (kind === 'annotation')
        return 'annotationRef';
    if (kind === 'footnote')
        return 'footnoteRef';
    return 'endnoteRef';
}

function validateWordNoteSeparatorMark(context: WordAstContext, edit: WordTextRunEdit): void {
    const marker = edit.noteSeparatorMark;
    if (!marker)
        throw new TypeError('DOCX note separator mark is missing');
    if (edit.text !== '')
        throw new TypeError('DOCX note separator mark run text must be empty');
    if (edit.href)
        throw new TypeError('DOCX note separator mark cannot also be a hyperlink');
    if (marker.kind !== 'separator' && marker.kind !== 'continuation-separator') {
        throw new TypeError('DOCX note separator mark kind is invalid');
    }
    if (context.root.name.localName !== 'footnotes' && context.root.name.localName !== 'endnotes') {
        throw new TypeError('DOCX note separator marks are only valid in footnotes or endnotes');
    }
}

function wordNoteSeparatorMarkElementName(kind: NonNullable<WordTextRunEdit['noteSeparatorMark']>['kind']): 'separator' | 'continuationSeparator' {
    return kind === 'separator' ? 'separator' : 'continuationSeparator';
}

function createWordMathAstExpression(context: WordAstContext, expression: WordMathAstExpressionEdit): OoxmlXmlElement {
    if (expression.display !== 'inline' && expression.display !== 'block') {
        throw new TypeError('DOCX equation display must be inline or block');
    }
    const budget = { nodes: 0, text: 0 };
    const root = importWordMathAstNode(context, expression.ast, budget, 0);
    if (root.kind !== 'element' || !isMathRoot(root)) {
        throw new TypeError('DOCX equation AST root must be m:oMath or m:oMathPara');
    }
    if (expression.display === 'inline' && root.name.localName !== 'oMath') {
        throw new TypeError('Inline DOCX equations must use an m:oMath root');
    }
    return root;
}
export { repositionWordProtectedZeroWidthRuns, stripWordProtectedZeroWidthRuns, splitWordCurrentNodesAtOffset, wordCurrentTextLength, commonTextAffixes, isLowSurrogate, isHighSurrogate, sliceWordTextRunEdits, wordVisibleTextValue, revisionRuns, deletedWordRun, usedWordRevisionIds, wordRevisionElement, validatedRevisionMetadata, isEditableTextContainer, containsProtectedRunContent, patchParagraphFormat, patchTabStops, patchTrackedParagraphFormat, wordPropertyState, requireListNumberingId, requireParagraphListNumberingId, ensureWordListDefinitions, ensureWordCustomListDefinition, validateWordListDefinition, findMatchingListDefinition, addNumberingPictureBullet, pruneGeneratedWordListDefinitions, referencedWordNumberingIds, isGeneratedListId, collectPictureRelationshipIds, hasInternalRelationshipTarget, findCompatibleNumbering, createListAbstract, nextNumericId, createParagraph, createEditableRunNode, validateWordStructuredInlineElementExclusivity, validateWordStoryReferenceMark, wordStoryReferenceMarkElementName, validateWordNoteSeparatorMark, wordNoteSeparatorMarkElementName, createWordMathAstExpression };
