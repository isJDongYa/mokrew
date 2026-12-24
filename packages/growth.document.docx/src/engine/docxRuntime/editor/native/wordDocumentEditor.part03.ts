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
import { itemAt, isList } from '@mokrew/contracts/field-values';
import type {
  WordAstContext, WordCommand, WordDocumentEditCommand, WordFieldTarget, WordMathExpressionEdit, WordPartChanges,
  WordTextRunEdit,
} from '../../wordTypes.js';
import type { OoxmlXmlAttribute, OoxmlXmlElement, OoxmlXmlNode, OoxmlXmlParent, OoxmlXmlText } from '@mokrew/document/opc/ooxml/index';
import { createOfficeMath } from '@mokrew/document/opc/ooxml/office-math';
import { reidentifyWordText } from './wordIdentifiers.js';
import { extendedSymbol, setExtendedSymbol } from '../../wordExtendedSymbol.js';
import { usesIntrinsicResult } from '../../wordIntrinsicFields.js';
import { cacheNamespace } from '../../fieldCache.js';
import { parseWordFieldInstruction } from '@mokrew/docx-shared/field-syntax';
import { readWordInteractiveField } from '../../wordInteractiveFields.js';
import { readWordIndexCache } from '../../wordIndexCache.js';
import { scanWordParagraphFields, wordFieldText, wordFieldValue } from '../../wordFieldNodes.js';
import { activeWordElements, replaceMovedParagraphKind, wordRevisionContainerKind, wordParagraphs,
  requireParagraph, paragraphId, wordDynamicBlockKindFromElementName } from './wordDocumentEditor.part04.js';
import { replaceWordMathLinear } from '../../wordMathLinear.js';
import { hasWordMathRevision, isEmptyMathArgument, isWordMathRoot, wordMathRoots } from '../../wordMathStructure.js';
import 'node:path';
import { resolveRelationshipTarget } from '@mokrew/document/opc/projection/xml';
import { OOXML_NAMESPACE, childOoxmlElements, findOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName,
  setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { createOoxmlPartLookup } from '@mokrew/document/opc/opc/package';
import { wordSupplementarySymbolMarker } from '../../wordIdentifiers.js';
import { wordNamespaces } from './wordDocumentEditor.part01.js';
import { splitWordChildrenAtOffset } from './wordDocumentEditor.part02.js';
import { wordVisibleTextValue, usedWordRevisionIds, validatedRevisionMetadata, isEditableTextContainer, nextNumericId } from './wordDocumentEditor.part05.js';
import { createRun } from './wordDocumentEditor.part06.js';
import {
  ensureWordChild, directWordChild, wordElement, wordAttribute, wordName, attribute, ensureNamespace,
  isWord, removeNode, findParent, findAncestor, relationshipPartPath,
} from './wordDocumentEditor.part09.js';

function protectedComplexFieldBoundary(context: WordAstContext, children: readonly OoxmlXmlNode[], offset: number, textLength: (node: OoxmlXmlNode) => number = wordVisibleTextLength): number | undefined {
    const stack: Array<{ startIndex: number; startOffset: number }> = [];
    const ranges: Array<{ startIndex: number; endIndex: number; startOffset: number; endOffset: number }> = [];
    let visibleOffset = 0;
    for (let index = 0; index < children.length; index += 1) {
        const child = itemAt(children, index);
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

function descendantFieldControlTypes(context: WordAstContext, node: OoxmlXmlNode): Array<'begin' | 'separate' | 'end'> {
    if (node.kind !== 'element')
        return [];
    const values: Array<'begin' | 'separate' | 'end'> = [];
    if (isWord(node, 'fldChar')) {
        const value = getOoxmlAttribute(node, context.wordNamespace, 'fldCharType');
        if (value === 'begin' || value === 'separate' || value === 'end')
            values.push(value);
    }
    for (const child of node.children)
        values.push(...descendantFieldControlTypes(context, child));
    return values;
}

function insertWordField(context: WordAstContext, command: Extract<WordDocumentEditCommand, { kind: 'word.insertField' }>): void {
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
        const visible = (node: OoxmlXmlNode) => wordVisibleTextLength(node) > 0;
        const adjacent = split.before.findLast(visible) ?? split.after.find(visible);
        const properties = adjacent?.kind==='element' && isWord(adjacent, 'r') && directWordChild(adjacent, 'rPr');
        if (properties) {
            const format = cloneOoxmlNode(properties);
            format.children = format.children.filter(node => node.kind !== 'element' || !isWord(node, 'rPrChange'));
            const run = nodes[0]?.kind==='element' && nodes[0].children[0];
            if (format.children.length && run && run.kind==='element') run.children.unshift(format);
        }
    }
    paragraph.children = [...split.before, ...nodes, ...split.after];
}

function updateWordField(context: WordAstContext, command: import('../../wordCommandInputs.js').WordFieldUpdate, source?: ReturnType<typeof requireWordFieldTarget>): void {
    const target = source ?? (command.fieldId && requireWordFieldTarget(context, command.fieldId));
    if (!target) throw new Error('Missing DOCX field target');
    const instruction = command.instruction === undefined
        ? undefined
        : validatedFieldInstruction(command.instruction);
    const result = command.result === undefined
        ? undefined
        : validatedFieldResult(command.result);
    // A redirected link keeps its offline display, not the old source's
    // provenance. Manual cache replacement also severs that association.
    const anchor = target.kind === 'simple' ? target.field : target.begin;
    if (getOoxmlAttribute(anchor, cacheNamespace, 'digest') !== undefined) {
        const previous = target.kind === 'simple' ? wordFieldValue(anchor, 'instr')
            : target.instructionTexts.map(wordFieldText).join('');
        if (result !== undefined || instruction !== undefined && instruction !== previous?.trim()) {
            for (const key of ['digest', 'encoding', 'updatedAt'])
                setOoxmlAttribute(anchor, ooxmlName('mkField', key, cacheNamespace), undefined);
        }
    }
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
            setFieldText(itemAt(target.instructionTexts, 0), instruction, true);
            for (const extra of target.instructionTexts.slice(1))
                setFieldText(extra, '', true);
        }
        else {
            insertBeforeComplexFieldBoundary(target, fieldTextRun(context, 'instrText', instruction), target.separate ?? target.end);
        }
    }
    if ((instruction !== undefined || result !== undefined)
        && usesIntrinsicResult(instruction ?? target.instructionTexts.map(wordFieldText).join(''))) {
        if (target.separate) removeIntrinsicCache(target);
        return;
    }
    if (result !== undefined) {
        if (target.resultTexts.length > 0) {
            replaceWordCachedFieldResult(context, target, result);
        }
        else if (result) {
            if (!target.separate) {
                insertBeforeComplexFieldBoundary(target, fieldControlRun(context, 'separate'), target.end);
            }
            const run = createRun(context, { text: result });
            applyFieldCharacterFormat(target,run);
            insertBeforeComplexFieldBoundary(target, run, target.end);
        }
    }
}

// Only the separator and the cache's own text nodes can be removed. The
// enclosing runs may carry unrelated text, bookmarks and character style.
function removeIntrinsicCache(target: Extract<WordFieldTarget, {kind:'complex'}>) {
    if (!target.separate) return;
    if (target.preserveReason || target.resultParts?.some(part=>typeof part==='string')
        || target.resultTexts.some((node: OoxmlXmlElement)=>!isWord(node,'t')) || childOoxmlElements(target.separate).length)
        throw new Error('Cannot remove a protected or structured DOCX field result');
    for (const node of [target.separate,...target.resultTexts]) {
        const parent=findParent(target.paragraph,node);
        if (!parent || !isWord(parent,'r')) throw new Error('DOCX field result is outside an editable run');
        parent.children=parent.children.filter(child=>child!==node);
    }
}

// CHARFORMAT uses the run carrying the first non-space instruction letter.
// MERGEFORMAT leaves the existing cache's formatting intact.
function applyFieldCharacterFormat(target: WordFieldTarget, run: OoxmlXmlElement) {
    if (target.kind !== 'complex' || !run || !isWord(run,'r')) return;
    const code = target.instructionTexts.map(wordFieldText).join('');
    const formats = parseWordFieldInstruction(code)?.switches.get('*');
    if (!formats?.some(value=>typeof value==='string' && value.toLowerCase()==='charformat')) return;
    const letter = target.instructionTexts.find(node=>wordFieldText(node).trim());
    const owner = letter && findParent(target.paragraph,letter);
    if (!owner || !isWord(owner,'r')) return;
    const style = directWordChild(owner,'rPr');
    run.children = run.children.filter(node=>node.kind!=='element' || !isWord(node,'rPr'));
    if (style) {
        const copy = cloneOoxmlNode(style);
        copy.children = copy.children.filter(node=>node.kind!=='element' || !isWord(node,'rPrChange'));
        run.children.unshift(copy);
    }
}

function replaceWordCachedFieldResult(context: WordAstContext, target: WordFieldTarget, result: string) {
    const [first, ...rest] = target.resultTexts;
    if (!first) throw new Error('Missing DOCX field cache');
    if (target.kind==='complex') {
        const run = findParent(target.paragraph,first);
        // Do not restyle an adjacent literal in a shared run.
        if (run && childOoxmlElements(run).every(node=>isWord(node,'rPr') || target.resultTexts.includes(node)))
            applyFieldCharacterFormat(target,run);
    }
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
        for (const node of content) if (node.kind==='element' && isWord(node, 't')) node.name = wordName(context, 'delText');
    }
    parent.children.splice(parent.children.indexOf(first), 1, ...content);
    for (const extra of rest) removeNode(target.paragraph, extra);
}

function deleteWordField(context: WordAstContext, fieldId: string, target = requireWordFieldTarget(context, fieldId), keepResult = false): void {
    const paragraph = target.paragraph;
    const start = target.kind === 'simple' ? target.field : target.begin;
    const unsafe = () => { throw new Error('Cannot remove a locked, nested, revised or wrapped DOCX field'); };
    if (/^(?:1|on|true)$/iu.test(wordFieldValue(start, 'fldLock') ?? '') || target.kind === 'complex' && target.hiddenByParent) unsafe();

    // Do not unwrap a field inside another field's result, including a
    // simple field between a complex field's separate and end controls.
    let depth = 0;
    const inspect = (parent: OoxmlXmlParent) => {
        for (const child of childOoxmlElements(parent)) {
            if (child === start) return true;
            if (isWord(child, 'p')) continue;
            if (isWord(child, 'fldChar')) {
                const type = wordFieldValue(child, 'fldCharType');
                if (type === 'begin') depth++;
                if (type === 'end') depth--;
            } else if (inspect(child)) return true;
        }
        return false;
    };
    if (!inspect(paragraph) || depth !== 0) unsafe();
    const supported = (node: OoxmlXmlNode) => {
        if (node.kind !== 'element') return;
        if (wordNamespaces.has(node.name.namespaceUri) && /^(?:fldSimple|fldChar|fldData|instrText|delInstrText|delText|ins|del|moveFrom|moveTo|.*Change|.*RangeStart|.*RangeEnd|bookmarkStart|bookmarkEnd)$/u.test(node.name.localName)) unsafe();
        for (const child of node.children) supported(child);
    };
    if (target.kind === 'simple') {
        const index = paragraph.children.indexOf(target.field);
        if (index < 0) unsafe();
        for (const child of target.field.children) supported(child);
        paragraph.children.splice(index, 1, ...(keepResult ? target.field.children : []));
        return;
    }

    // Field boundaries can share a run with adjacent text. Strip only the
    // actual field tokens, keeping the original runs and rPr on both sides.
    const first = topLevelFieldChild(paragraph, start);
    const last = topLevelFieldChild(paragraph, target.end);
    const begin = paragraph.children.indexOf(first), end = paragraph.children.indexOf(last);
    if (begin < 0 || end < begin) unsafe();
    let phase = 'before';
    const replacement: OoxmlXmlElement['children'][number][] = [];
    for (const run of paragraph.children.slice(begin,end+1)) {
        if (run.kind !== 'element') { replacement.push(run); continue; }
        if (!isWord(run,'r')) unsafe();
        const children: OoxmlXmlElement['children'][number][] = [];
        for (const child of run.children) {
            if (child === start) { phase = 'instruction'; continue; }
            if (child === target.separate) { phase = 'result'; continue; }
            if (child === target.end) { phase = 'after'; continue; }
            if (child.kind !== 'element' || isWord(child,'rPr')) {
                supported(child);
                children.push(child);
                continue;
            }
            if (phase === 'instruction') {
                if (!isWord(child,'instrText')) unsafe();
                continue;
            }
            if (phase === 'result') {
                supported(child);
                if (!keepResult) continue;
            }
            children.push(child);
        }
        if (children.some(node=>node.kind==='element' && !isWord(node,'rPr'))) {
            run.children = children;
            replacement.push(run);
        }
    }
    if (phase !== 'after') unsafe();
    paragraph.children.splice(begin,end-begin+1,...replacement);
}

function createComplexFieldNodes(context: WordAstContext, instruction: string, result: string, state: Readonly<{ locked?: boolean; dirty?: boolean; marker?:boolean }>): OoxmlXmlElement[] {
    if (usesIntrinsicResult(instruction)) {
        return [fieldControlRun(context, 'begin', state), fieldTextRun(context, 'instrText', instruction),
            fieldControlRun(context, 'end')];
    }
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

function fieldControlRun(context: WordAstContext, type: 'begin' | 'separate' | 'end', state: Readonly<{ locked?: boolean; dirty?: boolean }> = {}): OoxmlXmlElement {
    return wordElement(context, 'r', [], [wordElement(context, 'fldChar', [
            wordAttribute(context, 'fldCharType', type),
            ...(state.locked ? [wordAttribute(context, 'fldLock', '1')] : []),
            ...(state.dirty ? [wordAttribute(context, 'dirty', '1')] : []),
        ])]);
}

function fieldTextRun(context: WordAstContext, localName: 'instrText', value: string): OoxmlXmlElement {
    return wordElement(context, 'r', [], [wordElement(context, localName, [
            attribute(ooxmlName('xml', 'space', OOXML_NAMESPACE.xml), 'preserve'),
        ], [{ kind: 'text', value }])]);
}

export function fieldTargets(paragraph: OoxmlXmlElement, active: ReadonlySet<OoxmlXmlElement>): WordFieldTarget[] {
    return scanWordParagraphFields(paragraph, node => active.has(node)).fields.map(field => field.kind === 'simple'
        ? {...field, paragraph}
        : {...field, paragraph, instructionTexts: field.instructionParts.filter(part => part.kind !== 'complex')});
}

function enumerateWordFieldTargets(context: WordAstContext): WordFieldTarget[] {
    const active = activeWordElements(context);
    return wordParagraphs(context).filter(paragraph => active.has(paragraph)).flatMap(paragraph => fieldTargets(paragraph, active));
}

function requireWordFieldTarget(context: WordAstContext, fieldId: string): WordFieldTarget {
    const match = /^word:field:(\d+)$/u.exec(fieldId.trim());
    const index = match ? Number(match[1]) : Number.NaN;
    const target = Number.isSafeInteger(index) ? enumerateWordFieldTargets(context)[index] : undefined;
    if (!target) throw new Error(`DOCX field was not found: ${fieldId}`);
    return target;
}

export function applyWordFieldEdits(context: WordAstContext, edits: readonly import('../../wordCommandInputs.js').WordFieldChange[]) {
    const active = activeWordElements(context);
    const paragraphs = new Map<string,OoxmlXmlElement>();
    for (const [index, paragraph] of wordParagraphs(context).entries()) {
        if (active.has(paragraph)) paragraphs.set(paragraphId(paragraph, index).toLowerCase(), paragraph);
    }
    const fields = new Map<string, WordFieldTarget[]>();
    for (const edit of edits) {
        const { paragraphId, ordinal, instruction, remove, changes } = edit;
        const key = paragraphId.toLowerCase();
        const paragraph = paragraphs.get(key);
        if (!paragraph) throw new Error(`DOCX field paragraph was not found: ${paragraphId}`);
        if (edit.indexEdits) {
            const cache=readWordIndexCache(context.body,paragraph,instruction);
            if (!cache || ordinal!==0 || !active.has(cache.begin)) throw new Error('DOCX index boundaries changed before refresh');
            for (const {row,run,from,to} of edit.indexEdits) {
                const node=cache.rows[row]?.[run];
                if (!node || !active.has(node) || wordFieldText(node)!==from) throw new Error('DOCX index result changed before refresh');
                setFieldText(node,to,/^\s|\s$/u.test(to) || getOoxmlAttribute(node,OOXML_NAMESPACE.xml,'space')==='preserve');
            }
            setOptionalWordBooleanAttribute(context,cache.begin,'dirty',false);
            continue;
        }
        if (!fields.has(key)) fields.set(key, fieldTargets(paragraph, active));
        const target = fields.get(key)?.[ordinal];
        const start = target?.kind === 'simple' ? target.field : target?.begin;
        const source = target?.kind === 'simple' ? wordFieldValue(target.field, 'instr')
            : target?.instructionTexts.map(wordFieldText).join('');
        if (!target || !start || source?.trim() !== instruction) throw new Error('DOCX field changed before it could be updated');
        const locked = /^(?:1|on|true)$/iu.test(wordFieldValue(start, 'fldLock') ?? '');
        if (remove) deleteWordField(context, '', target, changes?.keepResult === true);
        else if (!locked || changes.locked === false || changes.instruction === undefined && changes.result === undefined) {
            if (edit.formState) {
                const { type, key, value } = edit.formState;
                const form = directWordChild(directWordChild(start,'ffData'),type);
                if (!form) throw new Error('The DOCX form field changed before the value could be set');
                const state = ensureWordChild(context, form, key, type === 'ddList' ? 0 : form.children.length);
                setOoxmlAttribute(state, wordName(context,'val'), value);
            }
            updateWordField(context, changes, target);
            if (edit.glossaryRuns) {
                const updated = itemAt(fieldTargets(paragraph, activeWordElements(context)), ordinal);
                const texts = new Set(updated.resultTexts);
                const runs = [...new Set([...texts].map(n => findParent(paragraph, n)))];
                const first = runs[0];
            const parent = first && findParent(paragraph, first);
            const start = first && parent ? parent.children.indexOf(first) : -1;
                if (!parent || start < 0 || runs.some((run, i) => !run || !isWord(run,'r') ||
                    parent.children[start+i] !== run ||
                    childOoxmlElements(run).some(n=>!isWord(n,'rPr') && !texts.has(n))))
                    throw new Error('Unable to replace a shared DOCX glossary field result');
                parent.children.splice(start, runs.length, ...edit.glossaryRuns.map((run: WordTextRunEdit)=>createRun(context,run)));
            }
            if (changes.answerBookmark) {
                const interactive = readWordInteractiveField(instruction);
                if (interactive?.kind !== 'ask' || interactive.bookmark !== changes.answerBookmark) throw new Error('Invalid DOCX prompt bookmark');
                bindWordFieldAnswer(context, paragraph, target, ordinal, interactive.bookmark);
            }
        } else throw new Error('Unlock the DOCX field before changing its contents');
    }
}

function bindWordFieldAnswer(context: WordAstContext, paragraph: OoxmlXmlElement, target: WordFieldTarget, ordinal: number, name: string | undefined) {
    if (name === undefined) throw new Error('Invalid DOCX prompt bookmark');
    const updated = fieldTargets(paragraph, activeWordElements(context))[ordinal];
    const results = new Set(updated?.resultTexts ?? []);
    const runs = new Set([...results].map(node => findParent(paragraph, node)).filter((node):node is OoxmlXmlElement => !!node && isWord(node, 'r')));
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

export function flattenWordMailMergeFields(context: WordAstContext, edits: readonly import('../../wordCommandInputs.js').WordMergeResult[]) {
    const active = activeWordElements(context);
    const sources = new Map<string, WordFieldTarget[]>();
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
        const runWith = (owner: OoxmlXmlElement, children: OoxmlXmlNode[]) => {
            const run = cloneOoxmlNode(owner);
            run.children = [...run.children.filter((node): node is OoxmlXmlElement => node.kind === 'element' && isWord(node, 'rPr')), ...children];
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

function insertBeforeComplexFieldBoundary(target: Extract<WordFieldTarget, { kind: 'complex' }>, node: OoxmlXmlNode, boundary: OoxmlXmlElement): void {
    const child = topLevelFieldChild(target.paragraph, boundary);
    const index = target.paragraph.children.indexOf(child);
    if (index < 0)
        throw new Error('DOCX complex field boundary is detached');
    target.paragraph.children.splice(index, 0, node);
}

function topLevelFieldChild(paragraph: OoxmlXmlElement, descendant: OoxmlXmlElement): OoxmlXmlNode {
    const child = paragraph.children.find((candidate) => candidate === descendant || (candidate.kind === 'element' && containsNode(candidate, descendant)));
    if (!child)
        throw new Error('DOCX complex field is not contained by its paragraph');
    return child;
}

function containsNode(parent: OoxmlXmlElement, target: OoxmlXmlElement): boolean {
    return parent.children.some((child) => child === target || (child.kind === 'element' && containsNode(child, target)));
}

function setFieldText(element: OoxmlXmlElement, value: string, preserve: boolean): void {
    element.children = value ? [{ kind: 'text', value }] : [];
    setOoxmlAttribute(element, ooxmlName('xml', 'space', OOXML_NAMESPACE.xml), preserve ? 'preserve' : undefined);
}

function setOptionalWordBooleanAttribute(context: WordAstContext, element: OoxmlXmlElement, name: 'fldLock' | 'dirty', value: boolean | undefined): void {
    if (value !== undefined)
        setOoxmlAttribute(element, wordName(context, name), value ? '1' : undefined);
}

function validatedFieldInstruction(value: string): string {
    const instruction = value.trim();
    if (!instruction || instruction.length > 32_768) {
        throw new TypeError('DOCX field instruction must contain between 1 and 32,768 characters');
    }
    return instruction;
}

function validatedFieldResult(value: string): string {
    if (typeof value !== 'string' || value.length > 5_000_000) {
        throw new TypeError('DOCX field result must be text no longer than 5,000,000 characters');
    }
    return value;
}

function insertWordSymbol(context: WordAstContext, command: Extract<WordDocumentEditCommand, { kind: 'word.insertSymbol' }>): void {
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

function updateWordSymbol(context: WordAstContext, command: Extract<WordDocumentEditCommand, { kind: 'word.updateSymbol' }>): void {
    const paragraph = requireParagraph(context, command.paragraphId);
    const target = requireWordSymbolAtOffset(context, paragraph, command.offset);
    const symbol = validatedWordSymbol(command.codePoint, command.fontFamily);
    const run = findAncestor(context.root, target, (element) => isWord(element, 'r'));
    if (!run) throw new Error('DOCX symbol is not contained in a Word run');
    // One native run may contain several w:sym and w:t nodes. Its rFonts
    // belongs to all of them, so isolate this atom before changing the font.
    const at = run.children.indexOf(target);
    if (at < 0) throw new Error('DOCX symbol must be a direct child of its run');
    const content = childOoxmlElements(run).filter(child => !isWord(child,'rPr'));
    if (content.length > 1) {
        const parent = findParent(context.root,run);
        if (!parent) throw new Error('DOCX symbol run is detached');
        const properties = directWordChild(run,'rPr');
        const section = (children: OoxmlXmlNode[]) => {
            const nodes = (children as OoxmlXmlElement[]).filter((child: OoxmlXmlElement) => child !== properties);
            return nodes.length ? [cloneWordElement(run,properties ? [cloneOoxmlNode(properties),...nodes] : nodes)] : [];
        };
        parent.children.splice(parent.children.indexOf(run),1,
            ...section(run.children.slice(0,at)),run,...section(run.children.slice(at+1)));
        run.children = properties ? [properties,target] : [target];
    }
    if (setExtendedSymbol(target,symbol)) {
        setWordSymbolRunFont(context,run,symbol.fontFamily);
        return;
    }
    if (isWord(target,'sym') && symbol.codePoint<=0xffff) {
        setOoxmlAttribute(target, wordName(context, 'font'), symbol.fontFamily);
        setOoxmlAttribute(target, wordName(context, 'char'), symbol.hex);
    } else if (isWord(target,'t') && symbol.codePoint > 0xffff) {
        const marker = wordSupplementarySymbolMarker(target, target.children.map(c => (c as OoxmlXmlText).value ?? '').join(''));
        if (!marker) throw new Error('Expected a DOCX supplementary symbol marker');
        setOoxmlAttribute(target, marker.name, symbol.hex);
        target.children = [{ kind:'text', value:String.fromCodePoint(symbol.codePoint) }];
    } else {
        const replacement=createWordSymbolRun(context,symbol);
        run.children[run.children.indexOf(target)]=directWordChild(replacement,symbol.codePoint>0xffff?'t':'sym') as OoxmlXmlNode;
    }
    setWordSymbolRunFont(context, run, symbol.fontFamily);
    if (symbol.codePoint>0xffff) {
        const fonts = directWordChild(directWordChild(run,'rPr'),'rFonts');
        if (fonts) setOoxmlAttribute(fonts,wordName(context,'hint'),'default');
    }
}

function deleteWordSymbol(context: WordAstContext, command: Extract<WordDocumentEditCommand, { kind: 'word.deleteSymbol' }>): void {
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

function createWordSymbolRun(context: WordAstContext, symbol: Readonly<{ codePoint: number; hex: string; fontFamily: string }>): OoxmlXmlElement {
    return createRun(context, {
        text: String.fromCodePoint(symbol.codePoint),
        fontFamily: symbol.fontFamily,
        symbol: { codePoint: symbol.codePoint, fontFamily: symbol.fontFamily },
    });
}

function setWordSymbolRunFont(context: WordAstContext, run: OoxmlXmlElement, fontFamily: string): void {
    const properties = ensureWordChild(context, run, 'rPr', 0);
    let fonts = childOoxmlElements(properties).find((element) => isWord(element, 'rFonts'));
    if (!fonts) {
        fonts = wordElement(context, 'rFonts');
        properties.children.unshift(fonts);
    }
    setOoxmlAttribute(fonts, wordName(context, 'ascii'), fontFamily);
    setOoxmlAttribute(fonts, wordName(context, 'hAnsi'), fontFamily);
    setOoxmlAttribute(fonts, wordName(context, 'eastAsia'), fontFamily);
    setOoxmlAttribute(fonts, wordName(context, 'cs'), fontFamily);
}

function requireWordSymbolAtOffset(context: WordAstContext, paragraph: OoxmlXmlElement, offset: number): OoxmlXmlElement {
    const maximum = wordVisibleTextLength(paragraph);
    if (!Number.isSafeInteger(offset) || offset < 0 || offset >= maximum) {
        throw new TypeError(`DOCX symbol offset must be an integer between 0 and ${Math.max(0, maximum - 1)}`);
    }
    let cursor = 0;
    let result: OoxmlXmlElement | undefined;
    const visit = (node: OoxmlXmlNode) => {
        if (result || node.kind !== 'element')
            return;
        if (isWord(node,'t') && cursor===offset && wordVisibleTextLength(node)===2) {
            const run=findParent(context.root,node);
            const props=run&&directWordChild(run,'rPr');
            const text = node.children.map(c => (c as OoxmlXmlText).value ?? '').join('');
            if (props && childOoxmlElements(run).length === 2 && wordSupplementarySymbolMarker(node,text)) {
                result=node;
                return;
            }
        }
        if (isWord(node, 'sym') || extendedSymbol(node)) {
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

function validatedWordSymbol(codePoint: number, requestedFontFamily: string | undefined): Readonly<{ codePoint: number; hex: string; fontFamily: string }> {
    if (!Number.isSafeInteger(codePoint) || codePoint < 0 || codePoint > 0x10FFFF
        || (codePoint >= 0xD800 && codePoint <= 0xDFFF)) {
        throw new TypeError('DOCX symbol code point must be a Unicode scalar value outside the surrogate range');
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

function wordSymbolCharacter(value: string | undefined): string {
    if (!value || !/^[0-9A-F]{4}$/iu.test(value))
        return '';
    const codePoint = Number.parseInt(value, 16);
    return codePoint >= 0xD800 && codePoint <= 0xDFFF
        ? ''
        : String.fromCodePoint(codePoint);
}

// Only number the explicit sequence introduced by the equation ribbon.
const equationNumberCode=' SEQ MokrewEquation \\# "\u202f(0)" ';
function matchingEquationNumber(context: WordAstContext, paragraph: OoxmlXmlElement, root: OoxmlXmlElement) {
    const node=paragraph.children[paragraph.children.indexOf(root)+1];
    if(!node||node.kind!=='element'||!isWord(node,'fldSimple')
      ||getOoxmlAttribute(node,context.wordNamespace,'instr')!==equationNumberCode)return;
    const run=directWordChild(node,'r'), text=run && directWordChild(run,'t');
    if(!text || childOoxmlElements(node).length!==1 || childOoxmlElements(run).some(item=>!isWord(item,'t')&&!isWord(item,'rPr'))
      ||childOoxmlElements(run).filter(item=>isWord(item,'t')).length!==1
      ||getOoxmlAttribute(node,context.wordNamespace,'fldLock') || hasWordMathRevision(root))
        throw new Error('Resolve the protected or changed equation number first');
    return {node,text};
}

function refreshEquationNumbers(context: WordAstContext) {
    let value=0;
    for(const paragraph of wordParagraphs(context)){
        for(const node of childOoxmlElements(paragraph)){
            if(!isWordMathRoot(node))continue;
            const number=matchingEquationNumber(context,paragraph,node);
            if(number)number.text.children=[{kind:'text',value:'\u202f('+(++value)+')'}];
        }
    }
}

function insertWordMath(context: WordAstContext, command: Extract<WordDocumentEditCommand, { kind: 'word.insertMath' | 'word.moveMath' }>): void {
    const moving=command.kind==='word.moveMath';
    const paragraph = requireParagraph(context, moving ? command.destination : command.paragraphId);
    let native: OoxmlXmlElement | undefined,number: OoxmlXmlElement | undefined,offsetAfterMove=command.offset;
    if(moving){
        const source=requireParagraph(context,command.paragraphId);
        native=editableWordMathRoot(context,command.paragraphId,command.ordinal);
        if(hasWordMathRevision(native)||!source.children.includes(native as OoxmlXmlNode))throw new Error('Only independent body equations may be moved');
        number=matchingEquationNumber(context,source,native)?.node;
        if(number){
            if(source===paragraph){
                const prefix=source.children.slice(0,source.children.indexOf(native as OoxmlXmlNode));
                const start=wordVisibleTextLength({...source,children:prefix});
                if(offsetAfterMove>start)offsetAfterMove=Math.max(start,offsetAfterMove-wordVisibleTextLength(number));
            }
            removeNode(source,number);
        }
        removeNode(source,native as OoxmlXmlNode);
    }
    const offset = validatedTextOffset(offsetAfterMove, wordVisibleTextLength(paragraph), 'offset');
    const split = splitWordChildrenAtOffset(context, paragraph.children, offset);
    const expression = native ?? (command.expression && createWordMathExpression(context,command.expression));
    if (!expression) throw new TypeError('Invalid DOCX math expression');
    (paragraph.children = [
        ...split.before,
        expression,
        ...(number?[number]:[]),
        ...split.after,
    ]) as OoxmlXmlNode[];
    if(number)refreshEquationNumbers(context);
}

function editableWordMathRoot(context: WordAstContext, paragraphId: string, ordinal: number) {
    if (!Number.isSafeInteger(ordinal) || ordinal < 0) {
        throw new TypeError('Invalid DOCX equation address');
    }
    const paragraph = requireParagraph(context, paragraphId);
    const root = wordMathRoots(paragraph)[ordinal];
    if (!root)
        throw new Error('DOCX equation was not found in the source paragraph');
    for (let ancestor: OoxmlXmlElement | undefined = root; ancestor && ancestor !== paragraph; ancestor = findParent(paragraph, ancestor as OoxmlXmlNode)) {
        if (wordRevisionContainerKind(ancestor))
            throw new Error('Resolve the equation revision before changing its content');
    }
    return root;
}

function updateWordMathLinear(context: WordAstContext, command: WordCommand<'word.writeMathLinear'>) {
    const root = editableWordMathRoot(context, command.paragraphId, command.ordinal);
    if (hasWordMathRevision(root))
        throw new Error('Resolve the equation revision before changing its structure');
    replaceWordMathLinear(root, command.expected, command.text);
}

function updateWordMathSlot(context: WordAstContext, command: WordCommand<'word.editMathSlot'|'word.setMathFont'|'word.toggleMathNumber'>) {
    if(command.kind==='word.toggleMathNumber'){
        const paragraph=requireParagraph(context,command.paragraphId);
        const root=editableWordMathRoot(context,command.paragraphId,command.ordinal);
        const index=paragraph.children.indexOf(root as OoxmlXmlNode);
        if(index<0||hasWordMathRevision(root))throw new Error('Select an editable body equation');
        const previous=matchingEquationNumber(context,paragraph,root);
        if(previous)removeNode(paragraph,previous.node);
        else paragraph.children.splice(index+1,0,wordElement(context,'fldSimple',[
            wordAttribute(context,'instr',equationNumberCode),
        ],[createRun(context,{text:'(1)'})]));
        refreshEquationNumbers(context);
        return;
    }
    if(command.kind==='word.setMathFont'){
        const root=editableWordMathRoot(context,command.paragraphId,command.ordinal);
        const font=validatedMathText(command.font,'font');
        if(hasWordMathRevision(root)||!font.trim()||font.length>64||/[\u0000-\u001f]/u.test(font))
            throw new Error('Invalid equation font or revision');
        const patch=(node: OoxmlXmlElement)=>{
            if(node.name.namespaceUri===root.name.namespaceUri&&node.name.localName==='r'){
                let props=directWordChild(node,'rPr');
                if(!props){
                    props=wordElement(context,'rPr');
                    const first=node.children.find(c=>(c as OoxmlXmlElement).name?.localName==='t');
                    node.children.splice(first ? node.children.indexOf(first):node.children.length,0,props);
                }
                const fonts=ensureWordChild(context,props,'rFonts',directWordChild(props,'rStyle')?1:0);
                for(const key of ['ascii','hAnsi','eastAsia','cs']){
                    setOoxmlAttribute(fonts,wordName(context,key==='cs'?'cstheme':key+'Theme'),undefined);
                    setOoxmlAttribute(fonts,wordName(context,key),font);
                }
            }else childOoxmlElements(node).forEach(patch);
        };
        patch(root);
        return;
    }
    const path = command.path;
    if (!isList(path) || !path.length || path.length > 128
        || path.some(index => !Number.isSafeInteger(index) || index < 0)) {
        throw new TypeError('Invalid DOCX equation slot address');
    }
    const root = editableWordMathRoot(context, command.paragraphId, command.ordinal);
    let target = root;
    for (const index of path) {
        target = itemAt(childOoxmlElements(target), index);
        if (!target || target.name.namespaceUri !== root.name.namespaceUri)
            throw new Error('DOCX equation slot address no longer exists');
    }
    const expected = validatedMathText(command.expected, 'previous slot text');
    if (command.expression) {
        if (hasWordMathRevision(root)) throw new Error('Resolve the equation revision before nesting a formula');
        const content = createWordMathExpression(context,command.expression).children;
        if (target.name.localName === 't' && target.children.every(n=>n.kind==='text'||n.kind==='cdata')
          && target.children.map(n=>n.value).join('')===expected) {
            const run = findParent(root,target), owner = run && findParent(root,run);
            if (owner && run.name.localName==='r' && childOoxmlElements(run).every(n=>['rPr','t'].includes(n.name.localName))
              && childOoxmlElements(run).filter(n=>n.name.localName==='t').length===1) {
                owner.children.splice(owner.children.indexOf(run),1,...content);
                return;
            }
        }
        if (expected || !isEmptyMathArgument(target)) throw new Error('Reopen the selected equation slot');
        const last=target.children.find(n=>n.kind==='element' && n.name.localName==='ctrlPr');
        target.children.splice(last?target.children.indexOf(last):target.children.length,0,...content);
        return;
    }
    const text = validatedMathText(command.text, 'slot text');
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
    if (text) {
        // OMML orders the optional argPr before, and ctrlPr after, the content.
        const control = childOoxmlElements(target).find(node => node.name.localName === 'ctrlPr');
        const at = control ? target.children.indexOf(control) : target.children.length;
        target.children.splice(at, 0, mathTextRun(context, text));
    }
}

function updateWordMath(context: WordAstContext, command: Extract<WordDocumentEditCommand, { kind: 'word.updateMath' }>): void {
    let target = requireWordMathTarget(context, command.mathId);
    if (target.name.localName === 'oMathPara') {
        const equations = childOoxmlElements(target, target.name.namespaceUri, 'oMath');
        if (equations.length !== 1)
            throw new Error('A multi-equation paragraph must be edited one slot at a time');
        target = itemAt(equations, 0);
    }
    const parent = findParent(context.root, target);
    if (!parent)
        throw new Error(`DOCX equation is detached: ${command.mathId}`);
    parent.children.splice(parent.children.indexOf(target), 1, createWordMathExpression(context, command.expression));
}

function deleteWordMath(context: WordAstContext, mathId: string): void {
    const target=requireWordMathTarget(context,mathId);
    const owner=findParent(context.root,target);
    const number=owner&&isWord(owner,'p')&&matchingEquationNumber(context,owner,target);
    if(number)removeNode(owner,number.node);
    removeNode(context.root,target);
    if(number)refreshEquationNumbers(context);
}

function requireWordMathTarget(context: WordAstContext, mathId: string): OoxmlXmlElement {
    const match = /^word:math:(\d+)$/u.exec(mathId.trim());
    const index = match ? Number(match[1]) : Number.NaN;
    const target = Number.isSafeInteger(index) ? enumerateWordMathTargets(context)[index] : undefined;
    if (!target)
        throw new Error(`DOCX equation was not found: ${mathId}`);
    if (hasWordMathRevision(target))
        throw new Error('Resolve the equation revision before replacing or deleting it');
    for (let node: OoxmlXmlElement | undefined = target; node && node !== context.root; node = findParent(context.root, node)) {
        if (wordRevisionContainerKind(node))
            throw new Error('Resolve the equation revision before replacing or deleting it');
    }
    return target;
}

function enumerateWordMathTargets(context: WordAstContext): OoxmlXmlElement[] {
    const output: OoxmlXmlElement[] = [];
    const walk = (nodes: readonly OoxmlXmlNode[]) => {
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

function createWordMathExpression(context: WordAstContext, expression: WordMathExpressionEdit, depth = 0): OoxmlXmlElement {
    if (depth > 32) throw new RangeError('DOCX equation nesting exceeds 32 levels');
    if (!depth) ensureNamespace(context.root, 'm', wordMathNamespace(context));
    if (expression.kind === 'unicodeMath') return createOfficeMath(wordMathNamespace(context), expression.text);
    const argument = (value: string | WordMathExpressionEdit, label: string) => {
        if (typeof value === 'string') return [mathTextRun(context, validatedMathText(value, label))];
        if (!value || typeof value !== 'object' || isList(value)) throw new TypeError('Invalid DOCX equation argument');
        return createWordMathExpression(context, value, depth + 1).children;
    };
    const root = mathElement(context, 'oMath');
    const val=(key: string,value: string)=>mathElement(context,key,[mathAttribute(context,'val',value)]);
    if (expression.kind==='sequence') {
        if(!isList(expression.items)||!expression.items.length||expression.items.length>256) throw new TypeError('Invalid formula sequence');
        for (const item of expression.items) root.children.push(...argument(item,'sequence'));
    }
    else if (expression.kind === 'text') {
        root.children.push(mathTextRun(context, validatedMathText(expression.text, 'text')));
    }
    else if (expression.kind === 'fraction') {
        const style=expression.style;
        const argSize=()=>style==='small'?[mathElement(context,'argPr',[],[val('argSz','-1')])]:[];
        root.children.push(mathElement(context, 'f', [], [
            ...(style && ['lin','skw','noBar'].includes(style)?[mathElement(context,'fPr',[],[val('type',style)])]:[]),
            mathElement(context, 'num', [], [...argSize(),...argument(expression.numerator, 'numerator')]),
            mathElement(context, 'den', [], [...argSize(),...argument(expression.denominator, 'denominator')]),
        ]));
    }
    else if (expression.kind === 'radical') {
        const degree = expression.degree === undefined ? undefined : validatedMathText(expression.degree, 'degree');
        root.children.push(mathElement(context, 'rad', [], [
            ...(degree === undefined
                ? [mathElement(context, 'radPr', [], [mathElement(context, 'degHide', [mathAttribute(context, 'val', '1')])])]
                : []),
            mathElement(context, 'deg', [], degree === undefined ? [] : [mathTextRun(context, degree)]),
            mathElement(context, 'e', [], argument(expression.radicand, 'radicand')),
        ]));
    }
    else if (expression.kind === 'superscript') {
        root.children.push(mathElement(context, 'sSup', [], [
            mathElement(context, 'e', [], argument(expression.base,'base')),
            mathElement(context, 'sup', [], argument(expression.superscript,'superscript')),
        ]));
    }
    else if (expression.kind === 'subscript') {
        root.children.push(mathElement(context, 'sSub', [], [
            mathElement(context, 'e', [], argument(expression.base,'base')),
            mathElement(context, 'sub', [], argument(expression.subscript,'subscript')),
        ]));
    }
    else if (expression.kind === 'matrix') {
        const rows = validatedMathMatrix(expression.rows);
        root.children.push(mathElement(context, 'm', [], rows.map((row) => mathElement(context, 'mr', [], row.map((cell) => mathElement(context, 'e', [], [mathTextRun(context, cell)]))))));
    }
    else if (expression.kind === 'nary') {
        const character = ['∑','∏','∐','∫','∬','∭','∮','∯','∰','⋃','⋂','⋁','⋀','⨁','⨂'].includes(expression.operator)
            ? expression.operator : expression.operator === 'sum' ? '∑' : expression.operator === 'product' ? '∏' : '∫';
        root.children.push(mathElement(context, 'nary', [], [
            mathElement(context, 'naryPr', [], [val('chr',character),...(expression.placement ? [
                val('limLoc',expression.placement==='stack'?'undOvr':'subSup'),
                val('subHide',expression.lower===undefined?'1':'0'),val('supHide',expression.upper===undefined?'1':'0'),
            ]:[])]),
            mathElement(context, 'sub', [], expression.lower === undefined ? [] : [mathTextRun(context, validatedMathText(expression.lower, 'lower'))]),
            mathElement(context, 'sup', [], expression.upper === undefined ? [] : [mathTextRun(context, validatedMathText(expression.upper, 'upper'))]),
            mathElement(context, 'e', [], argument(expression.operand,'operand')),
        ]));
    }
    else if (expression.kind === 'fence') {
        const {open,close,items}=expression;
        if (![open,close].every(s=>typeof s==='string'&&['','(',')','[',']','{','}','|','‖','⟨','⟩','⌈','⌉','⌊','⌋','⟦','⟧'].includes(s))
            || !isList(items)||!items.length||items.length>16) throw new TypeError('Invalid formula fence');
        root.children.push(mathElement(context,'d',[],[
          mathElement(context,'dPr',[],[val('begChr',open),...(items.length>1?[val('sepChr','|')]:[]),val('endChr',close),val('grow','1')]),
          ...items.map((item: WordMathExpressionEdit)=>mathElement(context,'e',[],argument(item,'fenced expression'))),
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
        const base = mathElement(context, 'e', [], argument(expression.base,'base'));
        if (expression.accent === 'bar') {
            root.children.push(mathElement(context, 'bar', [], [
                mathElement(context, 'barPr', [], [mathElement(context, 'pos', [mathAttribute(context, 'val', expression.position==='bottom'?'bot':'top')])]),
                base,
            ]));
        }
        else {
            const characters = { hat: '̂', tilde: '̃', dot: '̇', doubleDot: '̈', tripleDot:'⃛', vector: '⃗', arrow: '⃗',breve:'̆',check:'̌',acute:'́',grave:'̀',left:'⃖',both:'⃡' };
            if (!Object.hasOwn(characters, expression.accent)) throw new TypeError('Unsupported DOCX equation accent');
            root.children.push(mathElement(context, 'acc', [], [
                mathElement(context, 'accPr', [], [mathElement(context, 'chr', [mathAttribute(context, 'val', characters[expression.accent])])]),
                base,
            ]));
        }
    }
    else if (expression.kind === 'function') {
        root.children.push(mathElement(context, 'func', [], [
            mathElement(context, 'fName', [], argument(expression.name,'function name')),
            mathElement(context, 'e', [], argument(expression.argument,'function argument')),
        ]));
    }
    else if (expression.kind === 'limit') {
        root.children.push(mathElement(context, expression.position === 'lower' ? 'limLow' : 'limUpp', [], [
            mathElement(context, 'e', [], argument(expression.expression,'limit expression')),
            mathElement(context, 'lim', [], argument(expression.limit,'limit condition')),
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
            mathElement(context, 'e', [], argument(expression.expression,'group expression')),
        ]));
    }
    else if (expression.kind === 'subsup') {
        root.children.push(mathElement(context, 'sSubSup', [], [
            mathElement(context, 'e', [], argument(expression.base,'base')),
            mathElement(context, 'sub', [], argument(expression.subscript,'subscript')),
            mathElement(context, 'sup', [], argument(expression.superscript,'superscript')),
        ]));
    }
    else if (expression.kind === 'presubsup') {
        root.children.push(mathElement(context, 'sPre', [], [
            mathElement(context, 'sub', [], [mathTextRun(context, validatedMathText(expression.preSubscript, 'pre-subscript'))]),
            mathElement(context, 'sup', [], [mathTextRun(context, validatedMathText(expression.preSuperscript, 'pre-superscript'))]),
            mathElement(context, 'e', [], argument(expression.base,'base')),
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
        if (!isList(expression.rows) || expression.rows.length < 1 || expression.rows.length > 20) {
            throw new TypeError('DOCX equation array must contain between 1 and 20 rows');
        }
        root.children.push(mathElement(context, 'eqArr', [], expression.rows.map((row) => mathElement(context, 'e', [], [mathTextRun(context, validatedMathText(row, 'equation array row'))]))));
    }
    else if (expression.kind === 'box') {
        root.children.push(mathElement(context, expression.style === 'bordered' ? 'borderBox' : 'box', [], [
            mathElement(context, 'e', [], argument(expression.expression,'boxed expression')),
        ]));
    }
    else {
        const exhaustive: { kind?: string } = expression;
        throw new TypeError(`Unsupported DOCX equation expression: ${exhaustive.kind}`);
    }
    return root;
}

function validatedMathMatrix(rows: readonly (readonly string[])[]): readonly (readonly string[])[] {
    const isMatrix: boolean = isList(rows);
    if (!isMatrix || rows.length < 1 || rows.length > 12) {
        throw new TypeError('DOCX equation matrix must contain between 1 and 12 rows');
    }
    const columnCount = rows[0]?.length ?? 0;
    if (columnCount < 1 || columnCount > 12 || rows.some((row) => !isList(row) || row.length !== columnCount)) {
        throw new TypeError('DOCX equation matrix must contain between 1 and 12 equally sized columns');
    }
    return rows.map((row: readonly string[]) => row.map(cell => validatedMathText(cell, 'matrix cell')));
}

function validateMathDelimiterPair(open: string, close: string): void {
    const pairs = new Map<string, string>([['(', ')'], ['[', ']'], ['{', '}'], ['|', '|'], ['‖', '‖']]);
    if (pairs.get(open) !== close)
        throw new TypeError('DOCX equation delimiter pair is not supported');
}

function mathTextRun(context: WordAstContext, value: string): OoxmlXmlElement {
    const attributes = value.trim() === value ? []
        : [{ name: ooxmlName('xml', 'space', 'http://www.w3.org/XML/1998/namespace'), value: 'preserve' }];
    return mathElement(context, 'r', [], [
        mathElement(context, 't', attributes, value ? [{ kind: 'text', value }] : []),
    ]);
}

function mathElement(context: WordAstContext, localName: string, attributes: OoxmlXmlAttribute[] = [], children: OoxmlXmlNode[] = []): OoxmlXmlElement {
    return ooxmlElement(ooxmlName('m', localName, wordMathNamespace(context)), attributes, children);
}

function mathAttribute(context: WordAstContext, localName: string, value: string): OoxmlXmlAttribute {
    return attribute(ooxmlName('m', localName, wordMathNamespace(context)), value);
}

function wordMathNamespace(context: WordAstContext): string {
    return context.wordNamespace === OOXML_NAMESPACE.strictWordprocessingml
        ? OOXML_NAMESPACE.strictMath
        : OOXML_NAMESPACE.math;
}

function validatedMathText(value: string | undefined, field: string): string {
    if (typeof value !== 'string' || value.length > 1_000_000) {
        throw new TypeError(`DOCX equation ${field} must be text no longer than 1,000,000 characters`);
    }
    return value;
}

function cloneWordElement(element: import('../../wordAnchor.js').WordPlacement, children: OoxmlXmlNode[]): OoxmlXmlElement {
    return {
        kind: 'element',
        name: element.name,
        ...(element.formerAnchor ? { formerAnchor: structuredClone(element.formerAnchor) } : {}),
        attributes: element.attributes.map(({ name, value }) => ({ name, value })),
        children,
    };
}

function cloneOoxmlNode<T extends OoxmlXmlNode | OoxmlXmlAttribute>(node: T): T;
function cloneOoxmlNode(node: OoxmlXmlNode | (OoxmlXmlAttribute & { kind?: never })): OoxmlXmlNode | OoxmlXmlAttribute {
    if (node.kind !== 'element')
        return { ...node };
    return cloneWordElement(node, node.children.map(cloneOoxmlNode));
}

function wordVisibleTextLength(node: OoxmlXmlNode | OoxmlXmlParent): number {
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
        const extended=extendedSymbol(node);
        if (extended) return extended.character.length;
        if (isWord(node, 'sym'))
            return wordSymbolCharacter(getOoxmlAttribute(node, node.name.namespaceUri, 'char')).length;
        if (isWord(node, 'commentReference'))
            return 0;
    }
    return node.children.reduce((total, child) => total + wordVisibleTextLength(child), 0);
}

const isMathRoot = isWordMathRoot;

function isMathTextElement(element: OoxmlXmlElement): boolean {
    return (element.name.namespaceUri === OOXML_NAMESPACE.math
        || element.name.namespaceUri === OOXML_NAMESPACE.strictMath)
        && element.name.localName === 't';
}

function isWordTextElement(element: OoxmlXmlElement): boolean {
    return isWord(element, 't') || isWord(element, 'delText') || isWord(element, 'instrText') || isWord(element, 'delInstrText');
}

function removeWordCommentAnchors(parent: OoxmlXmlParent, wordNamespace: string, id: string): void {
    for (let index = parent.children.length - 1; index >= 0; index -= 1) {
        const child = itemAt(parent.children, index);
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
            && (child.children as OoxmlXmlElement[]).every((node: OoxmlXmlElement) => node.kind === 'element'
                && node.name.namespaceUri === wordNamespace
                && node.name.localName === 'rPr');
        if (isAnchor || emptyReferenceRun)
            parent.children.splice(index, 1);
    }
}

function findRelatedWordPart(partChanges: WordPartChanges, sourcePartPath: string, relationshipType: Pick<RegExp, 'test'>): string | undefined {
    const resolvePart = createOoxmlPartLookup(partChanges);
    const relationshipsPath = resolvePart(relationshipPartPath(sourcePartPath));
    if (!relationshipsPath)
        return undefined;
    const document = partChanges.inspect(relationshipsPath);
    const root = document.children.find((node): node is OoxmlXmlElement => node.kind === 'element' && node.name.localName === 'Relationships');
    let missingPart: string | undefined;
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

function validatedTextOffset(value: number, maximum: number, name: string): number {
    if (!Number.isSafeInteger(value) || value < 0 || value > maximum) {
        throw new TypeError(`DOCX ${name} must be an integer between 0 and ${maximum}`);
    }
    return value;
}

// Validate both sides of each independent range. A drag may carry nested
// ranges, but must not cut one, insert into another, or strand a reference.
function checkInlineMoveRanges(context: WordAstContext, paragraph: OoxmlXmlElement, fromSource: boolean, toTarget: boolean, command: WordCommand<'word.moveText'>, trackChanges: boolean, fixed: Set<OoxmlXmlElement>) {
    const names = ['bookmarkStart', 'bookmarkEnd', 'commentRangeStart', 'commentRangeEnd', 'commentReference'];
    const markers = names.flatMap(name => findOoxmlElements(paragraph, context.wordNamespace, name));
    if (!markers.length) return;
    const invalid: () => never = () => { throw new Error('Move complete DOCX bookmarks and comment ranges with their references without tracking changes'); };
    if (trackChanges) invalid();
    type InlineRange = { comment:boolean; start?:number; end?:number; reference?:number; startNode?:OoxmlXmlElement; endNode?:OoxmlXmlElement };
    const ranges = new Map<string, InlineRange>();
    const pending = new Set(markers);
    let offset = 0;
    function remember(node: OoxmlXmlElement) {
        const id = getOoxmlAttribute(node, context.wordNamespace, 'id');
        const name = node.name.localName;
        const comment = name.startsWith('comment');
        const key = (comment ? 'comment:' : 'bookmark:') + id;
        const range: InlineRange = ranges.get(key) ?? { comment };
        const role = name.endsWith('Start') ? 'start' : name.endsWith('End') ? 'end' : 'reference';
        if (!id || range[role] !== undefined) invalid();
        range[role] = offset;
        if (!comment && role==='start') range.startNode=node;
        if (!comment && role==='end') range.endNode=node;
        pending.delete(node);
        ranges.set(key, range);
    }
    for (const child of childOoxmlElements(paragraph)) {
        if (pending.has(child)) remember(child);
        else if (isWord(child,'r')) {
            const reference = directWordChild(child,'commentReference');
            if (reference) {
                if (childOoxmlElements(child).some(item => item !== reference && !isWord(item,'rPr'))) invalid();
                remember(reference);
            }
        }
        offset += wordVisibleTextLength(child);
    }
    if (pending.size) invalid();
    const { startOffset, endOffset, targetOffset } = command;
    for (const { start, end, reference, comment, startNode, endNode } of ranges.values()) {
        if (start === undefined || end === undefined || start > end || comment && reference !== end) invalid();
        // Reordering entirely inside one bookmark keeps its extent. Leave
        // either coincident edge at its original position, outside the cut.
        if (!comment && fromSource && toTarget && start <= startOffset && endOffset <= end
            && start <= targetOffset && targetOffset < end) {
            // A drop on an unshared start stays inside. A drop on the end
            // can shorten the bookmark, so keep the existing refusal there.
            if (start === targetOffset) {
                for (const other of ranges.values()) {
                    if (other.startNode === startNode) continue;
                    if (other.start === undefined || other.end === undefined || other.start <= (other.comment ? start : end) && start <= other.end) invalid();
                }
            }
            if (!startNode || !endNode) invalid();
            fixed.add(startNode);
            fixed.add(endNode);
            continue;
        }
        if (fromSource && start < endOffset && end > startOffset && (start < startOffset || end > endOffset)) invalid();
        if (toTarget && start < targetOffset && targetOffset < end) invalid();
    }
    if (!fixed.size) return;
    // Require one unambiguous, ordinary pair in the original part. A column
    // range or displaced boundary cannot be interpreted as a text interval.
    const ns = context.wordNamespace;
    const id = (node: OoxmlXmlElement) => Number(getOoxmlAttribute(node, ns, 'id'));
    const name = (node: OoxmlXmlElement) => getOoxmlAttribute(node, ns, 'name')?.toLowerCase();
    const starts = findOoxmlElements(context.root, ns, 'bookmarkStart');
    const ends = findOoxmlElements(context.root, ns, 'bookmarkEnd');
    for (const node of fixed) {
        if (getOoxmlAttribute(node, ns, 'displacedByCustomXml') !== undefined) invalid();
        if (isWord(node, 'bookmarkEnd')) continue;
        const key = id(node), label = name(node);
        if (!/^\d+$/u.test(getOoxmlAttribute(node, ns, 'id') ?? '') || key > 2_147_483_647 || !label?.trim()
            || getOoxmlAttribute(node, ns, 'colFirst') !== undefined
            || getOoxmlAttribute(node, ns, 'colLast') !== undefined
            || starts.some(other => other !== node && (id(other) === key || name(other) === label))
            || ends.filter(other => id(other) === key).length !== 1) invalid();
    }
}

// The generic splitter leaves zero-width markers on the left. At either
// selection boundary and at the destination, starts belong to the right.
// Keep collapsed markers paired, and preserve their original document order.
function alignMoveEdge(context: WordAstContext, left: OoxmlXmlNode[], right: OoxmlXmlNode[], fixed: Set<OoxmlXmlElement>) {
    const transferred: OoxmlXmlElement['children'][number][] = [];
    const closed = new Set<string>();
    for (let i = left.length - 1; i >= 0 && !wordVisibleTextLength(itemAt(left, i)); i--) {
        const node = itemAt(left, i);
        if (node.kind !== 'element') continue;
        const name = node.name.localName;
        if (!['bookmarkStart','bookmarkEnd','commentRangeStart','commentRangeEnd'].includes(name)
            || node.name.namespaceUri !== context.wordNamespace) continue;
        const key = name.replace(/(?:Start|End)$/u,'') + ':' + getOoxmlAttribute(node,context.wordNamespace,'id');
        if (fixed.has(node)) {
            if (name === 'bookmarkEnd') transferred.push(...left.splice(i,1));
        } else if (name.endsWith('End')) closed.add(key);
        else if (!closed.has(key)) transferred.push(...left.splice(i,1));
    }
    if (transferred.length) right.unshift(...transferred.reverse());
}

function moveWordText(context: WordAstContext, command: Extract<WordDocumentEditCommand, { kind: 'word.moveText' }>, trackChanges: boolean): void {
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
    if (source !== target && findParent(context.root, source) !== findParent(context.root, target)) {
        throw new Error('DOCX text move must stay in one block container');
    }
    const fixed = new Set<OoxmlXmlElement>();
    for (const paragraph of new Set([source, target])) {
        if (wordParagraphHasUnresolvedTextRevision(context, paragraph)) {
            throw new Error('DOCX move touches a paragraph with unresolved text revisions');
        }
        if (['sdt', 'permStart', 'permEnd',
            'footnoteReference', 'endnoteReference', 'fldChar', 'fldSimple'].some(name =>
                findOoxmlElements(paragraph, context.wordNamespace, name).length)) {
            throw new Error('DOCX text move touches a protected control, note or field');
        }
        checkInlineMoveRanges(context, paragraph, paragraph === source, paragraph === target, command, trackChanges, fixed);
    }
    const sourcePrefix = splitWordChildrenAtOffset(context, source.children, startOffset);
    const sourceSelection = splitWordChildrenAtOffset(context, sourcePrefix.after, endOffset - startOffset);
    alignMoveEdge(context, sourcePrefix.before, sourceSelection.before, fixed);
    alignMoveEdge(context, sourceSelection.before, sourceSelection.after, fixed);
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
            alignMoveEdge(context, destination.before, destination.after, fixed);
            source.children = [...destination.before, ...movedNodes, ...destination.after];
        }
        else {
            source.children = remainingSource;
            const destination = splitWordChildrenAtOffset(context, target.children, targetOffset);
            alignMoveEdge(context, destination.before, destination.after, fixed);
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
    const moveRangeStart = (kind: 'moveFrom' | 'moveTo', id: string) => wordElement(context, `${kind}RangeStart`, [
        wordAttribute(context, 'id', id),
        wordAttribute(context, 'author', author),
        wordAttribute(context, 'date', date),
        wordAttribute(context, 'name', moveName),
    ]);
    const moveRangeEnd = (kind: 'moveFrom' | 'moveTo', id: string) => wordElement(context, `${kind}RangeEnd`, [wordAttribute(context, 'id', id)]);
    const moveRevision = (kind: 'moveFrom' | 'moveTo', id: string, nodes: readonly OoxmlXmlNode[]) => wordElement(context, kind, [
        wordAttribute(context, 'id', id),
        wordAttribute(context, 'author', author),
        wordAttribute(context, 'date', date),
    ], nodes.map(cloneOoxmlNode));
    const sourceRevisionNodes: OoxmlXmlNode[] = [
        moveRangeStart('moveFrom', sourceRangeId),
        moveRevision('moveFrom', sourceRevisionId, selectedNodes),
        moveRangeEnd('moveFrom', sourceRangeId),
    ];
    const targetRevisionNodes: OoxmlXmlNode[] = [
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

function moveWordParagraphs(context: WordAstContext, command: Extract<WordDocumentEditCommand, { kind: 'word.moveParagraphs' }>, trackChanges: boolean): void {
    if (command.paragraphIds.length === 0 || command.paragraphIds.length > 10_000) {
        throw new TypeError('DOCX paragraph move must contain between 1 and 10,000 paragraphs');
    }
    const normalizedIds = new Set<string>();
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
    const parent = findParent(context.root, itemAt(sourceParagraphs, 0));
    if (!parent
        || sourceParagraphs.some((paragraph) => findParent(context.root, paragraph) !== parent)
        || findParent(context.root, target) !== parent) {
        throw new Error('DOCX paragraph move source and target must share one block container');
    }
    const sourceSet = new Set<OoxmlXmlNode>(sourceParagraphs);
    const sourceIndexes = sourceParagraphs.map((paragraph) => parent.children.indexOf(paragraph)).sort((a, b) => a - b);
    const firstIndex = itemAt(sourceIndexes, 0);
    const lastIndex = itemAt(sourceIndexes, sourceIndexes.length - 1);
    const interveningBlocks = parent.children.slice(firstIndex, lastIndex + 1).filter((node): node is OoxmlXmlElement => node.kind === 'element' && !sourceSet.has(node));
    if (interveningBlocks.length > 0) {
        throw new Error('DOCX paragraph move source paragraphs must be contiguous block siblings');
    }
    if (!trackChanges) {
        const orderedParagraphs = sourceIndexes.map((index) => itemAt(parent.children, index));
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
    const rangeStart = (kind: 'moveFrom' | 'moveTo', id: string) => wordElement(context, `${kind}RangeStart`, [
        wordAttribute(context, 'id', id),
        wordAttribute(context, 'author', author),
        wordAttribute(context, 'date', date),
        wordAttribute(context, 'name', moveName),
    ]);
    const rangeEnd = (kind: 'moveFrom' | 'moveTo', id: string) => wordElement(context, `${kind}RangeEnd`, [wordAttribute(context, 'id', id)]);
    const sourceStart = rangeStart('moveFrom', sourceRangeId);
    const sourceEnd = rangeEnd('moveFrom', sourceRangeId);
    parent.children.splice(firstIndex, 0, sourceStart);
    parent.children.splice(parent.children.indexOf(itemAt(sourceParagraphs, sourceParagraphs.length - 1)) + 1, 0, sourceEnd);
    const destinationParagraphs = sourceParagraphs.map((paragraph) => {
        markMovedParagraph(context, paragraph, 'moveFrom', nextId, author, date);
        const destination = cloneOoxmlNode(paragraph);
        reidentifyWordText(destination);
        replaceMovedParagraphKind(context, destination, 'moveFrom', 'moveTo', nextId, author, date);
        return destination;
    });
    const targetIndex = parent.children.indexOf(target) + (command.position === 'after' ? 1 : 0);
    parent.children.splice(targetIndex, 0, rangeStart('moveTo', targetRangeId), ...destinationParagraphs, rangeEnd('moveTo', targetRangeId));
}

function wordParagraphHasUnresolvedTextRevision(context: WordAstContext, paragraph: OoxmlXmlElement): boolean {
    return ['ins', 'del', 'moveFrom', 'moveTo', 'moveFromRangeStart', 'moveToRangeStart']
        .some((name) => findOoxmlElements(paragraph, context.wordNamespace, name).length > 0);
}

function markMovedParagraph(context: WordAstContext, paragraph: OoxmlXmlElement, kind: 'moveFrom' | 'moveTo', nextRevisionId: () => string, author: string, date: string): void {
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
