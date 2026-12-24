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
import { optionalField, isList } from '@mokrew/contracts/field-values';
import type { WordAstContext, WordCommand, WordPartChanges } from '../../wordTypes.js';
import type { OoxmlDraftEntries, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { bandDefaults } from '../../compatibility/tableBands.js';
import { newWordPart } from '../../ast/wordNodes.js';
import path from 'node:path';
import { OOXML_NAMESPACE, childOoxmlElements, decodeOoxmlXmlSource, getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { effectiveWordStyleParent } from '../../styleInheritance.js';
import { cloneOoxmlNode, findRelatedWordPart } from './wordDocumentEditor.part03.js';
import { patchWordPropertyValue } from './wordDocumentEditor.part06.js';
import { patchParagraphFormat } from './wordDocumentEditor.part05.js';
import { directWordChild, ensureContentTypeOverride, ensureNamespace, ensurePartRelationship, ensureWordChild,
    isWord, patchToggleChild, patchValChild, removeDirectWordChild, removeNode, wordAttribute, wordElement } from './wordDocumentEditor.part09.js';
import { patchRunProperties, validateWordRunFormat } from './runFormatting.js';

const styleCommands = new Set(['word.createStyle', 'word.updateStyle', 'word.deleteStyle']);
const styleTypes = new Set(['paragraph', 'character', 'table', 'numbering']);
const styleOrder = ['name', 'aliases', 'basedOn', 'next', 'link', 'autoRedefine', 'hidden', 'uiPriority', 'semiHidden',
    'unhideWhenUsed', 'qFormat', 'locked', 'personal', 'personalCompose', 'personalReply', 'rsid', 'pPr', 'rPr', 'tblPr', 'trPr', 'tcPr', 'tblStylePr'];
const runKeys = new Map([['fontFamily', ['rFonts']], ['fontSize', ['sz', 'szCs']], ['bold', ['b', 'bCs']],
    ['complexScriptFontSize',['szCs']],
    ['italic', ['i', 'iCs']], ['color', ['color']], ['strike', ['strike', 'dstrike']],
    ['underlineStyle', ['u']], ['characterSpacing', ['spacing']], ['highlightName', ['highlight']], ['verticalAlign', ['vertAlign']]]);
const paragraphKeys = new Set(['alignment', 'spaceBefore', 'spaceAfter', 'lineSpacing', 'lineRule', 'leftIndent', 'rightIndent',
    'firstLineIndent', 'hangingIndent', 'bidi', 'keepWithNext', 'keepLines', 'widowControl', 'pageBreakBefore', 'outlineLevel']);
const references = new Set(['pStyle', 'rStyle', 'tblStyle', 'basedOn', 'next', 'link', 'styleLink', 'numStyleLink']);

export const isWordStyleEdit = <T extends {kind:string}>(command: T):command is T & {kind:'word.createStyle' | 'word.updateStyle' | 'word.deleteStyle'} => styleCommands.has(command.kind);

export function editWordStyles(entries: OoxmlDraftEntries, context: WordAstContext, command: WordCommand<'word.createStyle' | 'word.updateStyle' | 'word.deleteStyle'>) {
    const primary = openStyles(context, false, command.kind === 'word.createStyle');
    if (!primary) throw new Error('DOCX document has no style definitions');
    const companion = openStyles(context, true, false);
    const parts = companion ? [primary, companion] : [primary];
    const graph = new Map(primary.nodes);
    const creating = command.kind === 'word.createStyle';
    const name = command.name !== undefined || creating ? styleName(command.name) : undefined;
    const id = validateId(command.styleId ?? (creating && name !== undefined ? allocateStyleId(name, parts) : undefined));
    const selected = graph.get(id);
    for (const key of [id, command.basedOn, command.next, command.link, selected && childValue(selected, 'link')]) {
        if (key && parts.some(part => part.duplicates.has(key))) {
            throw Object.assign(new Error('DOCX style identifier is ambiguous: ' + key),
                {code: 'docx-ambiguous-style', styleId: key});
        }
    }
    if (creating && parts.some(part => part.nodes.has(id))) throw new Error(`DOCX style identifier already exists: ${id}`);
    if (!creating && !selected) throw new Error(`DOCX style was not found: ${id}`);
    if (command.kind === 'word.deleteStyle') {
        if (parts.some(part => value(part.nodes.get(id), 'default') && !['0', 'false', 'off'].includes(value(part.nodes.get(id), 'default') ?? ''))) {
            throw new Error('The default DOCX style is in use');
        }
        if (!['1', 'true', 'on'].includes(value(selected, 'customStyle') ?? '')) {
            throw new Error('The built-in DOCX style is in use: ' + id);
        }
        const reference = styleReference(entries, context.partChanges, parts, id, childValue(selected, 'name'));
        if (reference) throw new Error(reference);
        for (const part of parts) {
            const node = part.nodes.get(id);
            if (node) { removeNode(part.root, node); commitStylePart(part) }
        }
        return;
    }

    const type = creating ? command.styleType ?? 'paragraph' : value(selected, 'type');
    if (!type || !styleTypes.has(type) || !creating && command.styleType !== undefined && command.styleType !== type) {
        throw new TypeError('DOCX style types cannot be changed');
    }
    if (name !== undefined && [...graph].some(([other, node]) => other !== id && value(node, 'type') === type
        && fold(childValue(node, 'name') ?? other) === fold(name))) throw new Error(`DOCX style name already exists: ${name}`);
    const summaries = new Map([...graph].map(([id, node]) => [id, {type:value(node,'type'),...optionalField('basedOn',childValue(node,'basedOn'))}]));
    summaries.set(id, {type,...optionalField('basedOn',command.basedOn === undefined ? childValue(selected,'basedOn') : command.basedOn ?? undefined)});
    checkRelations(graph, summaries, id, type, command);
    validateFormat(type, command);

    const linked = command.link === undefined ? undefined : childValue(selected, 'link');
    for (const part of parts) {
        const previous = part.nodes.get(id);
        const source = previous ?? (creating ? wordElement(part.context, 'style', [wordAttribute(part.context, 'type', type),
            wordAttribute(part.context, 'styleId', id), wordAttribute(part.context, 'customStyle', '1')]) : copyStyleInto(part, selected));
        if (!previous && creating) { part.root.children.push(source); part.nodes.set(id, source) }
        for (const reference of [command.basedOn, command.next, command.link]) {
            if (typeof reference === 'string' && reference !== id && !part.nodes.has(reference)) copyStyleInto(part, graph.get(reference));
        }
        const original = JSON.stringify(source);
        patchStyle(part.context, source, command, name);
        if (linked && linked !== command.link) {
            const partner = part.nodes.get(linked);
            if (partner && childValue(partner, 'link') === id) patchStyleValue(part.context, partner, 'link', null);
        }
        if (typeof command.link === 'string') {
            const partner = part.nodes.get(command.link);
            if (partner) patchStyleValue(part.context, partner, 'link', id);
        }
        if (!previous || JSON.stringify(source) !== original || command.link !== undefined) commitStylePart(part);
    }
}

type StylePart = NonNullable<ReturnType<typeof openStyles>>;

function openStyles(context: WordAstContext, companion: boolean, create: boolean) {
    const changes = context.partChanges;
    const ordinary = path.posix.join(path.posix.dirname(context.partPath), 'styles.xml');
    const relation = companion ? findRelatedWordPart(changes, context.partPath, /\/stylesWithEffects$/u)
        : changes.definitionPart('styles', ordinary);
    const partPath = relation ?? (companion || !create ? undefined : ordinary);
    if (!partPath) return undefined;
    const existing = changes.has(partPath);
    if (!existing && !create) throw new Error(`DOCX style definitions part is missing: ${partPath}`);
    const namespace = context.wordNamespace;
    const document = existing ? changes.read(partPath) : newWordPart(namespace, 'styles');
    const root = childOoxmlElements(document).find(node => node.name.namespaceUri === namespace && node.name.localName === 'styles');
    if (!root) throw new Error(`Invalid DOCX style definitions part: ${partPath}`);
    const { nodes, duplicates } = styleIndex(root);
    if (!relation && !companion) {
        const base = namespace === OOXML_NAMESPACE.strictWordprocessingml ? 'http://purl.oclc.org/ooxml/officeDocument/relationships'
            : 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
        ensurePartRelationship(changes, context.partPath, `${base}/styles`, path.posix.relative(path.posix.dirname(context.partPath), partPath), undefined);
    }
    if (!companion && (!relation || !existing)) {
        ensureContentTypeOverride(changes, `/${partPath}`, 'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml');
    }
    return { root, nodes, duplicates, document, partPath, context: { ...context, root, wordPrefix: root.name.prefix || 'w' } };
}

function styleIndex(root: OoxmlXmlElement) {
    const nodes = new Map<string, OoxmlXmlElement>(), duplicates = new Set<string>();
    for (const node of childOoxmlElements(root)) {
        if (!isWord(node, 'style')) continue;
        const id = value(node, 'styleId');
        if (!id) continue;
        if (nodes.has(id)) duplicates.add(id);
        nodes.set(id, node);
    }
    return {nodes, duplicates};
}

function tableStylePath(part: ReturnType<typeof styleIndex>, key: string | undefined) {
    const parents = new Set<OoxmlXmlElement>();
    while (key) {
        const node = part.nodes.get(key);
        if (!node || part.duplicates.has(key) || value(node,'type') !== 'table' || parents.has(node)) return;
        parents.add(node);
        key = childValue(node,'basedOn');
    }
    return [...parents];
}

export function tableStyleDefinitions(context: WordAstContext, table: OoxmlXmlElement) {
    const path = context.partChanges.stylePart;
    if (!path) return;
    const props = directWordChild(table, 'tblPr');
    const id = childValue(props, 'tblStyle');
    if (!id) return [];
    const root = childOoxmlElements(context.partChanges.inspect(path), context.wordNamespace, 'styles')[0];
    if (root) return tableStylePath(styleIndex(root),id);
    return undefined;
}

function commitStylePart(part: StylePart) {
    if (!part.root.name.prefix) ensureNamespace(part.root, part.context.wordPrefix, part.context.wordNamespace);
    part.context.partChanges.write(part.partPath, part.document);
}

function value(node: OoxmlXmlElement | undefined, name: string) { return getOoxmlAttribute(node, node?.name.namespaceUri, name) }
function childValue(node: OoxmlXmlElement | undefined, name: string) { return node ? value(directWordChild(node, name), 'val') : undefined }
function fold(value: string) { return value.normalize('NFKC').toLowerCase() }

function styleName(value: string | undefined) {
    const name = typeof value === 'string' ? value.trim() : '';
    if (!name || name.length > 253 || /[\u0000-\u001f\u007f]/u.test(name)) throw new TypeError('DOCX style name must contain 1 to 253 characters');
    return name;
}

function validateId(value: unknown) {
    if (typeof value !== 'string' || !value || value.length > 253 || /[\u0000-\u001f\u007f]/u.test(value)) throw new TypeError('Invalid DOCX style identifier');
    return value;
}

function allocateStyleId(name: string, parts: readonly StylePart[]) {
    const occupied = new Set(parts.flatMap(part => [...part.nodes.keys()].map(fold)));
    const base = name.normalize('NFKC').replace(/[^\p{L}\p{N}_-]/gu, '').slice(0, 200) || 'Style';
    let suffix = 1;
    let id = base;
    while (occupied.has(fold(id))) id = base + ++suffix;
    return id;
}

function checkRelations(nodes: ReadonlyMap<string, OoxmlXmlElement>, styles: Parameters<typeof effectiveWordStyleParent>[0], id: string, type: string, command: WordCommand<'word.createStyle' | 'word.updateStyle' | 'word.deleteStyle'>) {
    if (command.basedOn !== undefined && command.basedOn !== null) {
        if (!effectiveWordStyleParent(styles, id)) throw new TypeError('A DOCX parent style must have the same type');
        const visited = new Set<string>();
        for (let cursor: string | undefined = id; cursor !== undefined; cursor = effectiveWordStyleParent(styles, cursor)) {
            if (visited.has(cursor)) throw new Error('DOCX style inheritance cycle');
            visited.add(cursor);
        }
    }
    if (command.next !== undefined && command.next !== null && (type !== 'paragraph' || styles.get(command.next)?.type !== 'paragraph')) {
        throw new TypeError('A DOCX following style must be a paragraph style');
    }
    if (command.link !== undefined && command.link !== null) {
        const linked = nodes.get(command.link);
        const other = type === 'paragraph' ? 'character' : type === 'character' ? 'paragraph' : undefined;
        if (!other || value(linked, 'type') !== other) throw new TypeError('A DOCX linked style must pair a paragraph style with a character style');
        const claimed = childValue(linked, 'link');
        if (claimed && claimed !== id) throw new Error('The selected DOCX style is already linked');
    }
    for (const name of ['quickFormat', 'hidden', 'semiHidden'] as const) if (command[name] !== undefined
        && command[name] !== null && typeof command[name] !== 'boolean') throw new TypeError(`Invalid DOCX style property: ${name}`);
}

function validateFormat(type: string, command: WordCommand<'word.createStyle' | 'word.updateStyle' | 'word.deleteStyle'>) {
    if (command.priority != null && !Number.isSafeInteger(command.priority)) {
        throw new TypeError('DOCX style display priority must be an integer');
    }
    if (command.paragraphFormat !== undefined) {
        if (type === 'character' || !command.paragraphFormat || typeof command.paragraphFormat !== 'object' || isList(command.paragraphFormat)) {
            throw new TypeError('DOCX style cannot define paragraph properties');
        }
        const booleans = new Set(['bidi', 'keepWithNext', 'keepLines', 'widowControl', 'pageBreakBefore']);
        for (const [key, value] of Object.entries({...command.paragraphFormat})) {
            if (!paragraphKeys.has(key)) throw new TypeError(`Unsupported DOCX style paragraph property: ${key}`);
            if (value === null) continue;
            if (key === 'alignment' && typeof value==='string' && ['left', 'right', 'center', 'justify', 'distribute', 'start', 'end'].includes(value)) continue;
            if (key === 'lineRule' && typeof value==='string' && ['auto', 'exact', 'atLeast'].includes(value)) continue;
            if (key === 'outlineLevel') {
                if (typeof value==='number' && Number.isInteger(value) && value >= 0 && value <= 9) continue;
                throw new TypeError('DOCX style outline level must be an integer from 0 to 9');
            }
            if (booleans.has(key) && typeof value === 'boolean') continue;
            if (!booleans.has(key) && key !== 'alignment' && key !== 'lineRule' && typeof value==='number' && Number.isFinite(value) && Math.abs(value) <= 1584) continue;
            throw new TypeError(`Invalid DOCX style paragraph property: ${key}`);
        }
    }
    if (command.runFormat !== undefined) {
        if (!command.runFormat || typeof command.runFormat !== 'object' || isList(command.runFormat)) throw new TypeError('Invalid DOCX style font properties');
        const direct = Object.fromEntries(Object.entries(command.runFormat).filter(([key, value]) => value !== null || !runKeys.has(key)));
        if ('clear' in direct) throw new TypeError('DOCX named style changes require specific font properties');
        if (Object.keys(direct).length) validateWordRunFormat(direct);
    }
}

function patchStyle(context: WordAstContext, style: OoxmlXmlElement, command: WordCommand<'word.createStyle' | 'word.updateStyle' | 'word.deleteStyle'>, name: string | undefined) {
    patchStyleValue(context, style, 'name', name);
    for (const key of ['basedOn', 'next', 'link'] as const) patchStyleValue(context, style, key, command[key]);
    if (command.priority !== undefined) {
        patchValChild(context, style, 'uiPriority', command.priority === null ? null : String(command.priority));
        // A producer may have put this after semiHidden or qFormat. Only
        // reposition the requested property, keeping unrelated nodes in place.
        reorderStyleChild(style, 'uiPriority');
    }
    for (const [key, name] of [['quickFormat', 'qFormat'], ['hidden', 'hidden'], ['semiHidden', 'semiHidden']] as const) {
        if (command[key] !== undefined) {
            const before = directWordChild(style, name);
            patchToggleChild(context, style, name, command[key]);
            if (!before) reorderStyleChild(style, name);
        }
    }
    if (command.paragraphFormat && Object.keys(command.paragraphFormat).length) {
        const exists = directWordChild(style, 'pPr');
        if (!exists) ensureWordChild(context, style, 'pPr');
        const { outlineLevel, ...format } = command.paragraphFormat;
        patchParagraphFormat(context, style, format);
        if (outlineLevel !== undefined) {
            const properties = directWordChild(style, 'pPr') ?? ensureWordChild(context, style, 'pPr');
            patchValChild(context, properties, 'outlineLvl', outlineLevel === null ? null : String(outlineLevel));
        }
        if (!exists) reorderStyleChild(style, 'pPr');
    }
    if (command.runFormat && Object.keys(command.runFormat).length) {
        const previous = directWordChild(style, 'rPr');
        const node = previous ?? ensureWordChild(context, style, 'rPr');
        const filtered = Object.fromEntries(Object.entries(command.runFormat).filter(([key, value]) => value !== null || !runKeys.has(key)));
        for (const [key, value] of Object.entries(command.runFormat)) {
            if (value === null) for (const name of runKeys.get(key) ?? []) removeDirectWordChild(node, name);
        }
        patchRunProperties(context, node, filtered);
        // A fontSize write sets both sizes. A style may deliberately leave
        // the complex script value to its parent even when sz is explicit.
        if (command.runFormat.complexScriptFontSize === null) removeDirectWordChild(node, 'szCs');
        if (!node.children.length && !node.attributes.length) removeNode(style, node);
        else if (!previous) reorderStyleChild(style, 'rPr');
    }
}

function patchStyleValue(context: WordAstContext, style: OoxmlXmlElement, name: string, value: string | null | undefined) {
    if (value === undefined) return;
    const existed = directWordChild(style, name);
    patchValChild(context, style, name, value);
    if (!existed) reorderStyleChild(style, name);
}

function reorderStyleChild(style: OoxmlXmlElement, name: string | undefined) {
    if (name === undefined) return;
    const node = directWordChild(style, name);
    if (!node) return;
    const following = style.children.find((candidate): candidate is OoxmlXmlElement => candidate.kind === 'element' && candidate.name.namespaceUri === style.name.namespaceUri
        && styleOrder.indexOf(candidate.name.localName) > styleOrder.indexOf(name));
    if (!following || style.children.indexOf(node) < style.children.indexOf(following)) return;
    removeNode(style, node);
    style.children.splice(style.children.indexOf(following), 0, node);
}

function copyStyleInto(part: StylePart, source: OoxmlXmlElement | undefined) {
    const id = value(source, 'styleId');
    if (!id || !source) throw new Error('DOCX style definition was not found');
    const existing = part.nodes.get(id);
    if (existing) return existing;
    const clone = cloneOoxmlNode(source);
    const prefixes = new Map<string, string>();
    const collect = (element: OoxmlXmlElement) => {
        for (const name of [element.name, ...element.attributes.map(attribute => attribute.name)]) {
            if (name.prefix && !['xml', 'xmlns'].includes(name.prefix)) prefixes.set(name.prefix, name.namespaceUri);
        }
        for (const child of childOoxmlElements(element)) collect(child);
    };
    collect(clone);
    for (const [prefix, namespace] of prefixes) ensureNamespace(clone, prefix, namespace);
    if (!clone.name.prefix) setOoxmlAttribute(clone, ooxmlName('', 'xmlns', OOXML_NAMESPACE.xmlns), clone.name.namespaceUri);
    part.root.children.push(clone);
    part.nodes.set(id, clone);
    return clone;
}

export function ensureTableStyleBands(context: WordAstContext, table: OoxmlXmlElement, look: import('../../wordTypes.js').WordTablePropertiesEdit['look']) {
    const definition = directWordChild(table, 'tblPr');
    const defaults = bandDefaults(look,definition);
    if (!defaults) return;
    const ref = directWordChild(definition, 'tblStyle');
    const id = value(ref, 'val');
    if (!id) return;
    const primary = openStyles(context, false, false);
    if (!primary?.nodes.has(id)) return;
    const other = openStyles(context, true, false);
    const parts = other?.nodes.has(id) ? [primary, other] : [primary];
    const pending: ({part: StylePart; style: OoxmlXmlElement} & ReturnType<typeof defaults>[number])[] = [];
    for (const part of parts) {
        const style = part.nodes.get(id);
        if (!style) return;
        if (value(style, 'default') && !['0','off','false'].includes(value(style, 'default') ?? '')) return;
        const parents = tableStylePath(part,id);
        if (!parents) return;
        for (const item of defaults(parents)) pending.push({part,style,...item});
    }
    if (!pending.length) return;
    // An explicit band selection may make the implicit one-row/column
    // default portable. It must never change another table or derived style.
    if (styleReference(context.entries, context.partChanges, parts, id, childValue(primary.nodes.get(id),'name'),
        {document:context.document,partPath:context.partPath,...optionalField('ref', ref)})) return;
    for (const {part,style,field,period} of pending) {
        const props = ensureWordChild(part.context,style,'tblPr');
        reorderStyleChild(style,'tblPr');
        patchWordPropertyValue(part.context,props,field,period,'val');
    }
    for (const part of new Set(pending.map(item=>item.part))) commitStylePart(part);
}

function styleReference(entries: OoxmlDraftEntries, changes: WordPartChanges, parts: readonly StylePart[], id: string, name: string | undefined, owner?: Pick<WordAstContext,'document'|'partPath'> & {ref?:OoxmlXmlElement}) {
    const parsed = new Map(parts.map(part => [part.partPath, part]));
    for (const partPath of changes.keys()) {
        const current = parsed.get(partPath);
        let document = partPath === owner?.partPath ? owner.document : current?.document ?? changes.peek(partPath);
        if (!document) {
            if (!/\.xml$/iu.test(partPath)) continue;
            const bytes = entries.get(partPath);
            if (!bytes) continue;
            const source = decodeOoxmlXmlSource(bytes);
            if (!source.includes(OOXML_NAMESPACE.wordprocessingml) && !source.includes(OOXML_NAMESPACE.strictWordprocessingml)) continue;
            document = changes.inspect(partPath);
        }
        const target = current?.nodes.get(id);
        const pending = childOoxmlElements(document);
        let instructions = '';
        while (pending.length) {
            const node = pending.pop();
            if (!node) break;
            if (node === target || node === owner?.ref) continue;
            if (isWord(node, node.name.localName)) {
                if (references.has(node.name.localName) && value(node, 'val') === id) return `DOCX style is in use: ${id}`;
                if (isWord(node, 'fldSimple')) instructions += '\n' + (value(node, 'instr') ?? '');
                if (isWord(node, 'instrText')) instructions += node.children.filter(child => child.kind === 'text').map(child => child.value).join('');
            }
            // Keep instruction runs in their original order for split field codes.
            pending.push(...childOoxmlElements(node).reverse());
        }
        if (name && /\b(?:STYLEREF|TOC)\b/iu.test(instructions) && fold(instructions).includes(fold(name))) {
            return `DOCX style is referenced by a field: ${id}`;
        }
    }
    return undefined;
}
