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
import { itemAt } from '@mokrew/contracts/field-values';
import type {
  ResolvedWordCustomXmlBinding, WordCustomXmlSelection, WordCustomXmlStore, WordCustomXmlStoreSummary,
  XPathStep,
} from '../wordTypes.js';
import type {
  OfficePackage, OoxmlQualifiedName, OoxmlXmlAttribute, OoxmlXmlDocument, OoxmlXmlElement,
  OoxmlXmlParent,
} from '@mokrew/document/opc/ooxml/index';
import { childOoxmlElements, getOoxmlAttribute, parseOoxmlXml, } from '@mokrew/document/opc/ooxml/index';
import { parseRelationships } from '@mokrew/document/opc/projection/xml';
const storeNamespaces = new Set([
    'http://schemas.openxmlformats.org/officeDocument/2006/customXml',
    'http://purl.oclc.org/ooxml/officeDocument/customXml',
]);
export function parseWordCustomXmlStores(pkg: OfficePackage, readData = (partPath: string) => readWordCustomXmlPart(pkg, partPath)): WordCustomXmlStore[] {
    return pkg.parts()
        .filter((partPath) => /^customXml\/(?!itemProps)[^/]+\.xml$/iu.test(partPath))
        .sort((left, right) => left.localeCompare(right, undefined, { numeric: true }))
        .flatMap((partPath) => {
        const document = readData(partPath);
        if (!document)
            return [];
        const root = childOoxmlElements(document)[0];
        if (!root)
            return [];
        const propertiesPartPath = [...parseRelationships(pkg, partPath).values()]
            .find(({ type, targetMode }) => targetMode !== 'External' && /\/customXmlProps$/u.test(type))?.target;
        const propertiesDocument = propertiesPartPath && pkg.hasPart(propertiesPartPath) && readData(propertiesPartPath);
        const item = propertiesDocument ? childOoxmlElements(propertiesDocument)[0] : undefined;
        const storeNamespace = item?.name.namespaceUri ?? '';
        const properties = item?.name.localName === 'datastoreItem' && storeNamespaces.has(storeNamespace) ? item : undefined;
        const schemaUris = properties
            ? descendants(properties, storeNamespace, 'schemaRef')
                .flatMap((schema) => {
                const uri = getOoxmlAttribute(schema, storeNamespace, 'uri')
                    ?? getOoxmlAttribute(schema, undefined, 'uri');
                return uri ? [uri] : [];
            })
            : [];
        return [{
                partPath,
                ...(propertiesPartPath ? { propertiesPartPath } : {}),
                ...(properties ? {
                    storeItemId: getOoxmlAttribute(properties, storeNamespace, 'itemID')
                        ?? getOoxmlAttribute(properties, undefined, 'itemID'),
                } : {}),
                schemaUris,
                rootName: root.name.localName,
                rootNamespaceUri: root.name.namespaceUri,
                document,
            }];
    });
}

function readWordCustomXmlPart(pkg: OfficePackage, partPath: string) {
    if (!pkg.hasPart(partPath)) return undefined;
    const part = pkg.readXmlPart?.(partPath);
    if (part) return part.tree;
    const current = pkg.peekXmlTree?.(partPath);
    if (current) return current;
    const source = pkg.readText(partPath);
    return source ? parseOoxmlXml(source, partPath) : undefined;
}

export function summarizeWordCustomXmlStore(store: WordCustomXmlStore, bindingPaths: WeakMap<object,string>): WordCustomXmlStoreSummary {
    return {
        partPath: store.partPath,
        ...(store.propertiesPartPath ? { propertiesPartPath: store.propertiesPartPath } : {}),
        ...(store.storeItemId ? { storeItemId: store.storeItemId } : {}),
        schemaUris: store.schemaUris,
        rootName: store.rootName,
        rootNamespaceUri: store.rootNamespaceUri,
        ...(store.storeItemId ? { bindingTargets: wordXmlBindingTargets(store.document, bindingPaths) } : {}),
    };
}
function wordXmlBindingTargets(document: OoxmlXmlDocument, bindingPaths: WeakMap<object, string>) {
    const targets: {xpath:string;kind:string;value:string}[] = [];
    const prefixes = new Map<string,string>();
    const bindings = (name: OoxmlQualifiedName) => {
        if (!name.namespaceUri) return name.localName;
        if (!prefixes.has(name.namespaceUri)) prefixes.set(name.namespaceUri, 'n' + (prefixes.size + 1));
        return prefixes.get(name.namespaceUri) + ':' + name.localName;
    };
    const add = (xpath: string, value: string, kind: string, node: object) => {
        if (targets.length >= 1024 || xpath.length > 4096) return;
        bindingPaths?.set(node, xpath);
        targets.push({ xpath, value: value.slice(0, 240), kind });
    };
    let examined = 0;
    function walk(parent: OoxmlXmlParent, path: string, depth: number) {
        if (depth > 48 || examined >= 4096 || targets.length >= 1024) return;
        const positions = new Map<string,number>();
        for (const element of childOoxmlElements(parent)) {
            if (++examined > 4096 || targets.length >= 1024) break;
            const name = bindings(element.name);
            const nth = (positions.get(name) ?? 0) + 1;
            positions.set(name, nth);
            const xpath = path + '/' + name + '[' + nth + ']';
            for (const attr of element.attributes) {
                if (attr.name.namespaceUri === 'http://www.w3.org/2000/xmlns/' || attr.name.localName === 'xmlns') continue;
                add(xpath + '/@' + bindings(attr.name), attr.value, 'attribute', attr);
            }
            if (childOoxmlElements(element).length) walk(element, xpath, depth + 1);
            else add(xpath, descendantText(element), 'element', element);
        }
    }
    walk(document, '', 0);
    const prefixMappings = [...prefixes].map(([uri, prefix]) =>
        'xmlns:' + prefix + '=' + (uri.includes('"') ? "'" + uri + "'" : '"' + uri + '"')).join(' ');
    return { prefixMappings, targets };
}

class WordXmlPathError extends Error {}

// Imported controls can carry paths outside the supported XPath subset.
// Preserve the authored cache and expose the reason. Explicit edits still
// use the strict resolver and must have a writable, unambiguous target.
export function inspectWordCustomXmlBinding(stores: WordCustomXmlStore[], binding: Parameters<typeof resolveWordCustomXmlBinding>[1]) {
    try {
        return { resolved: resolveWordCustomXmlBinding(stores, binding) };
    } catch (error) {
        if (!(error instanceof WordXmlPathError)) throw error;
        return { diagnostic: error.message };
    }
}

export function resolveWordCustomXmlBinding(stores: readonly WordCustomXmlStore[], binding: Readonly<{ storeItemId?: string; xpath?: string; prefixMappings?: string }>): ResolvedWordCustomXmlBinding | undefined {
    const xpath = binding.xpath?.trim();
    if (!xpath)
        return undefined;
    const requestedStoreId = normalizedStoreItemId(binding.storeItemId);
    const candidates = requestedStoreId
        ? stores.filter(({ storeItemId }) => normalizedStoreItemId(storeItemId) === requestedStoreId)
        : stores;
    for (const store of candidates) {
        const selections = selectWordCustomXmlNodes(store.document, xpath, binding.prefixMappings);
        if (selections.length > 0)
            return { store, selections };
    }
    return undefined;
}
export function selectWordCustomXmlNodes(document: OoxmlXmlDocument, xpath: string, prefixMappings?: string): WordCustomXmlSelection[] {
    const expression = xpath.trim();
    if (!expression)
        throw new TypeError('DOCX custom XML binding XPath must not be empty');
    const namespaces = parsePrefixMappings(prefixMappings);
    const steps = parseLocationPath(expression);
    let current: Array<OoxmlXmlDocument | OoxmlXmlElement> = [document];
    for (let index = 0; index < steps.length; index += 1) {
        const step = itemAt(steps, index);
        if (step.test.startsWith('@')) {
            if (index !== steps.length - 1)
                throw new WordXmlPathError('DOCX custom XML attribute binding must be the final XPath step');
            const name = step.test.slice(1);
            return current.flatMap((parent) => parent.kind === 'element'
                ? matchingAttributes(parent, name, namespaces).map((attribute) => ({
                    kind: 'attribute',
                    element: parent,
                    attribute,
                }))
                : []);
        }
        if (step.test === 'text()') {
            if (index !== steps.length - 1)
                throw new WordXmlPathError('DOCX custom XML text() binding must be the final XPath step');
            return current.flatMap((parent) => parent.kind === 'element'
                ? [{ kind: 'element', element: parent }]
                : []);
        }
        current = current.flatMap((parent) => {
            const candidates = step.descendant
                ? descendantElements(parent)
                : childOoxmlElements(parent);
            return applyPredicates(candidates.filter((element) => matchesName(element, step.test, namespaces)), step.predicates, namespaces);
        });
    }
    return current.flatMap((node) => node.kind === 'element'
        ? [{ kind: 'element', element: node }]
        : []);
}
export function wordCustomXmlSelectionValue(selection: WordCustomXmlSelection): string {
    if (selection.kind === 'attribute')
        return selection.attribute.value;
    return descendantText(selection.element);
}
export function setWordCustomXmlSelectionValue(selection: WordCustomXmlSelection, value: string): void {
    if (selection.kind === 'attribute') {
        selection.attribute.value = value;
        return;
    }
    if (selection.element.children.some((node) => node.kind === 'element')) {
        throw new Error('DOCX content controls can only write simple-content custom XML elements');
    }
    const firstTextIndex = selection.element.children.findIndex((node) => node.kind === 'text' || node.kind === 'cdata');
    selection.element.children = selection.element.children.filter((node) => node.kind !== 'text' && node.kind !== 'cdata');
    selection.element.children.splice(Math.max(0, firstTextIndex), 0, { kind: 'text', value });
}
export function findWordCustomXmlParent(document: OoxmlXmlDocument, target: OoxmlXmlElement): OoxmlXmlParent | undefined {
    const visit = (parent: OoxmlXmlParent): OoxmlXmlParent | undefined => {
        if (parent.children.includes(target))
            return parent;
        for (const child of parent.children) {
            if (child.kind !== 'element')
                continue;
            const found = visit(child);
            if (found)
                return found;
        }
        return undefined;
    };
    return visit(document);
}
function normalizedStoreItemId(value: string | undefined): string | undefined {
    const normalized = value?.trim().replace(/[{}]/gu, '').toLowerCase();
    return normalized || undefined;
}
function parsePrefixMappings(value: string | undefined): ReadonlyMap<string, string> {
    const output = new Map<string, string>();
    const source = value ?? '';
    const pattern = /xmlns(?::([A-Za-z_][\w.-]*))?\s*=\s*(['"])(.*?)\2/gu;
    for (const match of source.matchAll(pattern))
        output.set(match[1] ?? '', match[3] ?? '');
    return output;
}
function parseLocationPath(expression: string): XPathStep[] {
    if (!expression.startsWith('/') && !expression.startsWith('./') && expression !== '.') {
        throw new WordXmlPathError(`Unsupported DOCX custom XML XPath (location path required): ${expression}`);
    }
    let index = expression.startsWith('.') ? 1 : 0;
    const steps: XPathStep[] = [];
    while (index < expression.length) {
        let descendant = false;
        if (expression[index] === '/') {
            descendant = expression[index + 1] === '/';
            index += descendant ? 2 : 1;
        }
        const start = index;
        let test: string | undefined, predicateStart: number | undefined;
        const predicates: string[] = [];
        const invalid = () => new WordXmlPathError('Invalid DOCX custom XML XPath step: ' + expression.slice(start));
        let quote = '';
        while (index < expression.length) {
            const character = expression.charAt(index);
            if (quote) {
                if (character === quote)
                    quote = '';
            }
            else if (character === '[') {
                if (predicateStart !== undefined) throw invalid();
                test ??= expression.slice(start,index).trim();
                predicateStart=index+1;
            }
            else if (character === ']') {
                if (predicateStart === undefined) throw invalid();
                const predicate=expression.slice(predicateStart,index).trim();
                if (!predicate) throw invalid();
                predicates.push(predicate);
                predicateStart=undefined;
            }
            else if (predicateStart !== undefined) {
                if (character === '"' || character === "'") quote=character;
            }
            else if (character === '/') break;
            else if (test !== undefined && character.trim()) throw invalid();
            index += 1;
        }
        test ??= expression.slice(start,index).trim();
        if (!test || quote || predicateStart !== undefined) throw invalid();
        steps.push({ descendant, test, predicates });
    }
    return steps;
}
function matchesName(element: OoxmlXmlElement, test: string, namespaces: ReadonlyMap<string, string>): boolean {
    if (test === '*')
        return true;
    const separator = test.indexOf(':');
    if (separator < 0)
        return element.name.localName === test && element.name.namespaceUri === '';
    const prefix = test.slice(0, separator);
    const localName = test.slice(separator + 1);
    const namespaceUri = namespaces.get(prefix);
    if (namespaceUri === undefined)
        throw new WordXmlPathError(`DOCX custom XML XPath prefix is not mapped: ${prefix}`);
    return (localName === '*' || element.name.localName === localName) && element.name.namespaceUri === namespaceUri;
}
function matchingAttributes(element: OoxmlXmlElement, test: string, namespaces: ReadonlyMap<string, string>): OoxmlXmlAttribute[] {
    if (test === '*')
        return element.attributes;
    const separator = test.indexOf(':');
    if (separator < 0)
        return element.attributes.filter(({ name }) => name.localName === test && name.namespaceUri === '');
    const prefix = test.slice(0, separator);
    const localName = test.slice(separator + 1);
    const namespaceUri = namespaces.get(prefix);
    if (namespaceUri === undefined)
        throw new WordXmlPathError(`DOCX custom XML XPath prefix is not mapped: ${prefix}`);
    return element.attributes.filter(({ name }) => name.localName === localName && name.namespaceUri === namespaceUri);
}
function applyPredicates(elements: OoxmlXmlElement[], predicates: readonly string[], namespaces: ReadonlyMap<string, string>): OoxmlXmlElement[] {
    let output = elements;
    for (const predicate of predicates) {
        if (/^\d+$/u.test(predicate)) {
            const selected = output[Number(predicate) - 1];
            output = selected ? [selected] : [];
            continue;
        }
        if (predicate === 'last()') {
            output = (output.length > 0 ? [output.at(-1)] : []) as OoxmlXmlElement[];
            continue;
        }
        const position = predicate.match(/^position\(\)\s*=\s*(\d+)$/u);
        if (position) {
            const selected = output[Number(position[1]) - 1];
            output = selected ? [selected] : [];
            continue;
        }
        const equality = predicate.match(/^(@?[A-Za-z_*][\w.*:-]*)\s*=\s*(['"])(.*?)\2$/u);
        if (equality) {
            const [, name = '', , expected = ''] = equality;
            output = output.filter((element) => name.startsWith('@')
                ? matchingAttributes(element, name.slice(1), namespaces).some(({ value }) => value === expected)
                : childOoxmlElements(element)
                    .filter((child) => matchesName(child, name, namespaces))
                    .some((child) => descendantText(child) === expected));
            continue;
        }
        throw new WordXmlPathError(`Unsupported DOCX custom XML XPath predicate: [${predicate}]`);
    }
    return output;
}
function descendantElements(parent: OoxmlXmlParent): OoxmlXmlElement[] {
    const output: OoxmlXmlElement[] = [];
    for (const child of parent.children) {
        if (child.kind !== 'element')
            continue;
        output.push(child, ...descendantElements(child));
    }
    return output;
}
function descendants(parent: OoxmlXmlParent, namespaceUri: string, localName: string): OoxmlXmlElement[] {
    return descendantElements(parent).filter((element) => (element.name.namespaceUri === namespaceUri && element.name.localName === localName));
}
function descendantText(parent: OoxmlXmlElement): string {
    return parent.children.map((node) => {
        if (node.kind === 'text' || node.kind === 'cdata')
            return node.value;
        return node.kind === 'element' ? descendantText(node) : '';
    }).join('');
}
