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
import type { MceContext, OoxmlXmlDocument, OoxmlXmlElement, OoxmlXmlNode } from './types.js';
import { OOXML_NAMESPACE, SUPPORTED_XLSX_NAMESPACES } from './namespaces.js';
import { cloneOoxmlNode, getOoxmlAttribute, isXmlNcName } from './xmlAst.js';
type ChoiceRequirement = { prefix: string; namespace: string | undefined };
type Attribute = OoxmlXmlElement['attributes'][number];
interface CompatibilityOptions {
    validateDirectives?: boolean;
    opaqueSpreadsheetExtensions?: boolean;
    ignorePreservation?: boolean;
    validateOrder?: boolean;
    onElement?: (source: OoxmlXmlElement, copy: OoxmlXmlElement, namespaces: MceContext['namespaces']) => void;
    onScope?: (node: OoxmlXmlElement, namespaces: MceContext['namespaces']) => void;
    onPreserve?: (node: OoxmlXmlElement, attribute?: Attribute) => void;
    onUnknown?: (kind: 'element' | 'attribute', name: OoxmlXmlElement['name'], node: OoxmlXmlElement, attribute?: Attribute) => void;
    onExtensionAttribute?: (node: OoxmlXmlElement, attribute: Attribute, ignorable: MceContext['ignorable']) => void;
    supportsChoice?: (node: OoxmlXmlElement, requires: ChoiceRequirement[]) => boolean;
    onAlternate?: (selection: {
        choices: { requires: ChoiceRequirement[]; supported: boolean }[];
        selected: number | 'fallback' | null;
    }, node: OoxmlXmlElement) => void;
}

const emptyContext: MceContext = {
    namespaces: new Map<string, string>(),
    ignorable: new Set<string>(),
    processContent: new Set<string>(),
    preserveElements: new Set<string>(),
    preserveAttributes: new Set<string>(),
};
export function processMarkupCompatibility(source: OoxmlXmlDocument, supportedNamespaces: ReadonlySet<string>, options: CompatibilityOptions = {}): OoxmlXmlDocument {
    const output: OoxmlXmlDocument = {
        kind: 'document',
        ...(source.declaration ? { declaration: { ...source.declaration } } : {}),
        children: [],
    };
    const initial = options.validateDirectives
        ? { ...emptyContext, namespaces: new Map([['xml', OOXML_NAMESPACE.xml]]) } : emptyContext;
    output.children = processNodes(source.children, initial, supportedNamespaces, options);
    return output;
}
function processNodes(nodes: readonly OoxmlXmlNode[], inherited: MceContext, supportedNamespaces: ReadonlySet<string>, options: CompatibilityOptions): OoxmlXmlNode[] {
    const output: OoxmlXmlNode[] = [];
    for (const node of nodes) {
        if (node.kind !== 'element') {
            output.push(cloneOoxmlNode(node));
            continue;
        }
        // ECMA-376-3 §9.4. The SpreadsheetML extension list is opaque to
        // MCE. It may itself contain directives for a different consumer.
        if ((supportedNamespaces === SUPPORTED_XLSX_NAMESPACES || options.opaqueSpreadsheetExtensions)
            && node.name.localName === 'extLst'
            && (node.name.namespaceUri === OOXML_NAMESPACE.spreadsheetml
                || node.name.namespaceUri === OOXML_NAMESPACE.strictSpreadsheetml)) {
            const copy = cloneOoxmlNode(node);
            options.onElement?.(node, copy, inherited.namespaces);
            output.push(copy);
            continue;
        }
        if (options.validateDirectives && (isMce(node, 'Choice') || isMce(node, 'Fallback')))
            throw new Error('MCE ' + node.name.localName + ' must be a child of AlternateContent');
        const context = contextFor(node, inherited, options.validateDirectives);
        options.onScope?.(node, context.namespaces);
        if (isMce(node, 'AlternateContent')) {
            assertMustUnderstand(node, context, supportedNamespaces, options.validateDirectives);
            output.push(...selectAlternateContent(node, context, supportedNamespaces, options));
            continue;
        }
        const unsupportedIgnorable = context.ignorable.has(node.name.namespaceUri)
            && !supportedNamespaces.has(node.name.namespaceUri);
        // Ignored subtrees are discarded before MustUnderstand is tested.
        // An unwrapped node still participates, even though only its children survive.
        const unwrap = unsupportedIgnorable && matchesQualifiedName(context.processContent, node);
        if (!unsupportedIgnorable || unwrap || supportedNamespaces !== SUPPORTED_XLSX_NAMESPACES)
            assertMustUnderstand(node, context, supportedNamespaces, options.validateDirectives);
        if (unsupportedIgnorable) {
            if (!options.ignorePreservation && matchesQualifiedName(context.preserveElements, node)) {
                options.onPreserve?.(node);
                // Keep the source for round trips, independently of the reading view.
                if (supportedNamespaces !== SUPPORTED_XLSX_NAMESPACES) {
                    output.push(compatibleElement(node, context, supportedNamespaces, options));
                    continue;
                }
            }
            if (unwrap) {
                output.push(...processNodes(node.children, context, supportedNamespaces, options));
            }
            continue;
        }
        if (!supportedNamespaces.has(node.name.namespaceUri) && !context.ignorable.has(node.name.namespaceUri)) {
            options.onUnknown?.('element', node.name, node);
        }
        output.push(compatibleElement(node, context, supportedNamespaces, options));
    }
    return output;
}
function compatibleElement(node: OoxmlXmlElement, context: MceContext, supportedNamespaces: ReadonlySet<string>, options: CompatibilityOptions) {
    const attributes = filterIgnorableAttributes(node.attributes, context, supportedNamespaces, options.ignorePreservation);
    for (const attribute of attributes) {
        const { name } = attribute;
        if (name.prefix) options.onExtensionAttribute?.(node, attribute, context.ignorable);
        if (options.onPreserve && !supportedNamespaces.has(name.namespaceUri) && context.ignorable.has(name.namespaceUri)
            && matchesQualifiedName(context.preserveAttributes, attribute)) options.onPreserve(node, attribute);
        if (name.namespaceUri && name.namespaceUri !== OOXML_NAMESPACE.xml && name.namespaceUri !== OOXML_NAMESPACE.xmlns
            && !supportedNamespaces.has(name.namespaceUri) && !context.ignorable.has(name.namespaceUri)) options.onUnknown?.('attribute', name, node, attribute);
    }
    const projected = { ...node, name: { ...node.name }, attributes: attributes.filter(attribute =>
        supportedNamespaces !== SUPPORTED_XLSX_NAMESPACES || !context.ignorable.has(attribute.name.namespaceUri)
            || supportedNamespaces.has(attribute.name.namespaceUri)).map(attribute => ({ ...attribute, name: { ...attribute.name } })),
        children: processNodes(node.children, context, supportedNamespaces, options) };
    options.onElement?.(node, projected, context.namespaces);
    return projected;
}
function selectAlternateContent(alternateContent: OoxmlXmlElement, context: MceContext, supportedNamespaces: ReadonlySet<string>, options: CompatibilityOptions): OoxmlXmlNode[] {
    const strict = options.validateDirectives ?? false;
    const elements = alternateContent.children.filter((node): node is OoxmlXmlElement => {
        if (node.kind !== 'element') return false;
        if (!strict || node.name.namespaceUri === OOXML_NAMESPACE.markupCompatibility) return true;
        // ECMA-376-3 §7.5 permits ignorable extension elements before,
        // between and after branches. They do not affect the choice index.
        return !contextFor(node, context, strict).ignorable.has(node.name.namespaceUri);
    });
    const choices = elements.filter(element => isMce(element, 'Choice'));
    const fallback = elements.find(element => isMce(element, 'Fallback'));
    if ((options.validateOrder || strict) && (!choices.length || elements.length !== choices.length + Number(Boolean(fallback))
        || fallback && fallback !== elements.at(-1))) throw new Error('MCE AlternateContent must have Choice elements followed by at most one Fallback');
    const branches = choices.map((element) => {
        const branch = contextFor(element, context, strict);
        // An ignorable extension attribute can share this local name.
        // Preserve legacy fallback for older callers on malformed inputs.
        const value = getOoxmlAttribute(element, '', 'Requires')
            ?? (strict ? undefined : getOoxmlAttribute(element, undefined, 'Requires'));
        const required = whitespaceList(value, strict);
        const requires = required.map(prefix => ({ prefix, namespace: branch.namespaces.get(prefix) }));
        if (strict && requires.some(r => r.namespace === OOXML_NAMESPACE.markupCompatibility))
            throw new Error('MCE Choice Requires must not name the markup compatibility namespace');
        if ((options.validateOrder || strict) && (!requires.length || requires.some(value => !value.namespace))) {
            throw new Error('MCE Choice Requires must name declared namespace prefixes');
        }
        return { element, context: branch, requires, supported: requires.length > 0 && requires.every(({ namespace }) => namespace !== undefined && supportedNamespaces.has(namespace))
            && (options.supportsChoice?.(element, requires) ?? true) };
    });
    const chosen = branches.findIndex(branch => branch.supported);
    options.onAlternate?.({ choices: branches.map(({ requires, supported }) => ({ requires, supported })),
        selected: chosen >= 0 ? chosen : fallback ? 'fallback' : null }, alternateContent);
    const fallbackBranch = fallback && (strict || chosen < 0)
        ? { element: fallback, context: contextFor(fallback, context, strict) } : undefined;
    const selected = chosen >= 0 ? branches[chosen] : fallbackBranch;
    if (!selected) return [];
    assertMustUnderstand(selected.element, selected.context, supportedNamespaces, strict);
    return processNodes((selected.element).children, selected.context, supportedNamespaces, options);
}
function contextFor(element: OoxmlXmlElement, inherited: MceContext, strict = false): MceContext {
    const namespaces = new Map(inherited.namespaces);
    for (const attribute of element.attributes) {
        if (attribute.name.namespaceUri !== OOXML_NAMESPACE.xmlns)
            continue;
        const prefix = attribute.name.qualifiedName === 'xmlns' ? '' : attribute.name.localName;
        namespaces.set(prefix, attribute.value);
    }
    const ignorable = new Set(inherited.ignorable);
    for (const prefix of whitespaceList(getOoxmlAttribute(element, OOXML_NAMESPACE.markupCompatibility, 'Ignorable'), strict)) {
        const namespace = namespaces.get(prefix);
        if (!namespace)
            throw new Error(`MCE Ignorable prefix is not declared: ${prefix}`);
        if (strict && namespace === OOXML_NAMESPACE.markupCompatibility)
            throw new Error('MCE Ignorable must not name the markup compatibility namespace');
        ignorable.add(namespace);
    }
    const processContent = new Set(inherited.processContent);
    for (const name of whitespaceList(getOoxmlAttribute(element, OOXML_NAMESPACE.markupCompatibility, 'ProcessContent'), strict)) {
        const pair = expandedName(name, namespaces, 'ProcessContent');
        if (strict) {
            const [uri = '', local = ''] = pair.split('\u0000');
            if (local !== '*' && !isXmlNcName(local)) throw new Error('MCE ProcessContent invalid local name: ' + name);
            if (!ignorable.has(uri)) throw new Error('MCE ProcessContent requires an ignorable namespace: ' + name);
        }
        processContent.add(pair);
    }
    const preserveElements = new Set(inherited.preserveElements);
    for (const name of whitespaceList(getOoxmlAttribute(element, OOXML_NAMESPACE.markupCompatibility, 'PreserveElements'), strict)) {
        preserveElements.add(expandedName(name, namespaces, 'PreserveElements'));
    }
    const preserveAttributes = new Set(inherited.preserveAttributes);
    for (const name of whitespaceList(getOoxmlAttribute(element, OOXML_NAMESPACE.markupCompatibility, 'PreserveAttributes'), strict)) {
        preserveAttributes.add(expandedName(name, namespaces, 'PreserveAttributes'));
    }
    if (strict && (isMce(element, 'AlternateContent') || isMce(element, 'Choice') || isMce(element, 'Fallback'))) {
        for (const { name } of element.attributes) {
            if (name.namespaceUri === OOXML_NAMESPACE.xmlns || name.namespaceUri === OOXML_NAMESPACE.markupCompatibility
                || ignorable.has(name.namespaceUri)) continue;
            if (!name.namespaceUri && name.localName === 'Requires' && isMce(element, 'Choice')) continue;
            throw new Error('MCE ' + element.name.localName + ' invalid attribute: ' + name.qualifiedName);
        }
    }
    return { namespaces, ignorable, processContent, preserveElements, preserveAttributes };
}
function filterIgnorableAttributes(attributes: OoxmlXmlElement['attributes'], context: MceContext, supportedNamespaces: ReadonlySet<string>, ignorePreservation = false): OoxmlXmlElement['attributes'] {
    return attributes.filter((attribute) => {
        if (supportedNamespaces === SUPPORTED_XLSX_NAMESPACES
            && attribute.name.namespaceUri === OOXML_NAMESPACE.markupCompatibility) return false;
        if (attribute.name.namespaceUri === OOXML_NAMESPACE.xmlns
            || attribute.name.namespaceUri === OOXML_NAMESPACE.markupCompatibility
            || !context.ignorable.has(attribute.name.namespaceUri)
            || supportedNamespaces.has(attribute.name.namespaceUri))
            return true;
        return !ignorePreservation && matchesQualifiedName(context.preserveAttributes, { name: attribute.name });
    });
}
function matchesQualifiedName(values: ReadonlySet<string>, node: Pick<OoxmlXmlElement, 'name'>): boolean {
    return values.has(`${node.name.namespaceUri}\u0000${node.name.localName}`) || values.has(`${node.name.namespaceUri}\u0000*`);
}
function expandedName(value: string, namespaces: Map<string, string>, attribute: string) {
    const separator = value.indexOf(':');
    const namespace = separator > 0 && namespaces.get(value.slice(0, separator));
    const localName = value.slice(separator + 1);
    if (!namespace || !localName || localName.includes(':')) {
        throw new Error(`MCE ${attribute} qualified name has an undeclared prefix: ${value}`);
    }
    return `${namespace}\u0000${localName}`;
}
function assertMustUnderstand(element: OoxmlXmlElement, context: MceContext, supportedNamespaces: ReadonlySet<string>, strict = false): void {
    for (const prefix of whitespaceList(getOoxmlAttribute(element, OOXML_NAMESPACE.markupCompatibility, 'MustUnderstand'), strict)) {
        const namespace = context.namespaces.get(prefix);
        if (!namespace)
            throw new Error(`MCE MustUnderstand prefix is not declared: ${prefix}`);
        if (strict && namespace === OOXML_NAMESPACE.markupCompatibility)
            throw new Error('MCE MustUnderstand must not name the markup compatibility namespace');
        if (!supportedNamespaces.has(namespace)) {
            throw new Error(`MCE MustUnderstand namespace is unavailable: ${namespace}`);
        }
    }
}
function isMce(element: OoxmlXmlElement, localName: string): boolean {
    return element.name.namespaceUri === OOXML_NAMESPACE.markupCompatibility
        && element.name.localName === localName;
}
function whitespaceList(value: string | undefined, strict: boolean): string[] {
    return value?.split(strict ? /[ \t\r\n]+/u : /\s+/u).filter(Boolean) ?? [];
}
