// @ts-nocheck
// Ported from Echo Ink Studio echoink.document.opc/src/ooxml/mce.mjs
import { OOXML_NAMESPACE, SUPPORTED_XLSX_NAMESPACES } from './namespaces.js';
import { cloneOoxmlNode, getOoxmlAttribute, } from './xmlAst.js';
const emptyContext = {
    namespaces: new Map(),
    ignorable: new Set(),
    processContent: new Set(),
    preserveElements: new Set(),
    preserveAttributes: new Set(),
};
export function processMarkupCompatibility(source, supportedNamespaces, options = {}) {
    const output = {
        kind: 'document',
        ...(source.declaration ? { declaration: { ...source.declaration } } : {}),
        children: [],
    };
    output.children = processNodes(source.children, emptyContext, supportedNamespaces, options);
    return output;
}
function processNodes(nodes, inherited, supportedNamespaces, options) {
    const output = [];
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
        const context = contextFor(node, inherited);
        options.onScope?.(node, context.namespaces);
        if (isMce(node, 'AlternateContent')) {
            assertMustUnderstand(node, context, supportedNamespaces);
            output.push(...selectAlternateContent(node, context, supportedNamespaces, options));
            continue;
        }
        const unsupportedIgnorable = context.ignorable.has(node.name.namespaceUri)
            && !supportedNamespaces.has(node.name.namespaceUri);
        // Ignored subtrees are discarded before MustUnderstand is tested.
        // An unwrapped node still participates, even though only its children survive.
        const unwrap = unsupportedIgnorable && matchesQualifiedName(context.processContent, node);
        if (!unsupportedIgnorable || unwrap || supportedNamespaces !== SUPPORTED_XLSX_NAMESPACES)
            assertMustUnderstand(node, context, supportedNamespaces);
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
function compatibleElement(node, context, supportedNamespaces, options) {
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
function selectAlternateContent(alternateContent, context, supportedNamespaces, options) {
    const elements = alternateContent.children.filter((node) => node.kind === 'element');
    const choices = elements.filter(element => isMce(element, 'Choice'));
    const fallback = elements.find(element => isMce(element, 'Fallback'));
    if (options.validateOrder && (!choices.length || elements.length !== choices.length + Number(Boolean(fallback))
        || fallback && fallback !== elements.at(-1))) throw new Error('MCE AlternateContent must have Choice elements followed by at most one Fallback');
    const branches = choices.map((element) => {
        const branch = contextFor(element, context);
        const required = whitespaceList(getOoxmlAttribute(element, undefined, 'Requires'));
        const requires = required.map(prefix => ({ prefix, namespace: branch.namespaces.get(prefix) }));
        if (options.validateOrder && (!requires.length || requires.some(value => !value.namespace))) {
            throw new Error('MCE Choice Requires must name declared namespace prefixes');
        }
        return { element, context: branch, requires, supported: requires.length > 0 && requires.every(({ namespace }) => supportedNamespaces.has(namespace))
            && (options.supportsChoice?.(element, requires) ?? true) };
    });
    const chosen = branches.findIndex(branch => branch.supported);
    options.onAlternate?.({ choices: branches.map(({ requires, supported }) => ({ requires, supported })),
        selected: chosen >= 0 ? chosen : fallback ? 'fallback' : null }, alternateContent);
    const selected = chosen >= 0 ? branches[chosen] : fallback && { element: fallback, context: contextFor(fallback, context) };
    if (!selected) return [];
    assertMustUnderstand(selected.element, selected.context, supportedNamespaces);
    return processNodes(selected.element.children, selected.context, supportedNamespaces, options);
}
function contextFor(element, inherited) {
    const namespaces = new Map(inherited.namespaces);
    for (const attribute of element.attributes) {
        if (attribute.name.namespaceUri !== OOXML_NAMESPACE.xmlns)
            continue;
        const prefix = attribute.name.qualifiedName === 'xmlns' ? '' : attribute.name.localName;
        namespaces.set(prefix, attribute.value);
    }
    const ignorable = new Set(inherited.ignorable);
    for (const prefix of whitespaceList(getOoxmlAttribute(element, OOXML_NAMESPACE.markupCompatibility, 'Ignorable'))) {
        const namespace = namespaces.get(prefix);
        if (!namespace)
            throw new Error(`MCE Ignorable prefix is not declared: ${prefix}`);
        ignorable.add(namespace);
    }
    const processContent = new Set(inherited.processContent);
    for (const name of whitespaceList(getOoxmlAttribute(element, OOXML_NAMESPACE.markupCompatibility, 'ProcessContent'))) {
        processContent.add(expandedName(name, namespaces, 'ProcessContent'));
    }
    const preserveElements = new Set(inherited.preserveElements);
    for (const name of whitespaceList(getOoxmlAttribute(element, OOXML_NAMESPACE.markupCompatibility, 'PreserveElements'))) {
        preserveElements.add(expandedName(name, namespaces, 'PreserveElements'));
    }
    const preserveAttributes = new Set(inherited.preserveAttributes);
    for (const name of whitespaceList(getOoxmlAttribute(element, OOXML_NAMESPACE.markupCompatibility, 'PreserveAttributes'))) {
        preserveAttributes.add(expandedName(name, namespaces, 'PreserveAttributes'));
    }
    return { namespaces, ignorable, processContent, preserveElements, preserveAttributes };
}
function filterIgnorableAttributes(attributes, context, supportedNamespaces, ignorePreservation) {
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
function matchesQualifiedName(values, node) {
    return values.has(`${node.name.namespaceUri}\u0000${node.name.localName}`) || values.has(`${node.name.namespaceUri}\u0000*`);
}
function expandedName(value, namespaces, attribute) {
    const separator = value.indexOf(':');
    const namespace = separator > 0 && namespaces.get(value.slice(0, separator));
    const localName = value.slice(separator + 1);
    if (!namespace || !localName || localName.includes(':')) {
        throw new Error(`MCE ${attribute} qualified name has an undeclared prefix: ${value}`);
    }
    return `${namespace}\u0000${localName}`;
}
function assertMustUnderstand(element, context, supportedNamespaces) {
    for (const prefix of whitespaceList(getOoxmlAttribute(element, OOXML_NAMESPACE.markupCompatibility, 'MustUnderstand'))) {
        const namespace = context.namespaces.get(prefix);
        if (!namespace)
            throw new Error(`MCE MustUnderstand prefix is not declared: ${prefix}`);
        if (!supportedNamespaces.has(namespace)) {
            throw new Error(`MCE MustUnderstand namespace is unavailable: ${namespace}`);
        }
    }
}
function isMce(element, localName) {
    return element.name.namespaceUri === OOXML_NAMESPACE.markupCompatibility
        && element.name.localName === localName;
}
function whitespaceList(value) {
    return value?.trim().split(/\s+/u).filter(Boolean) ?? [];
}
