// @ts-nocheck
import { activeOoxmlBudget } from '../readBudget.js';
import { SaxesParser } from 'saxes';
import { OOXML_NAMESPACE } from './namespaces.js';

export type OoxmlPartDrafts = {
    has(path: string): boolean;
    keys(): Iterable<string>;
    read(path: string): ReturnType<typeof parseOoxmlXml>;
    write(path: string, tree: ReturnType<typeof parseOoxmlXml>): void;
};

// XML 1.0 (fifth edition), NameStartChar and NameChar excluding ':'.
const ncStart = 'A-Z_a-z\\u00C0-\\u00D6\\u00D8-\\u00F6\\u00F8-\\u02FF\\u0370-\\u037D\\u037F-\\u1FFF'
    + '\\u200C-\\u200D\\u2070-\\u218F\\u2C00-\\u2FEF\\u3001-\\uD7FF\\uF900-\\uFDCF\\uFDF0-\\uFFFD\\u{10000}-\\u{EFFFF}';
const ncName = new RegExp('^['+ncStart+']['+ncStart+'0-9.\\u00B7\\u0300-\\u036F\\u203F-\\u2040-]*$', 'u');
export function isXmlNcName(value: string): boolean { return ncName.test(value); }

const DEFAULT_XML_LIMITS = Object.freeze({
    maxSourceCharacters: 256 * 1024 * 1024,
    maxDepth: 512,
    maxElements: 2_000_000,
    maxAttributes: 4_000_000,
    maxAttributesPerElement: 10_000,
    maxTotalAttributeCharacters: 256 * 1024 * 1024,
    maxTextNodeCharacters: 64 * 1024 * 1024,
    maxTotalTextCharacters: 256 * 1024 * 1024,
    maxNameCharacters: 4_096,
});
export { decodeOoxmlXmlSource, ooxmlXmlEncoding, encodeOoxmlXmlSource } from './xmlEncoding.js';

export function parseOoxmlXml(source, fileName, limits = {}) {
    const request = activeOoxmlBudget();
    request?.checkpoint();
    const budget = xmlBudget(limits);
    const label = fileName ?? '<xml>';
    if (source.length > budget.maxSourceCharacters) {
        throw new Error(`OOXML XML source size limit exceeded in ${label}: ${source.length} > ${budget.maxSourceCharacters}`);
    }
    const document = { kind: 'document', children: [] };
    const stack = [document];
    let elementCount = 0;
    let attributeCount = 0;
    let totalAttributeCharacters = 0;
    let totalTextCharacters = 0;
    const parser = new SaxesParser({ xmlns: true, position: true, ...(fileName ? { fileName } : {}) });
    parser.on('xmldecl', (value) => {
        document.declaration = {
            version: value.version ?? '1.0',
            ...(value.encoding ? { encoding: value.encoding } : {}),
            ...(value.standalone ? { standalone: value.standalone } : {}),
        };
    });
    parser.on('opentag', (tag) => {
        const depth = stack.length;
        request?.element(label,depth,elementCount);
        if (depth > budget.maxDepth) {
            throw new Error(`OOXML XML depth limit exceeded in ${label}: ${depth} > ${budget.maxDepth}`);
        }
        elementCount += 1;
        if (elementCount > budget.maxElements) {
            throw new Error(`OOXML XML element count limit exceeded in ${label}: ${elementCount} > ${budget.maxElements}`);
        }
        assertXmlNameLength(tag.name, budget, label);
        const tagAttributes = Object.values(tag.attributes);
        if (tagAttributes.length > budget.maxAttributesPerElement) {
            throw new Error(`OOXML XML attributes per element limit exceeded in ${label}: ${tagAttributes.length} > ${budget.maxAttributesPerElement}`);
        }
        attributeCount += tagAttributes.length;
        if (attributeCount > budget.maxAttributes) {
            throw new Error(`OOXML XML attribute count limit exceeded in ${label}: ${attributeCount} > ${budget.maxAttributes}`);
        }
        for (const item of tagAttributes) {
            request?.attribute(label,item.value);
            assertXmlNameLength(item.name, budget, label);
            totalAttributeCharacters += item.name.length + item.value.length;
        }
        if (totalAttributeCharacters > budget.maxTotalAttributeCharacters) {
            throw new Error(`OOXML XML total attribute size limit exceeded in ${label}: ${totalAttributeCharacters} > ${budget.maxTotalAttributeCharacters}`);
        }
        const element = {
            kind: 'element',
            name: qualifiedName(tag.name, tag.prefix, tag.local, tag.uri),
            attributes: tagAttributes.map(attribute),
            children: [],
        };
        if (limits.locations || limits.attributeLocations) {
            const start = source.lastIndexOf('<', parser.position - 1);
            if (limits.locations) limits.locations.set(element, { start, end: parser.position });
            // A caller preserving only selected tags can avoid rescanning
            // unrelated opening tags. Parsing and budget checks always run.
            if (limits.attributeLocations && tagAttributes.length &&
                (!limits.attributeLocationsForElement || limits.attributeLocationsForElement(element))) {
                locateAttributes(source, start, parser.position, element, limits.attributeLocations);
            }
        }
        current(stack).children.push(element);
        if (!tag.isSelfClosing)
            stack.push(element);
    });
    parser.on('closetag', (tag) => {
        if (tag.isSelfClosing)
            return;
        const element = stack.pop();
        if (!element || element.kind !== 'element' || element.name.qualifiedName !== tag.name) {
            throw new Error(`OOXML XML element stack is inconsistent at ${tag.name}`);
        }
        if (limits.locations) limits.locations.get(element).end = parser.position;
    });
    parser.on('text', (value) => {
        const children = current(stack).children;
        const previous = children.at(-1);
        assertTextBudget(value, previous?.kind === 'text' ? previous.value.length : 0);
        pushText(children, 'text', value);
    });
    parser.on('cdata', (value) => {
        assertTextBudget(value, 0);
        current(stack).children.push({ kind: 'cdata', value });
    });
    parser.on('comment', (value) => {
        assertTextBudget(value, 0);
        current(stack).children.push({ kind: 'comment', value });
    });
    parser.on('processinginstruction', ({ target, body }) => {
        assertXmlNameLength(target, budget, label);
        assertTextBudget(body, 0);
        current(stack).children.push({ kind: 'processing-instruction', target, value: body });
    });
    parser.on('doctype', (value) => {
        assertTextBudget(value, 0);
        current(stack).children.push({ kind: 'doctype', value });
    });
    parser.on('error', (error) => { throw error; });
    parser.write(source).close();
    if (stack.length !== 1)
        throw new Error('OOXML XML document has unclosed elements');
    return document;
    function assertTextBudget(value, existingNodeCharacters) {
        if (existingNodeCharacters + value.length > budget.maxTextNodeCharacters) {
            throw new Error(`OOXML XML text node limit exceeded in ${label}: ${existingNodeCharacters + value.length} > ${budget.maxTextNodeCharacters}`);
        }
        totalTextCharacters += value.length;
        if (totalTextCharacters > budget.maxTotalTextCharacters) {
            throw new Error(`OOXML XML total text limit exceeded in ${label}: ${totalTextCharacters} > ${budget.maxTotalTextCharacters}`);
        }
    }
}
// The opening tag is already validated by saxes. Here the lexical values and quote marks remain untouched.
function locateAttributes(source, start, end, element, locations) {
    const offset = start + element.name.qualifiedName.length + 1;
    const tag = source.slice(offset, end);
    const byName = new Map(element.attributes.map(item => [item.name.qualifiedName, item]));
    const attributeToken = /([^ \t\r\n=<>/]+)[ \t\r\n]*=[ \t\r\n]*(["'])(.*?)\2/gsdu;
    for (const match of tag.matchAll(attributeToken)) {
        const attribute = byName.get(match[1]);
        if (!attribute) continue;
        const [valueStart, valueEnd] = match.indices[3];
        locations.set(attribute, { start: offset + match.index, valueStart: offset + valueStart, valueEnd: offset + valueEnd });
    }
}

function xmlBudget(limits) {
    const value = (name) => {
        const candidate = limits[name] ?? DEFAULT_XML_LIMITS[name];
        if (!Number.isSafeInteger(candidate) || candidate <= 0) {
            throw new TypeError(`OOXML XML ${name} must be a positive safe integer`);
        }
        return candidate;
    };
    return {
        maxSourceCharacters: value('maxSourceCharacters'),
        maxDepth: value('maxDepth'),
        maxElements: value('maxElements'),
        maxAttributes: value('maxAttributes'),
        maxAttributesPerElement: value('maxAttributesPerElement'),
        maxTotalAttributeCharacters: value('maxTotalAttributeCharacters'),
        maxTextNodeCharacters: value('maxTextNodeCharacters'),
        maxTotalTextCharacters: value('maxTotalTextCharacters'),
        maxNameCharacters: value('maxNameCharacters'),
    };
}
function assertXmlNameLength(name, budget, label) {
    if (name.length > budget.maxNameCharacters) {
        throw new Error(`OOXML XML name size limit exceeded in ${label}: ${name.length} > ${budget.maxNameCharacters}`);
    }
}
export function serializeOoxmlXml(document, options?: { preserveTextCarriageReturns?: boolean }) {
    const declaration = document.declaration
        ? `<?xml version="${escapeAttribute(document.declaration.version)}"${document.declaration.encoding ? ` encoding="${escapeAttribute(document.declaration.encoding)}"` : ''}${document.declaration.standalone ? ` standalone="${escapeAttribute(document.declaration.standalone)}"` : ''}?>`
        : '';
    const preserve = options?.preserveTextCarriageReturns === true;
    return `${declaration}${document.children.map(child => serializeNode(child, preserve)).join('')}`;
}
export function findOoxmlElements(parent, namespaceUri, localName) {
    const output = [];
    visitOoxmlElements(parent, (element) => {
        if (element.name.namespaceUri === namespaceUri && element.name.localName === localName)
            output.push(element);
    });
    return output;
}
export function visitOoxmlElements(parent, visitor) {
    for (const node of parent.children) {
        if (node.kind !== 'element')
            continue;
        visitor(node);
        visitOoxmlElements(node, visitor);
    }
}
export function firstOoxmlElement(parent, namespaceUri, localName) {
    return parent.children.find((node) => node.kind === 'element' && node.name.namespaceUri === namespaceUri && node.name.localName === localName);
}
export function childOoxmlElements(parent, namespaceUri?: string, localName?: string) {
    return parent.children.filter((node) => node.kind === 'element'
        && (namespaceUri === undefined || node.name.namespaceUri === namespaceUri)
        && (localName === undefined || node.name.localName === localName));
}
export function getOoxmlAttribute(element, namespaceUri, localName) {
    const value = element?.attributes.find(({ name }) => name.localName === localName && (namespaceUri === undefined || name.namespaceUri === namespaceUri))?.value;
    if (value !== undefined || namespaceUri !== OOXML_NAMESPACE.mokrewWordIdentifiers) return value;
    return element?.attributes.find(({ name }) => name.localName === localName && name.namespaceUri === OOXML_NAMESPACE.legacyWordIdentifiers)?.value;
}
export function setOoxmlAttribute(element, name, value) {
    // Migrate only the specific identifier being edited. Preserve unrelated
    // extensions and remove stale aliases even when clearing an identifier.
    if (name.namespaceUri === OOXML_NAMESPACE.mokrewWordIdentifiers) {
        const old = element.attributes.findIndex(({ name: key }) => key.namespaceUri === OOXML_NAMESPACE.legacyWordIdentifiers && key.localName === name.localName);
        if (old >= 0) element.attributes.splice(old, 1);
    }
    const index = element.attributes.findIndex((attribute) => attribute.name.namespaceUri === name.namespaceUri && attribute.name.localName === name.localName);
    if (value === undefined) {
        if (index >= 0)
            element.attributes.splice(index, 1);
    }
    else if (index >= 0) {
        element.attributes[index].value = value;
    }
    else {
        element.attributes.push({ name, value });
    }
}
export function ooxmlElement(name, attributes = [], children = []) {
    return { kind: 'element', name, attributes, children };
}
export function ooxmlName(prefix, localName, namespaceUri) {
    return { qualifiedName: prefix ? `${prefix}:${localName}` : localName, prefix, localName, namespaceUri };
}
export function cloneOoxmlNode(node) {
    if (node.kind === 'document') {
        return {
            kind: 'document',
            ...(node.declaration ? { declaration: { ...node.declaration } } : {}),
            children: node.children.map((child) => cloneOoxmlNode(child)),
        };
    }
    if (node.kind === 'element') {
        return {
            kind: 'element',
            name: { ...node.name },
            attributes: node.attributes.map((attribute) => ({ name: { ...attribute.name }, value: attribute.value })),
            children: node.children.map((child) => cloneOoxmlNode(child)),
        };
    }
    return { ...node };
}
function current(stack) {
    const value = stack.at(-1);
    if (!value)
        throw new Error('OOXML XML parser has no current parent');
    return value;
}
function qualifiedName(name, prefix, localName, namespaceUri) {
    return { qualifiedName: name, prefix, localName, namespaceUri };
}
function attribute(value) {
    const namespaceUri = value.prefix === 'xmlns' || value.name === 'xmlns'
        ? OOXML_NAMESPACE.xmlns
        : value.uri;
    return {
        name: qualifiedName(value.name, value.prefix, value.local, namespaceUri),
        value: value.value,
    };
}
function pushText(children, kind, value) {
    if (!value)
        return;
    const previous = children.at(-1);
    if (previous?.kind === kind)
        previous.value += value;
    else
        children.push({ kind, value });
}
function serializeNode(node, preserveTextCarriageReturns) {
    if (node.kind === 'text') {
        const text = escapeText(node.value);
        // XML readers normalize literal CR and CRLF to LF on input.
        return preserveTextCarriageReturns ? text.replaceAll('\r', '&#xD;') : text;
    }
    if (node.kind === 'cdata')
        return `<![CDATA[${node.value.replaceAll(']]>', ']]]]><![CDATA[>')}]]>`;
    if (node.kind === 'comment')
        return `<!--${node.value.replaceAll('--', '- -')}-->`;
    if (node.kind === 'processing-instruction')
        return `<?${node.target}${node.value ? ` ${node.value}` : ''}?>`;
    if (node.kind === 'doctype')
        return `<!DOCTYPE ${node.value}>`;
    const attributes = node.attributes.map((attribute) => ` ${attribute.name.qualifiedName}="${escapeAttribute(attribute.value)}"`).join('');
    if (node.children.length === 0)
        return `<${node.name.qualifiedName}${attributes}/>`;
    return `<${node.name.qualifiedName}${attributes}>${node.children.map(child => serializeNode(child, preserveTextCarriageReturns)).join('')}</${node.name.qualifiedName}>`;
}
function escapeText(value) {
    return value.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');
}
function escapeAttribute(value) {
    return escapeText(value).replaceAll('"', '&quot;').replaceAll('\r', '&#xD;').replaceAll('\n', '&#xA;').replaceAll('\t', '&#x9;');
}
