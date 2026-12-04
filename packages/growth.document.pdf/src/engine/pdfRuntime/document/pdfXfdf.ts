// @ts-nocheck
import { childOoxmlElements, getOoxmlAttribute, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';

export const xfdfNamespace = 'http://ns.adobe.com/xfdf/';
export const xfdfChildren = (node, name) => childOoxmlElements(node, xfdfNamespace, name);

export function parsePdfXfdfRoot(bytes) {
    const encoding = bytes[0] === 0xff && bytes[1] === 0xfe ? 'utf-16le'
        : bytes[0] === 0xfe && bytes[1] === 0xff ? 'utf-16be' : 'utf-8';
    const xml = new TextDecoder(encoding, { fatal: true }).decode(bytes);
    const document = parseOoxmlXml(xml, 'XFDF', { maxSourceCharacters: 8_000_000, maxDepth: 48 });
    if (document.children.some(node => node.kind === 'doctype')) throw new TypeError('XFDF document type declarations are not supported');
    const root = xfdfChildren(document, 'xfdf')[0];
    if (!root) throw new TypeError('The file does not contain an XFDF document');
    return root;
}

export function parsePdfXfdfFields(bytes) {
    const root = parsePdfXfdfRoot(bytes);
    const children = xfdfChildren;
    const fields = new Map();
    function visit(node, parents) {
        const name = getOoxmlAttribute(node, '', 'name');
        if (!name) throw new TypeError('XFDF field requires a name');
        const qualifiers = [...parents, name];
        const key = qualifiers.join('.');
        const values = children(node, 'value');
        if (values.length) {
            if (fields.has(key)) throw new TypeError(`Duplicate XFDF field: ${key}`);
            fields.set(key, values.map(value => {
                if (childOoxmlElements(value).length) throw new TypeError(`XFDF value must contain text: ${key}`);
                return value.children.filter(node => node.kind === 'text' || node.kind === 'cdata').map(node => node.value).join('');
            }));
        }
        for (const child of children(node, 'field')) visit(child, qualifiers);
    }
    for (const container of children(root, 'fields')) for (const field of children(container, 'field')) visit(field, []);
    return fields;
}

export function escapePdfXfdfText(text, attribute = false) {
    const value = text.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/gu, '\ufffd')
        .replace(/&/gu, '&amp;').replace(/</gu, '&lt;').replace(/>/gu, '&gt;').replace(/\r/gu, '&#13;');
    return attribute ? value.replace(/"/gu, '&quot;').replace(/\n/gu, '&#10;').replace(/\t/gu, '&#9;') : value;
}

export function serializePdfXfdfFields(fields) {
    const escapeXml = escapePdfXfdfText;
    const root = new Map();
    for (const field of fields) {
        if (!field.terminal || !field.name || (field.flags ?? 0) & 4 || !['Tx', 'Ch', 'Btn'].includes(field.type)
            || field.type === 'Btn' && (field.flags ?? 0) & (1 << 16)) continue;
        const values = Array.isArray(field.value) ? field.value : [field.value];
        if (!values.length || !values.every(value => typeof value === 'string')) continue;
        let branch = root;
        let leaf;
        for (const part of field.name.split('.')) {
            if (!branch.has(part)) branch.set(part, { children: new Map() });
            leaf = branch.get(part);
            branch = leaf.children;
        }
        if (leaf.value && JSON.stringify(leaf.value) !== JSON.stringify(values)) throw new Error(`Ambiguous PDF field: ${field.name}`);
        leaf.value = values;
    }
    function elements(branch, indent) {
        return [...branch].map(([name, node]) => {
            const children = elements(node.children, indent + '  ');
            const values = (node.value ?? []).map(value => `<value>${escapeXml(value)}</value>`).join('');
            return `${indent}<field name="${escapeXml(name, true)}">${values}${children ? '\n' + children + '\n' + indent : ''}</field>`;
        }).join('\n');
    }
    return `<?xml version="1.0" encoding="UTF-8"?>\n<xfdf xmlns="${xfdfNamespace}" xml:space="preserve">\n  <fields>\n${elements(root, '    ')}\n  </fields>\n</xfdf>\n`;
}
