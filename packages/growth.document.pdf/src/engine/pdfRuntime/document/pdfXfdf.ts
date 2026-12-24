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
import type { PdfFormFieldSnapshot } from '../pdfTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { childOoxmlElements, getOoxmlAttribute, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';

export const xfdfNamespace = 'http://ns.adobe.com/xfdf/';
export const xfdfChildren = (node: Parameters<typeof childOoxmlElements>[0], name: string | undefined) => childOoxmlElements(node, xfdfNamespace, name);

function identifiers(model: PdfDocumentModel | undefined) {
    const raw=model?.resolve(model.trailer?.entries.ID);
    return Array.isArray(raw)?raw.slice(0,2).map(id=>typeof id==='string'?Buffer.from(id,'latin1').toString('hex'):undefined):[];
}

export function pdfExchangeIds(model: PdfDocumentModel | undefined) {
    const [original,modified]=identifiers(model);
    if(!original||!modified)return '';
    return '  <ids original="'+original+'" modified="'+modified+'"/>\n';
}

export function validatePdfExchangeIds(model: PdfDocumentModel,values: readonly (string | undefined)[] | undefined) {
    if(!model || !values?.length)return;
    const target=identifiers(model);
    for(const [index,value] of values.entries()){
        if(value===undefined&&index===1)continue;
        if(!value || !/^(?:[a-f0-9]{2})+$/iu.test(value)||value.toLowerCase()!==target[index])
            throw new Error(index===0?'交换文件的原始文档标识不匹配。':'交换文件对应的文档版本已变化。');
    }
}

export function parsePdfXfdfRoot(bytes: Uint8Array,model?:PdfDocumentModel) {
    const encoding = bytes[0] === 0xff && bytes[1] === 0xfe ? 'utf-16le'
        : bytes[0] === 0xfe && bytes[1] === 0xff ? 'utf-16be' : 'utf-8';
    const xml = new TextDecoder(encoding, { fatal: true }).decode(bytes);
    const declared=xml.match(/^\s*<\?xml\s[^?]*\bencoding\s*=\s*['"]([^'"]+)['"]/iu)?.[1]?.toLowerCase();
    if(declared && declared!==encoding && !(declared==='utf-16'&&encoding.startsWith('utf-16')))
        throw new TypeError('XFDF 编码声明与实际字节不一致。');
    const document = parseOoxmlXml(xml, 'XFDF', { maxSourceCharacters: 8_000_000, maxDepth: 48 });
    if (document.children.some(node => node.kind === 'doctype')) throw new TypeError('XFDF document type declarations are not supported');
    const root = xfdfChildren(document, 'xfdf')[0];
    if (!root) throw new TypeError('The file does not contain an XFDF document');
    const ids=xfdfChildren(root,'ids');
    if(ids.length>1)throw new TypeError('XFDF 文档标识重复。');
    if(model && ids.length)validatePdfExchangeIds(model,['original','modified'].map(key=>getOoxmlAttribute(itemAt(ids,0),'',key)));
    return root;
}

export function parsePdfXfdfFields(bytes: Buffer<ArrayBuffer>,model: PdfDocumentModel) {
    const root = parsePdfXfdfRoot(bytes,model);
    const children = xfdfChildren;
    const fields = new Map<string, string[]>();
    function visit(node: OoxmlXmlElement, parents: string[]) {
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

export function escapePdfXfdfText(text: string, attribute = false) {
    const value = text.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/gu, '\ufffd')
        .replace(/&/gu, '&amp;').replace(/</gu, '&lt;').replace(/>/gu, '&gt;').replace(/\r/gu, '&#13;');
    return attribute ? value.replace(/"/gu, '&quot;').replace(/\n/gu, '&#10;').replace(/\t/gu, '&#9;') : value;
}

export function serializePdfXfdfFields(fields: PdfFormFieldSnapshot[],model: PdfDocumentModel | undefined) {
    const escapeXml = escapePdfXfdfText;
    type Node = {children: Map<string, Node>; value?: string[]};
    const root = new Map<string, Node>();
    for (const field of fields) {
        if (!field.terminal || !field.name || (field.flags ?? 0) & 4 || !['Tx', 'Ch', 'Btn'].includes(field.type ?? '')
            || field.type === 'Btn' && (field.flags ?? 0) & (1 << 16)) continue;
        const values = Array.isArray(field.value) ? field.value : [field.value];
        if (!values.length || !values.every(value => typeof value === 'string')) continue;
        let branch = root;
        let leaf: Node | undefined;
        for (const part of field.name.split('.')) {
            leaf = branch.get(part);
            if (!leaf) {
                leaf = {children: new Map<string, Node>()};
                branch.set(part, leaf);
            }
            branch = leaf.children;
        }
        if (!leaf) continue;
        if (leaf.value && JSON.stringify(leaf.value) !== JSON.stringify(values)) throw new Error(`Ambiguous PDF field: ${field.name}`);
        leaf.value = values;
    }
    function elements(branch: ReadonlyMap<string, Node>, indent: string): string {
        return [...branch].map(([name, node]) => {
            const children = elements(node.children, indent + '  ');
            const values = (node.value ?? []).map((value: string) => `<value>${escapeXml(value)}</value>`).join('');
            return `${indent}<field name="${escapeXml(name, true)}">${values}${children ? '\n' + children + '\n' + indent : ''}</field>`;
        }).join('\n');
    }
    return `<?xml version="1.0" encoding="UTF-8"?>\n<xfdf xmlns="${xfdfNamespace}" xml:space="preserve">\n${pdfExchangeIds(model)}  <fields>\n${elements(root, '    ')}\n  </fields>\n</xfdf>\n`;
}
