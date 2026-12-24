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
import { getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import type { XmlElement } from './xmlMappedFields.js';

// ECMA-376 Part 1 §18.8.27. The first eight entries repeat indices 8 to 15.
// Color1 through Color56 in a number format start at index 8.
const formatPalette = Object.freeze([
    '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
    '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080',
    '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF',
    '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF',
    '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99',
    '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696',
    '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333',
]);
export const XLSX_INDEXED_COLORS = Object.freeze([...formatPalette.slice(0, 8), ...formatPalette].map(rgb => '00' + rgb));

export function parseXlsxArgb(value: string | undefined, label: string) {
    const hex = value?.trim();
    if (!hex || !/^[0-9A-Fa-f]{8}$/u.test(hex))
        throw new Error(`XLSX ${label} ARGB color is invalid: ${value ?? '<missing>'}`);
    return hex.toUpperCase();
}

// CT_Color is shared by cell styles, rich runs, tabs, and conditional rules.
// An explicitly false auto flag has the same semantics as an omitted flag.
export function parseXlsxStyleColor(element: Pick<XmlElement, 'attributes'> & { children: { kind: string }[] }, label: string) {
    const attr = (key: string) => getOoxmlAttribute(element, undefined, key)?.trim();
    if (element.children.some(child => child.kind === 'element'))
        throw new Error(`XLSX ${label} cannot contain child elements`);
    const auto = attr('auto') ?? 'false';
    if (!['0', '1', 'false', 'true'].includes(auto))
        throw new Error(`XLSX ${label} auto must be a boolean`);
    const sources: ('rgb'|'indexed'|'theme'|'auto')[] = (['rgb','indexed','theme'] as const).filter(key => attr(key)!==undefined);
    if (auto === 'true' || auto === '1') sources.push('auto');
    if (sources.length !== 1)
        throw new Error(`XLSX ${label} must specify exactly one color source`);
    const raw = attr('tint');
    if (raw !== undefined && (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/u.test(raw) || Math.abs(Number(raw)) > 1))
        throw new RangeError(`XLSX ${label} tint is outside -1:1: ${raw}`);
    const tint = raw === undefined ? {} : { tint: Number(raw) };
    const kind = itemAt(sources, 0);
    if (kind === 'auto') return Object.freeze({ kind, ...tint });
    if (kind === 'rgb') return Object.freeze({ kind, rgb: parseXlsxArgb(attr('rgb'), label), ...tint });
    const value = attr(kind);
    if (value===undefined) throw new Error('Missing XLSX color source');
    if (!/^(?:[+]?\d+|-0+)$/u.test(value) || Number(value) > 0xFFFF_FFFF)
        throw new RangeError(`XLSX ${label} ${kind} index is outside 0:4294967295: ${value}`);
    return Object.freeze({ kind, index: Number(value) || 0, ...tint });
}
