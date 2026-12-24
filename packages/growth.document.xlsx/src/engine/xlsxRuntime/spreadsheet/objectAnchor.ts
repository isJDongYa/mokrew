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
import { controlMarkerNamespace } from '../compatibility/controlMarkers.js';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';

type Element = { name: {namespaceUri: string; localName: string}; children: {kind: string; value?: string}[] };
const units = new Map([['mm',36000],['cm',360000],['in',914400],['pt',12700],['pc',152400],['pi',152400]]);

type Position = {column:number;row:number;columnOffset?:number;rowOffset?:number};
type Offsets = {columnOffsetEmu:number;rowOffsetEmu:number};

// Existing axis edits keep the source precision even when layout used
// rounded CSS pixels. New markers use the requested pixel position.
export function xlsxMarkerValues(point:Position,offsets?:Offsets) {
    return {
        col:point.column-1, colOff:offsets?.columnOffsetEmu??Math.round((point.columnOffset??0)*9525),
        row:point.row-1, rowOff:offsets?.rowOffsetEmu??Math.round((point.rowOffset??0)*9525),
    };
}

export function xlsxObjectFlag(node: Element, name: string, fallback = false) {
    const value = getOoxmlAttribute(node, '', name)?.trim();
    if (value === undefined) return fallback;
    if (value === '0' || value === 'false') return false;
    if (value === '1' || value === 'true') return true;
    throw new Error('Invalid XLSX ' + node.name.localName + ' ' + name);
}

function position(element: Element, name: string) {
    const raw = element.children.filter(node => node.kind === 'text' || node.kind === 'cdata')
        .map(node => node.value).join('').trim();
    if (element.name.localName !== name || element.children.some(node => node.kind === 'element'))
        throw new Error('Invalid XLSX anchor ' + name);
    const measure = name.endsWith('Off') && /^(-?\d+(?:\.\d+)?)(mm|cm|in|pt|pc|pi)$/u.exec(raw);
    const value = measure ? Math.round(Number(measure[1]) * (units.get(measure[2]??'')??NaN)) : Number(raw);
    if ((!measure && !/^[+-]?\d+$/u.test(raw)) || !Number.isSafeInteger(value)
        || value < -27273042329600 || value > 27273042316900)
        throw new Error('Invalid XLSX anchor ' + name + ': ' + raw);
    return value;
}

// P1 §18.3.1.1. The same anchor is used by commentPr and controlPr.
// DrawingML offsets use EMUs or universal measures. Legacy VML uses pixels.
export function parseXlsxObjectAnchor(host: Element, formControl = false) {
    const ns = host.name.namespaceUri;
    const xdr = ns === OOXML_NAMESPACE.strictSpreadsheetml
        ? OOXML_NAMESPACE.strictSpreadsheetDrawing : OOXML_NAMESPACE.spreadsheetDrawing;
    const anchors: Element[] = childOoxmlElements(host, ns, undefined);
    if (anchors.length !== 1 || anchors[0]?.name.localName !== 'anchor')
        throw new Error('XLSX ' + host.name.localName + ' requires one anchor');
    const anchor = anchors[0];
    const markers: Element[] = childOoxmlElements(anchor, undefined, undefined);
    const endpoint = formControl && host.name.localName === 'controlPr' && markers.every(m=>m.name.namespaceUri===ns)
        ? controlMarkerNamespace(ns,xdr) : xdr;
    if (markers.length !== 2 || markers[0]?.name.localName !== 'from' || markers[1]?.name.localName !== 'to'
        || markers.some(item => item.name.namespaceUri !== endpoint))
        throw new Error('XLSX object anchor requires from and to');
    const points = markers.map(marker => {
        const values: Element[] = childOoxmlElements(marker, undefined, undefined);
        if (values.length !== 4 || values.some(item => item.name.namespaceUri !== xdr))
            throw new Error('Invalid XLSX anchor marker');
        const column = position(itemAt(values, 0), 'col'), columnOffset = position(itemAt(values, 1), 'colOff');
        const row = position(itemAt(values, 2), 'row'), rowOffset = position(itemAt(values, 3), 'rowOff');
        if (column < 0 || column > 16383 || row < 0 || row > 1048575)
            throw new Error('Invalid XLSX anchor cell');
        return Object.freeze({column,columnOffset,row,rowOffset});
    });
    const order = getOoxmlAttribute(anchor, '', 'z-order')?.trim() ?? '0';
    if (!/^\+?\d+$/u.test(order) || Number(order) > 0xffffffff)
        throw new Error('Invalid XLSX anchor z-order: ' + order);
    return Object.freeze({from:itemAt(points, 0), to:itemAt(points, 1), moveWithCells:xlsxObjectFlag(anchor,'moveWithCells'),
        sizeWithCells:xlsxObjectFlag(anchor,'sizeWithCells'), zOrder:Number(order)});
}
