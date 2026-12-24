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
import { requireWorksheetChildOrder } from './worksheetSchema.js';
import type { XlsxWorksheetPhoneticPropertiesEdit } from './spreadsheetTypes.js';
import { readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
import { childOoxmlElements, ooxmlElement, ooxmlName, } from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectXlsxPackage } from './package.js';
import { validateXlsxPhoneticProperties, } from './richText.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { xlsxWorksheetChildOrder } from './worksheetSchema.js';
export function applyXlsxWorksheetPhoneticPropertiesEdit(entries: Map<string, Uint8Array>, edit: XlsxWorksheetPhoneticPropertiesEdit): readonly string[] {
    const inspection = inspectXlsxPackage(entries);
    const sheet = parseXlsxWorkbookModel(entries).sheets.find(({ id }: { id: string }) => id === edit.sheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${edit.sheetId}`);
    if (sheet.kind !== 'worksheet') {
        throw new Error(`XLSX ${sheet.kind} does not expose worksheet phonetic properties: ${sheet.name}`);
    }
    const worksheet = parseXlsxWorksheetModel(entries, edit.sheetId);
    if (edit.patch === true) {
        if (!worksheet.phoneticProperties || !edit.properties)
            throw new Error('XLSX phonetic patch requires existing properties');
        edit = { ...edit, properties: { ...worksheet.phoneticProperties, ...edit.properties } };
    }
    validateEdit(edit);
    const document = readXlsxPartTree(entries, sheet.partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== inspection.profile.spreadsheetml || root.name.localName !== 'worksheet') {
        throw new Error(`XLSX worksheet root is invalid: ${sheet.partPath}`);
    }
    const existing = childOoxmlElements(root, inspection.profile.spreadsheetml, 'phoneticPr');
    if (existing.length > 1)
        throw new Error('Duplicate XLSX worksheet phoneticPr element');
    if (existing[0])
        root.children.splice(root.children.indexOf(existing[0]), 1);
    if (edit.properties) {
        const attributes = [
            { name: ooxmlName('', 'fontId', ''), value: String(edit.properties.fontId) },
            ...(edit.properties.type === undefined
                ? []
                : [{ name: ooxmlName('', 'type', ''), value: edit.properties.type }]),
            ...(edit.properties.alignment === undefined
                ? []
                : [{ name: ooxmlName('', 'alignment', ''), value: edit.properties.alignment }]),
        ];
        const element = ooxmlElement(ooxmlName(root.name.prefix, 'phoneticPr', inspection.profile.spreadsheetml), attributes);
        const desiredOrder = requireWorksheetChildOrder('phoneticPr');
        const insertionIndex = root.children.findIndex((node) => node.kind === 'element'
            && node.name.namespaceUri === inspection.profile.spreadsheetml
            && (xlsxWorksheetChildOrder(node.name.localName) ?? Number.MAX_SAFE_INTEGER) > desiredOrder);
        root.children.splice(insertionIndex >= 0 ? insertionIndex : root.children.length, 0, element);
    }
    if (!writeXlsxPartTree(entries, sheet.partPath, document))
        return Object.freeze([]);
    return Object.freeze([sheet.partPath]);
}
function validateEdit(edit: XlsxWorksheetPhoneticPropertiesEdit): void {
    if (!edit.sheetId)
        throw new TypeError('XLSX worksheet sheetId must not be empty');
    if (edit.properties !== null)
        validateXlsxPhoneticProperties(edit.properties);
}
