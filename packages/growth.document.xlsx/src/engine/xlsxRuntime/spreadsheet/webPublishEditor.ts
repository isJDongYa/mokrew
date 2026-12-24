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
import { itemAt } from '@mokrew/contracts/field-values';
import { isList } from './array.js';
import type { XlsxSetWebPublishItemsEdit, XlsxWebPublishItemEdit } from './spreadsheetTypes.js';
import type { OoxmlXmlDocument, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
import { firstOoxmlElement, ooxmlElement, ooxmlName, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseXlsxCellRangeReference } from './cellReference.js';
import { inspectXlsxPackage } from './package.js';
import { XLSX_WEB_SOURCE_TYPES, patchWebPublishRecords } from './webPublish.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { xlsxWorksheetChildOrder } from './worksheetSchema.js';
export function applyXlsxSetWebPublishItemsEdit(entries: Map<string, Uint8Array>, edit: XlsxSetWebPublishItemsEdit): readonly string[] {
    const inspection = inspectXlsxPackage(entries);
    const sheet = parseXlsxWorkbookModel(entries).sheets.find(({ id }: { id: string }) => id === edit.sheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${edit.sheetId}`);
    const chart = sheet.kind === 'chartSheet';
    if (!chart && sheet.kind !== 'worksheet')
        throw new Error(`XLSX ${sheet.kind} does not expose web publish items: ${sheet.name}`);
    if (!chart) parseXlsxWorksheetModel(entries, edit.sheetId);
    const document = readXlsxPartTree(entries, sheet.partPath);
    const root = requiredSheetRoot(document, inspection.profile.spreadsheetml, sheet.partPath, chart ? 'chartsheet' : 'worksheet');
    const existing = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'webPublishItems');
    if (edit.patch === true) {
        patchWebPublishRecords(existing, edit.items, inspection.profile.spreadsheetml, edit.sheetId);
        return Object.freeze(writeXlsxPartTree(entries, sheet.partPath, document) ? [sheet.partPath] : []);
    }
    const items = normalizeItems(edit);
    if (existing)
        root.children.splice(root.children.indexOf(existing), 1);
    if (items.length > 0) {
        const container = ooxmlElement(ooxmlName(root.name.prefix, 'webPublishItems', inspection.profile.spreadsheetml), [{ name: ooxmlName('', 'count', ''), value: String(items.length) }]);
        container.children = items.map((item) => {
            const element = ooxmlElement(ooxmlName(container.name.prefix, 'webPublishItem', inspection.profile.spreadsheetml), [
                { name: ooxmlName('', 'id', ''), value: String(item.id) },
                { name: ooxmlName('', 'divId', ''), value: item.divId },
                { name: ooxmlName('', 'sourceType', ''), value: item.sourceType },
                { name: ooxmlName('', 'destinationFile', ''), value: item.destinationFile },
            ]);
            if (item.sourceReference !== undefined) {
                setOoxmlAttribute(element, ooxmlName('', 'sourceRef', ''), item.sourceReference);
            }
            if (item.sourceObject !== undefined) {
                setOoxmlAttribute(element, ooxmlName('', 'sourceObject', ''), item.sourceObject);
            }
            if (item.title !== undefined)
                setOoxmlAttribute(element, ooxmlName('', 'title', ''), item.title);
            if (item.autoRepublish !== undefined) {
                setOoxmlAttribute(element, ooxmlName('', 'autoRepublish', ''), item.autoRepublish ? '1' : '0');
            }
            return element;
        });
        insertWorksheetChild(root, container);
    }
    if (!writeXlsxPartTree(entries, sheet.partPath, document))
        return Object.freeze([]);
    if (!chart) parseXlsxWorksheetModel(entries, edit.sheetId);
    return Object.freeze([sheet.partPath]);
}
function normalizeItems(edit: XlsxSetWebPublishItemsEdit): readonly XlsxWebPublishItemEdit[] {
    if (typeof edit.sheetId !== 'string' || !edit.sheetId.trim()) {
        throw new TypeError('XLSX web publish sheetId must not be empty');
    }
    if (edit.items === null)
        return Object.freeze([]);
    if (!isList(edit.items) || edit.items.length === 0) {
        throw new TypeError('XLSX web publish items must be a non-empty array or null');
    }
    const ids = new Set<number>();
    const divIds = new Set<string>();
    return Object.freeze(edit.items.map((item, index) => {
        if (!item || typeof item !== 'object')
            throw new TypeError(`XLSX web publish item ${index} must be an object`);
        if (!Number.isSafeInteger(item.id) || item.id < 0 || item.id > 0xFFFF_FFFF) {
            throw new TypeError(`XLSX web publish item id is invalid: ${item.id}`);
        }
        if (ids.has(item.id))
            throw new TypeError(`Duplicate XLSX web publish item id: ${item.id}`);
        ids.add(item.id);
        validateRequiredText(item.divId, 'div id');
        if (divIds.has(item.divId))
            throw new TypeError(`Duplicate XLSX web publish div id: ${item.divId}`);
        divIds.add(item.divId);
        if (!XLSX_WEB_SOURCE_TYPES.includes(item.sourceType)) {
            throw new TypeError(`XLSX web publish source type is invalid: ${item.sourceType}`);
        }
        const sourceReference = item.sourceReference === undefined
            ? undefined
            : parseXlsxCellRangeReference(item.sourceReference).reference;
        if (item.sourceType === 'range' && sourceReference === undefined) {
            throw new TypeError(`XLSX range web publish item ${item.id} requires source reference`);
        }
        if ((item.sourceType === 'pivotTable' || item.sourceType === 'query' || item.sourceType === 'label')
            && (item.sourceObject === undefined || item.sourceObject.length === 0)) {
            throw new TypeError(`XLSX ${item.sourceType} web publish item ${item.id} requires source object`);
        }
        if (item.sourceObject !== undefined)
            validateText(item.sourceObject, 'source object');
        validateRequiredText(item.destinationFile, 'destination file');
        if (item.title !== undefined)
            validateText(item.title, 'title');
        if (item.autoRepublish !== undefined && typeof item.autoRepublish !== 'boolean') {
            throw new TypeError('XLSX web publish autoRepublish must be a boolean');
        }
        return Object.freeze({
            id: item.id,
            divId: item.divId,
            sourceType: item.sourceType,
            ...(sourceReference !== undefined ? { sourceReference } : {}),
            ...(item.sourceObject !== undefined ? { sourceObject: item.sourceObject } : {}),
            destinationFile: item.destinationFile,
            ...(item.title !== undefined ? { title: item.title } : {}),
            ...(item.autoRepublish !== undefined ? { autoRepublish: item.autoRepublish } : {}),
        });
    }));
}
function validateRequiredText(value: string, label: string): void {
    validateText(value, label);
    if (!value.length)
        throw new TypeError(`XLSX web publish ${label} must not be empty`);
}
function validateText(value: string, label: string): void {
    if (typeof value !== 'string' || /[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/u.test(value)) {
        throw new TypeError(`XLSX web publish ${label} is invalid`);
    }
}
function requiredSheetRoot(document: OoxmlXmlDocument, namespaceUri: string, partPath: string, kind: string) {
    const roots = document.children.filter((node) => node.kind === 'element');
    if (roots.length !== 1 || itemAt(roots, 0).name.namespaceUri !== namespaceUri || itemAt(roots, 0).name.localName !== kind) {
        throw new Error(`XLSX worksheet root is invalid: ${partPath}`);
    }
    return itemAt(roots,0);
}
function insertWorksheetChild(root: OoxmlXmlElement, element: OoxmlXmlElement): void {
    const desired = requireWorksheetChildOrder('webPublishItems');
    const index = root.children.findIndex((node) => node.kind === 'element'
        && node.name.namespaceUri === root.name.namespaceUri
        && (root.name.localName === 'chartsheet'
            ? node.name.localName === 'extLst'
            : (xlsxWorksheetChildOrder(node.name.localName) ?? Number.MAX_SAFE_INTEGER) > desired));
    root.children.splice(index < 0 ? root.children.length : index, 0, element);
}
