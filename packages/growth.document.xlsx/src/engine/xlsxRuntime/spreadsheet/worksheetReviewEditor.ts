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
import {isList} from './array.js';
import type {
  WorksheetReviewEditContext, XlsxSetCellWatchesEdit, XlsxSetIgnoredErrorsEdit,
  XlsxSetProtectedRangesEdit, XlsxSetScenariosEdit, XlsxSetWorksheetProtectionEdit,
  XlsxWorksheetProtectionEdit,
} from './spreadsheetTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { partitionReviewEdit } from './worksheetReviewExtensions.js';
import { ensureExtensionNamespace } from './layoutAttributes.js';
import { getOoxmlAttribute, childOoxmlElements, firstOoxmlElement, ooxmlElement, ooxmlName, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectXlsxPackage } from './package.js';
import { validateXlsxPasswordVerifier } from './workbookModel.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { XLSX_WORKSHEET_PROTECTION_BOOLEAN_FIELDS, XLSX_IGNORED_ERROR_BOOLEAN_FIELDS, } from './worksheetReview.js';
import { xlsxWorksheetChildOrder } from './worksheetSchema.js';
import { formatXlsxCellReference, parseXlsxCellReference, parseXlsxSequenceOfReferences, } from './cellReference.js';
export function applyXlsxSetWorksheetProtectionEdit(entries: Map<string, Uint8Array>, edit: XlsxSetWorksheetProtectionEdit): readonly string[] {
    validateEdit(edit);
    const inspection = inspectXlsxPackage(entries);
    const sheet = parseXlsxWorkbookModel(entries).sheets.find(({ id }: { id: string }) => id === edit.sheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${edit.sheetId}`);
    if (sheet.kind !== 'worksheet')
        throw new Error(`XLSX ${sheet.kind} does not expose worksheet protection: ${sheet.name}`);
    parseXlsxWorksheetModel(entries, edit.sheetId);
    const document = readXlsxPartTree(entries, sheet.partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== inspection.profile.spreadsheetml || root.name.localName !== 'worksheet') {
        throw new Error(`XLSX worksheet root is invalid: ${sheet.partPath}`);
    }
    const existing = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'sheetProtection');
    if (edit.protection === null) {
        if (existing)
            root.children.splice(root.children.indexOf(existing), 1);
    }
    else {
        const element = existing ?? insertProtection(root, inspection.profile.spreadsheetml);
        for (const field of XLSX_WORKSHEET_PROTECTION_BOOLEAN_FIELDS) {
            const value = edit.protection[field as keyof typeof edit.protection];
            if (value !== undefined)
                setOoxmlAttribute(element, ooxmlName('', field, ''), value ? '1' : '0');
        }
        if (edit.protection.verifier !== undefined)
            setVerifier(element, edit.protection.verifier);
    }
    if (!writeXlsxPartTree(entries, sheet.partPath, document))
        return Object.freeze([]);
    return Object.freeze([sheet.partPath]);
}
export function applyXlsxSetProtectedRangesEdit(entries: Map<string, Uint8Array>, edit: XlsxSetProtectedRangesEdit): readonly string[] {
    validateProtectedRangesEdit(edit);
    const inspection = inspectXlsxPackage(entries);
    const sheet = parseXlsxWorkbookModel(entries).sheets.find(({ id }: { id: string }) => id === edit.sheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${edit.sheetId}`);
    if (sheet.kind !== 'worksheet')
        throw new Error(`XLSX ${sheet.kind} does not expose protected ranges: ${sheet.name}`);
    parseXlsxWorksheetModel(entries, edit.sheetId);
    const document = readXlsxPartTree(entries, sheet.partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== inspection.profile.spreadsheetml || root.name.localName !== 'worksheet') {
        throw new Error(`XLSX worksheet root is invalid: ${sheet.partPath}`);
    }
    const ranges=partitionReviewEdit(root as Parameters<typeof partitionReviewEdit>[0],'protectedRanges',edit.ranges as Parameters<typeof partitionReviewEdit>[2]);
    const existing = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'protectedRanges');
    if (existing)
        root.children.splice(root.children.indexOf(existing), 1);
    if (ranges) {
        const container = insertWorksheetChild(root, inspection.profile.spreadsheetml, 'protectedRanges');
        container.children = ranges.map((range) => {
            if (!range.name) throw new Error('Missing XLSX protected range name');
            const element = ooxmlElement(ooxmlName(container.name.prefix, 'protectedRange', inspection.profile.spreadsheetml), [
                { name: ooxmlName('', 'sqref', ''), value: parseXlsxSequenceOfReferences(range.ranges.join(' ')).join(' ') },
                { name: ooxmlName('', 'name', ''), value: range.name },
            ]);
            if (range.verifier)
                setVerifier(element, range.verifier as XlsxWorksheetProtectionEdit['verifier']);
            element.children = (range.securityDescriptors ?? []).map((descriptor) => ooxmlElement(ooxmlName(container.name.prefix, 'securityDescriptor', inspection.profile.spreadsheetml), [], descriptor ? [{ kind: 'text', value: descriptor }] : []));
            return element;
        });
    }
    if (!writeXlsxPartTree(entries, sheet.partPath, document))
        return Object.freeze([]);
    return Object.freeze([sheet.partPath]);
}
export function applyXlsxSetScenariosEdit(entries: Map<string, Uint8Array>, edit: XlsxSetScenariosEdit): readonly string[] {
    validateScenariosEdit(edit);
    const inspection = inspectXlsxPackage(entries);
    const sheet = parseXlsxWorkbookModel(entries).sheets.find(({ id }: { id: string }) => id === edit.sheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${edit.sheetId}`);
    if (sheet.kind !== 'worksheet')
        throw new Error(`XLSX ${sheet.kind} does not expose scenarios: ${sheet.name}`);
    parseXlsxWorksheetModel(entries, edit.sheetId);
    const document = readXlsxPartTree(entries, sheet.partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== inspection.profile.spreadsheetml || root.name.localName !== 'worksheet') {
        throw new Error(`XLSX worksheet root is invalid: ${sheet.partPath}`);
    }
    const existing = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'scenarios');
    if (existing)
        root.children.splice(root.children.indexOf(existing), 1);
    if (edit.scenarios) {
        const scenarios = edit.scenarios;
        const container = insertWorksheetChild(root, inspection.profile.spreadsheetml, 'scenarios');
        if (scenarios.current !== undefined)
            setOoxmlAttribute(container, ooxmlName('', 'current', ''), String(scenarios.current));
        if (scenarios.show !== undefined)
            setOoxmlAttribute(container, ooxmlName('', 'show', ''), String(scenarios.show));
        if (scenarios.summaryRanges?.length) {
            setOoxmlAttribute(container, ooxmlName('', 'sqref', ''), parseXlsxSequenceOfReferences(scenarios.summaryRanges.join(' ')).join(' '));
        }
        container.children = scenarios.items.map((item) => {
            const scenario = ooxmlElement(ooxmlName(container.name.prefix, 'scenario', inspection.profile.spreadsheetml), [
                { name: ooxmlName('', 'name', ''), value: item.name },
                { name: ooxmlName('', 'count', ''), value: String(item.inputs.length) },
            ]);
            if (item.locked !== undefined)
                setOoxmlAttribute(scenario, ooxmlName('', 'locked', ''), item.locked ? '1' : '0');
            if (item.hidden !== undefined)
                setOoxmlAttribute(scenario, ooxmlName('', 'hidden', ''), item.hidden ? '1' : '0');
            if (item.user !== undefined)
                setOoxmlAttribute(scenario, ooxmlName('', 'user', ''), item.user);
            if (item.comment !== undefined)
                setOoxmlAttribute(scenario, ooxmlName('', 'comment', ''), item.comment);
            scenario.children = item.inputs.map((input) => {
                const element = ooxmlElement(ooxmlName(container.name.prefix, 'inputCells', inspection.profile.spreadsheetml), [
                    { name: ooxmlName('', 'r', ''), value: normalizeCellReference(input.reference) },
                    { name: ooxmlName('', 'val', ''), value: input.value },
                ]);
                if (input.deleted !== undefined)
                    setOoxmlAttribute(element, ooxmlName('', 'deleted', ''), input.deleted ? '1' : '0');
                if (input.undone !== undefined)
                    setOoxmlAttribute(element, ooxmlName('', 'undone', ''), input.undone ? '1' : '0');
                if (input.numberFormatId !== undefined) {
                    setOoxmlAttribute(element, ooxmlName('', 'numFmtId', ''), String(input.numberFormatId));
                }
                return element;
            });
            return scenario;
        });
    }
    if (!writeXlsxPartTree(entries, sheet.partPath, document))
        return Object.freeze([]);
    return Object.freeze([sheet.partPath]);
}
export function applyXlsxSetCellWatchesEdit(entries: Map<string, Uint8Array>, edit: XlsxSetCellWatchesEdit): readonly string[] {
    validateCellWatchesEdit(edit);
    const context = openWorksheetForReviewEdit(entries, edit.sheetId, 'cell watches');
    const existing = firstOoxmlElement(context.root, context.namespaceUri, 'cellWatches');
    if (existing)
        context.root.children.splice(context.root.children.indexOf(existing), 1);
    if (edit.watches) {
        const container = insertWorksheetChild(context.root, context.namespaceUri, 'cellWatches');
        container.children = edit.watches.map((watch) => ooxmlElement(ooxmlName(container.name.prefix, 'cellWatch', context.namespaceUri), [{ name: ooxmlName('', 'r', ''), value: normalizeCellReference(watch.reference) }]));
    }
    return finishWorksheetReviewEdit(entries, context);
}
export function applyXlsxSetIgnoredErrorsEdit(entries: Map<string, Uint8Array>, edit: XlsxSetIgnoredErrorsEdit): readonly string[] {
    validateIgnoredErrorsEdit(edit);
    const context = openWorksheetForReviewEdit(entries, edit.sheetId, 'ignored errors');
    const errors=partitionReviewEdit(context.root as Parameters<typeof partitionReviewEdit>[0],'ignoredErrors',edit.errors as Parameters<typeof partitionReviewEdit>[2]);
    const existing = firstOoxmlElement(context.root, context.namespaceUri, 'ignoredErrors');
    const extensionList = existing
        ? childElement(existing, context.namespaceUri, 'extLst')
        : undefined;
    if (existing)
        context.root.children.splice(context.root.children.indexOf(existing), 1);
    if (errors) {
        const container = insertWorksheetChild(context.root, context.namespaceUri, 'ignoredErrors');
        // Keep local namespace bindings and foreign attributes attached to
        // the same range. A changed range must not inherit another rule's flag.
        if (existing) container.attributes = existing.attributes;
        const previous = new Map<string, OoxmlXmlElement[]>();
        for (const rule of existing ? childOoxmlElements(existing, context.namespaceUri, 'ignoredError') : []) {
            const ranges = parseXlsxSequenceOfReferences(getOoxmlAttribute(rule, '', 'sqref')??'').join(' ');
            const rules = previous.get(ranges);
            if (rules) rules.push(rule);
            else previous.set(ranges, [rule]);
        }
        container.children = errors.map((error) => {
            const ranges = parseXlsxSequenceOfReferences(error.ranges.join(' ')).join(' ');
            const source = previous.get(ranges)?.shift();
            const element = ooxmlElement(ooxmlName(container.name.prefix, 'ignoredError', context.namespaceUri),
                source?.attributes.filter(({ name }) => name.namespaceUri) ?? []);
            setOoxmlAttribute(element, ooxmlName('', 'sqref', ''), ranges);
            if (error.misleadingFormat !== undefined) {
                const uri = OOXML_NAMESPACE.spreadsheetMisleadingFormat;
                const prefix = element.attributes.find(a => a.name.namespaceUri === uri && a.name.localName === 'misleadingFormat')
                    ?.name.prefix ?? ensureExtensionNamespace(context.root as Parameters<typeof ensureExtensionNamespace>[0], uri, 'x19', [container, element]);
                setOoxmlAttribute(element, ooxmlName(prefix, 'misleadingFormat', uri), error.misleadingFormat ? '1' : '0');
            }
            for (const field of XLSX_IGNORED_ERROR_BOOLEAN_FIELDS) {
                if (error[field] !== undefined) {
                    setOoxmlAttribute(element, ooxmlName('', field, ''), error[field] ? '1' : '0');
                }
            }
            return element;
        });
        if (extensionList)
            container.children.push(extensionList);
    }
    return finishWorksheetReviewEdit(entries, context);
}
function insertProtection(root: OoxmlXmlElement, namespaceUri: string): OoxmlXmlElement {
    return insertWorksheetChild(root, namespaceUri, 'sheetProtection');
}
function insertWorksheetChild(root: OoxmlXmlElement, namespaceUri: string, kind: 'sheetProtection' | 'protectedRanges' | 'scenarios' | 'cellWatches' | 'ignoredErrors'): OoxmlXmlElement {
    const element = ooxmlElement(ooxmlName(root.name.prefix, kind, namespaceUri));
    const order = requireWorksheetChildOrder(kind);
    const index = root.children.findIndex((node) => node.kind === 'element'
        && node.name.namespaceUri === namespaceUri
        && (xlsxWorksheetChildOrder(node.name.localName) ?? Number.MAX_SAFE_INTEGER) > order);
    root.children.splice(index < 0 ? root.children.length : index, 0, element);
    return element;
}
function setVerifier(element: OoxmlXmlElement, verifier: XlsxWorksheetProtectionEdit['verifier']): void {
    for (const name of ['algorithmName', 'hashValue', 'saltValue', 'spinCount']) {
        setOoxmlAttribute(element, ooxmlName('', name, ''), undefined);
    }
    if (!verifier)
        return;
    validateXlsxPasswordVerifier(verifier, 'worksheet protection password verifier');
    if (verifier.kind !== 'modern') {
        throw new TypeError('XLSX worksheet protection only supports the standard modern password verifier');
    }
    setOoxmlAttribute(element, ooxmlName('', 'algorithmName', ''), verifier.algorithm);
    setOoxmlAttribute(element, ooxmlName('', 'hashValue', ''), verifier.hash);
    setOoxmlAttribute(element, ooxmlName('', 'saltValue', ''), verifier.salt);
    setOoxmlAttribute(element, ooxmlName('', 'spinCount', ''), String(verifier.spinCount));
}
function validateEdit(edit: XlsxSetWorksheetProtectionEdit): void {
    if (!edit.sheetId)
        throw new TypeError('XLSX worksheet sheetId must not be empty');
    if (edit.protection === null)
        return;
    if (!edit.protection || typeof edit.protection !== 'object') {
        throw new TypeError('XLSX worksheet protection edit must be an object or null');
    }
    for (const field of XLSX_WORKSHEET_PROTECTION_BOOLEAN_FIELDS) {
        const value = edit.protection[field as keyof typeof edit.protection];
        if (value !== undefined && typeof value !== 'boolean') {
            throw new TypeError(`XLSX worksheet protection ${field} must be a boolean`);
        }
    }
    if (edit.protection.verifier) {
        validateXlsxPasswordVerifier(edit.protection.verifier, 'worksheet protection password verifier');
        if (edit.protection.verifier.kind !== 'modern') {
            throw new TypeError('XLSX worksheet protection only supports the standard modern password verifier');
        }
    }
}
function validateProtectedRangesEdit(edit: XlsxSetProtectedRangesEdit): void {
    if (!edit.sheetId)
        throw new TypeError('XLSX worksheet sheetId must not be empty');
    if (edit.ranges === null)
        return;
    if (!isList(edit.ranges) || edit.ranges.length === 0) {
        throw new TypeError('XLSX protected ranges must be a non-empty array or null');
    }
    const names = new Set<string>();
    for (const range of edit.ranges) {
        if (!range.name)
            throw new TypeError('XLSX protected range name must not be empty');
        const normalizedName = range.name.toLocaleLowerCase('en-US');
        if (names.has(normalizedName))
            throw new TypeError(`Duplicate XLSX protected range name: ${range.name}`);
        names.add(normalizedName);
        if (!isList(range.ranges) || range.ranges.length === 0) {
            throw new TypeError(`XLSX protected range ${range.name} must contain at least one cell range`);
        }
        parseXlsxSequenceOfReferences(range.ranges.join(' '));
        if (range.verifier) {
            validateXlsxPasswordVerifier(range.verifier, `protected range ${range.name} password verifier`);
            if (range.verifier.kind !== 'modern' && !('source' in range && range.source==='x14')) {
                throw new TypeError('XLSX protected ranges only support the standard modern password verifier');
            }
        }
        if (range.securityDescriptors !== undefined
            && (!isList(range.securityDescriptors)
                || range.securityDescriptors.some((descriptor) => typeof descriptor !== 'string'))) {
            throw new TypeError(`XLSX protected range ${range.name} security descriptors must be strings`);
        }
    }
}
function validateScenariosEdit(edit: XlsxSetScenariosEdit): void {
    if (!edit.sheetId)
        throw new TypeError('XLSX worksheet sheetId must not be empty');
    if (edit.scenarios === null)
        return;
    if (!edit.scenarios || typeof edit.scenarios !== 'object') {
        throw new TypeError('XLSX scenarios edit must be an object or null');
    }
    const { current, show, summaryRanges, items } = edit.scenarios;
    if (!isList(items) || items.length === 0) {
        throw new TypeError('XLSX scenarios must contain at least one scenario');
    }
    validateScenarioIndex(current, items.length, 'current');
    validateScenarioIndex(show, items.length, 'show');
    if (summaryRanges !== undefined) {
        if (!isList(summaryRanges))
            throw new TypeError('XLSX scenario summaryRanges must be an array');
        if (summaryRanges.length)
            parseXlsxSequenceOfReferences(summaryRanges.join(' '));
    }
    const names = new Set<string>();
    for (const item of items) {
        if (!item || typeof item !== 'object' || !item.name)
            throw new TypeError('XLSX scenario name must not be empty');
        const normalizedName = item.name.toLocaleLowerCase('en-US');
        if (names.has(normalizedName))
            throw new TypeError(`Duplicate XLSX scenario name: ${item.name}`);
        names.add(normalizedName);
        if (item.locked !== undefined && typeof item.locked !== 'boolean')
            throw new TypeError(`XLSX scenario ${item.name} locked must be a boolean`);
        if (item.hidden !== undefined && typeof item.hidden !== 'boolean')
            throw new TypeError(`XLSX scenario ${item.name} hidden must be a boolean`);
        if (item.user !== undefined && typeof item.user !== 'string')
            throw new TypeError(`XLSX scenario ${item.name} user must be a string`);
        if (item.comment !== undefined && typeof item.comment !== 'string')
            throw new TypeError(`XLSX scenario ${item.name} comment must be a string`);
        if (!isList(item.inputs) || item.inputs.length === 0) {
            throw new TypeError(`XLSX scenario ${item.name} must contain at least one input cell`);
        }
        const references = new Set<string>();
        for (const input of item.inputs) {
            if (!input || typeof input !== 'object')
                throw new TypeError(`XLSX scenario ${item.name} input must be an object`);
            if (typeof input.reference !== 'string' || !input.reference)
                throw new TypeError(`XLSX scenario ${item.name} input reference is required`);
            const reference = normalizeCellReference(input.reference);
            if (references.has(reference))
                throw new TypeError(`Duplicate XLSX scenario ${item.name} input reference: ${reference}`);
            references.add(reference);
            if (typeof input.value !== 'string')
                throw new TypeError(`XLSX scenario ${item.name} input value must be a string`);
            if (input.deleted !== undefined && typeof input.deleted !== 'boolean')
                throw new TypeError(`XLSX scenario ${item.name} input deleted must be a boolean`);
            if (input.undone !== undefined && typeof input.undone !== 'boolean')
                throw new TypeError(`XLSX scenario ${item.name} input undone must be a boolean`);
            if (input.numberFormatId !== undefined
                && (!Number.isInteger(input.numberFormatId) || input.numberFormatId < 0 || input.numberFormatId > 0xFFFF_FFFF)) {
                throw new TypeError(`XLSX scenario ${item.name} input numberFormatId must be an unsigned 32-bit integer`);
            }
        }
    }
}
function validateScenarioIndex(value: number | undefined, count: number, name: string): void {
    if (value === undefined)
        return;
    if (!Number.isInteger(value) || value < 0 || value >= count) {
        throw new TypeError(`XLSX scenarios ${name} index is out of range: ${value}`);
    }
}
function normalizeCellReference(value: string): string {
    return formatXlsxCellReference(parseXlsxCellReference(value));
}
function validateCellWatchesEdit(edit: XlsxSetCellWatchesEdit): void {
    if (!edit.sheetId)
        throw new TypeError('XLSX worksheet sheetId must not be empty');
    if (edit.watches === null)
        return;
    if (!isList(edit.watches) || edit.watches.length === 0) {
        throw new TypeError('XLSX cell watches must be a non-empty array or null');
    }
    const references = new Set<string>();
    for (const watch of edit.watches) {
        if (!watch || typeof watch !== 'object' || typeof watch.reference !== 'string' || !watch.reference) {
            throw new TypeError('XLSX cell watch reference is required');
        }
        const reference = normalizeCellReference(watch.reference);
        if (references.has(reference))
            throw new TypeError(`Duplicate XLSX cell watch reference: ${reference}`);
        references.add(reference);
    }
}
function validateIgnoredErrorsEdit(edit: XlsxSetIgnoredErrorsEdit): void {
    if (!edit.sheetId)
        throw new TypeError('XLSX worksheet sheetId must not be empty');
    if (edit.errors === null)
        return;
    if (!isList(edit.errors) || edit.errors.length === 0) {
        throw new TypeError('XLSX ignored errors must be a non-empty array or null');
    }
    for (const error of edit.errors) {
        if (!error || typeof error !== 'object' || !isList(error.ranges) || error.ranges.length === 0) {
            throw new TypeError('XLSX ignored error must contain at least one cell range');
        }
        parseXlsxSequenceOfReferences(error.ranges.join(' '));
        for (const field of [...XLSX_IGNORED_ERROR_BOOLEAN_FIELDS, 'misleadingFormat'] as const) {
            const value = field === 'misleadingFormat'
                ? ('misleadingFormat' in error ? error.misleadingFormat : undefined)
                : error[field];
            if (value !== undefined && typeof value !== 'boolean') {
                throw new TypeError(`XLSX ignored error ${field} must be a boolean`);
            }
        }
    }
}
function openWorksheetForReviewEdit(entries: Map<string, Uint8Array>, sheetId: string, capability: string): WorksheetReviewEditContext {
    const inspection = inspectXlsxPackage(entries);
    const sheet = parseXlsxWorkbookModel(entries).sheets.find(({ id }: { id: string }) => id === sheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${sheetId}`);
    if (sheet.kind !== 'worksheet')
        throw new Error(`XLSX ${sheet.kind} does not expose ${capability}: ${sheet.name}`);
    parseXlsxWorksheetModel(entries, sheetId);
    const document = readXlsxPartTree(entries, sheet.partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== inspection.profile.spreadsheetml || root.name.localName !== 'worksheet') {
        throw new Error(`XLSX worksheet root is invalid: ${sheet.partPath}`);
    }
    return { document, root, partPath: sheet.partPath, namespaceUri: inspection.profile.spreadsheetml };
}
function finishWorksheetReviewEdit(entries: Map<string, Uint8Array>, context: WorksheetReviewEditContext): readonly string[] {
    if (!writeXlsxPartTree(entries, context.partPath, context.document))
        return Object.freeze([]);
    return Object.freeze([context.partPath]);
}
function childElement(parent: OoxmlXmlElement, namespaceUri: string, localName: string): OoxmlXmlElement | undefined {
    return parent.children.find((node): node is OoxmlXmlElement => node.kind === 'element' && node.name.namespaceUri === namespaceUri && node.name.localName === localName);
}
