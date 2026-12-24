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
import { optionalField, omitUndefined, itemAt } from '@mokrew/contracts/field-values';
import type {
  OpenWorksheet, WorksheetContext, XlsxDataValidationCollectionEdit, XlsxDataValidationCollectionModel,
  XlsxDataValidationModel, XlsxDataValidationSource, XlsxDeleteDataValidationEdit,
  XlsxSetDataValidationEdit, XlsxWorksheetModel,
} from './spreadsheetTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { encodeSpreadsheetText } from './spreadsheetText.js';
import { diffXlsxPartState, readXlsxPartTree, snapshotXlsxPartState, writeXlsxPartTree } from '../opc/partTrees.js';
import { newXlsxObjectIdentity } from './objectIdentity.js';
import { OOXML_NAMESPACE, SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { xlsxQuotedItems } from '@mokrew/xlsx-shared/validation-list';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { XLSX_DATA_VALIDATION_EXTENSION_URI, XLSX_DATA_VALIDATION_LIST_NAMESPACE, XLSX_DATA_VALIDATION_REVISION_NAMESPACE, XLSX_DATA_VALIDATION_X14_NAMESPACE, XLSX_DATA_VALIDATION_XM_NAMESPACE, dataValidationCollection, parseXlsxWorksheetDataValidations, validateXlsxDataValidationRule, } from './dataValidation.js';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { xlsxWorksheetChildOrder } from './worksheetSchema.js';
import { parseXlsxFormula } from './formulaLanguage.js';
// The extension host only declares formula1, formula2 and sqref. Keep
// incoming non-standard children readable but never author one. Both the
// AST planner and internal transfers use this decision before constructing
// a rule, so the saved rule and the active revision have the same identity.
function validationTarget(sheet: XlsxWorksheetModel, edit: XlsxSetDataValidationEdit, existing: XlsxDataValidationModel | undefined): XlsxSetDataValidationEdit {
    if (edit.listText == null) return edit;
    if (edit.source === 'x14' && (edit.type === 'custom' || !edit.listText.includes('"'))) {
        const {listText, ...other} = edit;
        const formula = { ...other, formula1: listText };
        validateXlsxDataValidationRule(formula);
        return formula;
    }
    const moving = existing?.source === 'x14';
    for (const state of [edit.referenceState, existing?.referenceState]) {
        if (state && (['edited', 'split', 'adjusted', 'adjust'] as const).some(key => state[key]))
            throw new Error('XLSX quoted validation cannot discard extension reference flags');
    }
    if (edit.source === 'base' && !moving) return edit;
    const { base, x14 } = sheet.dataValidationCollections;
    let collection = edit.collection;
    if (moving || (edit.source === 'x14' && !existing)) {
        const requested = editedCollection(x14 ?? base, edit);
        if (base && (['disablePrompts', 'xWindow', 'yWindow'] as const).some(key => base[key] !== requested[key]))
            throw new Error('XLSX quoted validation would change the prompt settings of other rules');
        // Pin the target's attribute presence as well as its values. The
        // compiler may see both containers again while replaying this edit.
        const target = base ?? requested;
        collection = omitUndefined({
            disablePrompts: target.disablePrompts,
            xWindow: target.explicitXWindow ? target.xWindow : null,
            yWindow: target.explicitYWindow ? target.yWindow : null,
        });
    }
    if (moving && sheet.dataValidations.some(rule => rule.source === 'base' && rule.uid === existing.uid))
        throw new Error('XLSX quoted validation would duplicate a base rule UID');
    const {referenceState: _referenceState, ...baseEdit} = edit;
    return { ...baseEdit, source: 'base' as const, ...optionalField('collection', collection) };
}
export function applyXlsxSetDataValidationEdit(entries: Map<string, Uint8Array>, edit: XlsxSetDataValidationEdit, plannedUid?: string): readonly string[] {
    const before = snapshotXlsxPartState(entries);
    const context = resolveContext(entries, edit.sheetId);
    validateXlsxDataValidationRule(edit);
    validateCollectionEdit(edit.collection);
    const existing = edit.validationId === undefined
        ? undefined
        : context.model.dataValidations.find(({ id }) => id === edit.validationId);
    if (edit.validationId !== undefined && !existing) {
        throw new Error(`XLSX data validation was not found: ${edit.validationId}`);
    }
    edit = validationTarget(context.model, edit, existing);
    const worksheet = openWorksheet(entries, context.sheet.partPath, context.spreadsheetNamespace);
    retainXlsxValidationIdentities(worksheet.root, context.spreadsheetNamespace, context.model.dataValidations);
    const replace = existing?.source === edit.source;
    if (existing && !replace) {
        removeValidationElement(worksheet.root, context.spreadsheetNamespace, existing.source, existing.index, existing.uid);
        cleanupEmptyValidationContainers(worksheet.root, context.spreadsheetNamespace);
    }
    const collection = context.model.dataValidationCollections[edit.source];
    const container = ensureValidationContainer(worksheet.root, context.spreadsheetNamespace, edit.source);
    applyCollectionAttributes(container, editedCollection(collection, edit));
    const uid = existing?.uid ?? plannedUid ?? newXlsxObjectIdentity(entries);
    const element = createValidationElement(worksheet.root, container, context.spreadsheetNamespace, edit, uid);
    if (replace) {
        const target = validationElement(container, existing.index, existing.uid);
        // A source may supply an application-specific approximation for
        // legacy readers. Preserve it verbatim when only the rule changes.
        if (existing.source === 'base' && existing.listText && existing.listText === edit.listText) {
            element.children = target.children;
            element.attributes.push(...target.attributes.filter(a => a.name.namespaceUri === OOXML_NAMESPACE.xmlns));
        }
        container.children[container.children.indexOf(target)] = element;
    } else container.children.push(element);
    setOoxmlAttribute(container, ooxmlName('', 'count', ''), String(childOoxmlElements(container, container.name.namespaceUri, 'dataValidation').length));
    writeXlsxPartTree(entries, context.sheet.partPath, worksheet.document);
    parseXlsxWorksheetModel(entries, edit.sheetId);
    return Object.freeze(diffXlsxPartState(before, entries));
}
export function applyXlsxDeleteDataValidationEdit(entries: Map<string, Uint8Array>, edit: XlsxDeleteDataValidationEdit): readonly string[] {
    const before = snapshotXlsxPartState(entries);
    const context = resolveContext(entries, edit.sheetId);
    const existing = context.model.dataValidations.find(({ id }) => id === edit.validationId);
    if (!existing)
        throw new Error(`XLSX data validation was not found: ${edit.validationId}`);
    const worksheet = openWorksheet(entries, context.sheet.partPath, context.spreadsheetNamespace);
    retainXlsxValidationIdentities(worksheet.root, context.spreadsheetNamespace, context.model.dataValidations);
    removeValidationElement(worksheet.root, context.spreadsheetNamespace, existing.source, existing.index, existing.uid);
    cleanupEmptyValidationContainers(worksheet.root, context.spreadsheetNamespace);
    writeXlsxPartTree(entries, context.sheet.partPath, worksheet.document);
    parseXlsxWorksheetModel(entries, edit.sheetId);
    return Object.freeze(diffXlsxPartState(before, entries));
}
type Collections = XlsxWorksheetModel['dataValidationCollections'];
export type ValidationEdit =
    | XlsxSetDataValidationEdit & {kind:'sheet.setDataValidation'}
    | XlsxDeleteDataValidationEdit & {kind:'sheet.deleteDataValidation'};
export function planXlsxDataValidationEdit(sheet: XlsxWorksheetModel, command: ValidationEdit, allocateObjectIdentity = newXlsxObjectIdentity) {
    const existing = sheet.dataValidations.find(({id}) => id === command.validationId);
    if (command.validationId !== undefined && !existing)
        throw new Error(`XLSX data validation was not found: ${command.validationId}`);
    if (command.kind === 'sheet.deleteDataValidation') {
        if (!existing) throw new Error('XLSX data validation ID is required');
        const validations = indexedRules(sheet.dataValidations.filter(rule => rule !== existing));
        return {validations, collections: updateCollections(sheet.dataValidationCollections, existing.source,
            validations.filter(rule=>rule.source===existing.source).length), existing};
    }
    validateXlsxDataValidationRule(command);
    validateCollectionEdit(command.collection);
    const edit = {...validationTarget(sheet, command, existing),kind:command.kind};
    if (edit.type === 'custom' && edit.formula1 !== existing?.formula1) {
        if (typeof edit.formula1 !== 'string') throw new TypeError('XLSX custom validation requires a formula');
        parseXlsxFormula(edit.formula1);
    }
    const uid = existing?.uid ?? allocateObjectIdentity();
    const ns = OOXML_NAMESPACE.spreadsheetml;
    const root = ooxmlElement(ooxmlName('', 'worksheet', ns));
    const container = ensureValidationContainer(root, ns, edit.source);
    container.children.push(createValidationElement(root, container, ns, edit, uid));
    const semantic = edit.source === 'base' && edit.listText
        ? processMarkupCompatibility({ kind: 'document', children: [root] }, SUPPORTED_XLSX_NAMESPACES).children[0] : root;
    if (semantic?.kind !== 'element') throw new Error('Missing XLSX data validation worksheet');
    const rule = parseXlsxWorksheetDataValidations(semantic, sheet.id, ns, root).validations[0];
    if (!rule) throw new Error('Missing XLSX data validation rule');
    const sameCollection = existing?.source === edit.source;
    const candidates = sheet.dataValidations.flatMap(item => item === existing ? sameCollection ? [rule] : [] : [item]);
    if (!sameCollection) candidates.push(rule);
    const validations = indexedRules(candidates);
    const collections = { ...sheet.dataValidationCollections };
    if (existing && !sameCollection) {
        const left = validations.filter(item => item.source === existing.source).length;
        if (left) collections[existing.source] = withCount(collections[existing.source], left);
        else delete collections[existing.source];
    }
    const count = validations.filter(item=>item.source===edit.source).length;
    collections[edit.source] = editedCollection(collections[edit.source], edit, count);
    const index = sameCollection && existing ? existing.index : count - 1;
    const assigned = validations.find(item => item.source === rule.source && item.index===index);
    if (!assigned) throw new Error('Missing XLSX data validation identity');
    return { validations, collections: Object.freeze(collections), uid, existing, edit, rule: assigned };
}
function withCount(collection: XlsxDataValidationCollectionModel|undefined, count: number) {
    if (!collection) throw new Error('Missing XLSX data validation collection');
    return Object.freeze({ ...collection, count, actualCount: count });
}
function updateCollections(collections: Collections, source: XlsxDataValidationSource, count: number) {
    const next = { ...collections };
    if (count) next[source] = withCount(next[source], count);
    else delete next[source];
    return Object.freeze(next);
}
function indexedRules(rules: readonly XlsxDataValidationModel[]) {
    return Object.freeze(['base', 'x14'].flatMap(source => rules.filter(rule => rule.source === source)
        .map((rule, index) => index === rule.index ? rule : Object.freeze({ ...rule, index }))));
}
function editedCollection(previous: XlsxDataValidationCollectionModel | undefined, edit: XlsxSetDataValidationEdit, count?: number) {
    const xWindow = edit.collection?.xWindow === null ? undefined :
        edit.collection?.xWindow ?? (previous?.explicitXWindow ? previous.xWindow : undefined);
    const yWindow = edit.collection?.yWindow === null ? undefined :
        edit.collection?.yWindow ?? (previous?.explicitYWindow ? previous.yWindow : undefined);
    return dataValidationCollection(edit.source, edit.collection?.disablePrompts ?? previous?.disablePrompts ?? false,
        xWindow, yWindow, count, count ?? 0);
}
function resolveContext(entries: Map<string, Uint8Array>, sheetId: string): WorksheetContext {
    if (!sheetId)
        throw new TypeError('XLSX worksheet sheetId must not be empty');
    const inspection = inspectXlsxPackage(entries);
    const sheet = parseXlsxWorkbookModel(entries).sheets.find(({ id }: { id: string }) => id === sheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${sheetId}`);
    if (sheet.kind !== 'worksheet')
        throw new Error(`XLSX ${sheet.kind} does not expose data validations: ${sheet.name}`);
    return {
        sheet,
        model: parseXlsxWorksheetModel(entries, sheetId),
        spreadsheetNamespace: inspection.profile.spreadsheetml,
    };
}
function openWorksheet(entries: Map<string, Uint8Array>, partPath: string, namespaceUri: string): OpenWorksheet {
    const document = readXlsxPartTree(entries, partPath);
    const roots = document.children.filter((node) => node.kind === 'element');
    if (roots.length !== 1 || itemAt(roots, 0).name.namespaceUri !== namespaceUri || itemAt(roots, 0).name.localName !== 'worksheet') {
        throw new Error(`XLSX worksheet root is invalid: ${partPath}`);
    }
    return { document, root: itemAt(roots, 0) };
}
function createValidationElement(root: OoxmlXmlElement, container: OoxmlXmlElement, spreadsheetNamespace: string, edit: XlsxSetDataValidationEdit, uid: string | undefined): OoxmlXmlElement {
    const namespaceUri = edit.source === 'base' ? spreadsheetNamespace : XLSX_DATA_VALIDATION_X14_NAMESPACE;
    const prefix = edit.source === 'base' ? container.name.prefix : ensureNamespace(root, 'x14', namespaceUri);
    const element = ooxmlElement(ooxmlName(prefix, 'dataValidation', namespaceUri));
    setDefaultedAttribute(element, 'type', edit.type, 'none');
    setDefaultedAttribute(element, 'errorStyle', edit.errorStyle, 'stop');
    setDefaultedAttribute(element, 'imeMode', edit.imeMode, 'noControl');
    if (!['none', 'list', 'custom'].includes(edit.type) || (edit.source === 'base' && edit.listText)) {
        setDefaultedAttribute(element, 'operator', edit.operator, 'between');
    }
    setTrueAttribute(element, 'allowBlank', edit.allowBlank);
    setTrueAttribute(element, 'showDropDown', edit.showDropDown);
    setTrueAttribute(element, 'showInputMessage', edit.showInputMessage);
    setTrueAttribute(element, 'showErrorMessage', edit.showErrorMessage);
    setNullableAttribute(element, 'errorTitle', edit.errorTitle);
    setNullableAttribute(element, 'error', edit.error);
    setNullableAttribute(element, 'promptTitle', edit.promptTitle);
    setNullableAttribute(element, 'prompt', edit.prompt);
    writeValidationUid(root, element, uid);
    const formula1 = optionalText(edit.formula1);
    const formula2 = optionalText(edit.formula2);
    const listText = optionalText(edit.listText);
    if (edit.source === 'base') {
        if (listText !== undefined)
            element.children.push(quotedListAlternate(prefix, spreadsheetNamespace, listText));
        if (formula1 !== undefined)
            element.children.push(textElement(element.name.prefix, 'formula1', spreadsheetNamespace, formula1));
        if (formula2 !== undefined)
            element.children.push(textElement(element.name.prefix, 'formula2', spreadsheetNamespace, formula2));
        setOoxmlAttribute(element, ooxmlName('', 'sqref', ''), edit.ranges.join(' '));
    }
    else {
        const xmPrefix = ensureNamespace(root, 'xm', XLSX_DATA_VALIDATION_XM_NAMESPACE);
        if (formula1 !== undefined)
            element.children.push(x14FormulaElement(prefix, xmPrefix, 'formula1', formula1));
        if (formula2 !== undefined)
            element.children.push(x14FormulaElement(prefix, xmPrefix, 'formula2', formula2));
        const sqref = textElement(xmPrefix, 'sqref', XLSX_DATA_VALIDATION_XM_NAMESPACE, edit.ranges.join(' '));
        for (const name of ['edited', 'split', 'adjusted', 'adjust'] as const) {
            if (edit.referenceState?.[name] === true)
                setOoxmlAttribute(sqref, ooxmlName('', name, ''), '1');
        }
        element.children.push(sqref);
        ensureIgnorablePrefix(root, prefix);
        ensureIgnorablePrefix(root, ensureNamespace(root, 'xr', XLSX_DATA_VALIDATION_REVISION_NAMESPACE));
    }
    return element;
}
// Excel's legacy branch uses a single string literal. The selected branch
// keeps the exact field boundaries even when an item contains a comma.
function quotedListAlternate(prefix: string, namespaceUri: string, listText: string) {
    const mc = OOXML_NAMESPACE.markupCompatibility;
    const mcPrefix = prefix === 'mc' ? 'compat' : 'mc';
    const listPrefix = prefix === 'x12ac' ? 'quoted' : 'x12ac';
    const legacy = '"' + (xlsxQuotedItems(listText)??[]).join(',').replaceAll('"', '""') + '"';
    return ooxmlElement(ooxmlName(mcPrefix, 'AlternateContent', mc), [
        { name: ooxmlName('xmlns', mcPrefix, OOXML_NAMESPACE.xmlns), value: mc },
        { name: ooxmlName('xmlns', listPrefix, OOXML_NAMESPACE.xmlns), value: XLSX_DATA_VALIDATION_LIST_NAMESPACE },
    ], [
        ooxmlElement(ooxmlName(mcPrefix, 'Choice', mc), [
            { name: ooxmlName('', 'Requires', ''), value: listPrefix },
        ], [textElement(listPrefix, 'list', XLSX_DATA_VALIDATION_LIST_NAMESPACE, encodeSpreadsheetText(listText))]),
        ooxmlElement(ooxmlName(mcPrefix, 'Fallback', mc), [], [
            textElement(prefix, 'formula1', namespaceUri, encodeSpreadsheetText(legacy)),
        ]),
    ]);
}
function x14FormulaElement(x14Prefix: string, xmPrefix: string, localName: 'formula1' | 'formula2', text: string): OoxmlXmlElement {
    return ooxmlElement(ooxmlName(x14Prefix, localName, XLSX_DATA_VALIDATION_X14_NAMESPACE), [], [
        textElement(xmPrefix, 'f', XLSX_DATA_VALIDATION_XM_NAMESPACE, text),
    ]);
}
function textElement(prefix: string, localName: string, namespaceUri: string, value: string): OoxmlXmlElement {
    return ooxmlElement(ooxmlName(prefix, localName, namespaceUri), [], [{ kind: 'text', value }]);
}
function removeValidationElement(root: OoxmlXmlElement, spreadsheetNamespace: string, source: XlsxDataValidationSource, index: number, uid: string | undefined): void {
    const container = findValidationContainer(root, spreadsheetNamespace, source);
    if (!container)
        throw new Error(`XLSX ${source} data validation container is missing`);
    const target = validationElement(container, index, uid);
    container.children.splice(container.children.indexOf(target), 1);
    setOoxmlAttribute(container, ooxmlName('', 'count', ''), String(childOoxmlElements(container, container.name.namespaceUri, 'dataValidation').length));
}
function validationElement(container: OoxmlXmlElement | undefined, index: number, uid?: string) {
    if (!container) throw new Error('XLSX data validation element is missing');
    const elements = childOoxmlElements(container, container.name.namespaceUri, 'dataValidation');
    const target = uid === undefined ? elements[index]
        : elements.find(element => getOoxmlAttribute(element, XLSX_DATA_VALIDATION_REVISION_NAMESPACE, 'uid')?.toUpperCase() === uid);
    if (!target) throw new Error('XLSX data validation element is missing');
    return target;
}
export function writeValidationUid(root: OoxmlXmlElement, element: OoxmlXmlElement, uid: string | undefined) {
    const prefix = ensureNamespace(root, 'xr', XLSX_DATA_VALIDATION_REVISION_NAMESPACE);
    setOoxmlAttribute(element, ooxmlName(prefix, 'uid', XLSX_DATA_VALIDATION_REVISION_NAMESPACE), uid);
    ensureIgnorablePrefix(root, prefix);
}
export function retainXlsxValidationIdentities(root: OoxmlXmlElement, spreadsheetNamespace: string, rules: Iterable<{index:number;uid?:string;source:string}, void, void>) {
    for (const [source, collection] of Map.groupBy(rules, rule => rule.source)) {
        if (source !== 'base' && source !== 'x14') throw new Error('Unexpected XLSX validation source: '+source);
        const container = findValidationContainer(root, spreadsheetNamespace, source);
        for (const { index, uid } of collection) {
            const element = validationElement(container, index);
            if (getOoxmlAttribute(element, XLSX_DATA_VALIDATION_REVISION_NAMESPACE, 'uid') === undefined) {
                writeValidationUid(root, element, uid);
            }
        }
    }
}
function ensureValidationContainer(root: OoxmlXmlElement, spreadsheetNamespace: string, source: XlsxDataValidationSource): OoxmlXmlElement {
    const existing = findValidationContainer(root, spreadsheetNamespace, source);
    if (existing)
        return existing;
    if (source === 'base') {
        const container = ooxmlElement(ooxmlName(root.name.prefix, 'dataValidations', spreadsheetNamespace));
        insertWorksheetChild(root, spreadsheetNamespace, container);
        return container;
    }
    const x14Prefix = ensureNamespace(root, 'x14', XLSX_DATA_VALIDATION_X14_NAMESPACE);
    const extensionList = ensureExtensionList(root, spreadsheetNamespace);
    let extension = childOoxmlElements(extensionList, spreadsheetNamespace, 'ext')
        .find((candidate) => getOoxmlAttribute(candidate, undefined, 'uri')?.toUpperCase() === XLSX_DATA_VALIDATION_EXTENSION_URI);
    if (!extension) {
        extension = ooxmlElement(ooxmlName(extensionList.name.prefix, 'ext', spreadsheetNamespace), [
            { name: ooxmlName('', 'uri', ''), value: XLSX_DATA_VALIDATION_EXTENSION_URI },
        ]);
        extensionList.children.push(extension);
    }
    const container = ooxmlElement(ooxmlName(x14Prefix, 'dataValidations', XLSX_DATA_VALIDATION_X14_NAMESPACE));
    extension.children.push(container);
    ensureIgnorablePrefix(root, x14Prefix);
    return container;
}
function findValidationContainer(root: OoxmlXmlElement, spreadsheetNamespace: string, source: XlsxDataValidationSource): OoxmlXmlElement | undefined {
    if (source === 'base')
        return firstOoxmlElement(root, spreadsheetNamespace, 'dataValidations');
    const extensionList = firstOoxmlElement(root, spreadsheetNamespace, 'extLst');
    const extension = extensionList && childOoxmlElements(extensionList, spreadsheetNamespace, 'ext')
        .find((candidate) => getOoxmlAttribute(candidate, undefined, 'uri')?.toUpperCase() === XLSX_DATA_VALIDATION_EXTENSION_URI);
    return extension && childOoxmlElements(extension, XLSX_DATA_VALIDATION_X14_NAMESPACE, 'dataValidations')[0];
}
function cleanupEmptyValidationContainers(root: OoxmlXmlElement, spreadsheetNamespace: string): void {
    const base = findValidationContainer(root, spreadsheetNamespace, 'base');
    if (base && childOoxmlElements(base, spreadsheetNamespace, 'dataValidation').length === 0) {
        root.children.splice(root.children.indexOf(base), 1);
    }
    const extensionList = firstOoxmlElement(root, spreadsheetNamespace, 'extLst');
    if (!extensionList)
        return;
    const extension = childOoxmlElements(extensionList, spreadsheetNamespace, 'ext')
        .find((candidate) => getOoxmlAttribute(candidate, undefined, 'uri')?.toUpperCase() === XLSX_DATA_VALIDATION_EXTENSION_URI);
    if (extension) {
        const container = childOoxmlElements(extension, XLSX_DATA_VALIDATION_X14_NAMESPACE, 'dataValidations')[0];
        if (container && childOoxmlElements(container, XLSX_DATA_VALIDATION_X14_NAMESPACE, 'dataValidation').length === 0) {
            extension.children.splice(extension.children.indexOf(container), 1);
        }
        if (childOoxmlElements(extension).length === 0)
            extensionList.children.splice(extensionList.children.indexOf(extension), 1);
    }
    if (childOoxmlElements(extensionList).length === 0)
        root.children.splice(root.children.indexOf(extensionList), 1);
}
function ensureExtensionList(root: OoxmlXmlElement, spreadsheetNamespace: string): OoxmlXmlElement {
    const existing = firstOoxmlElement(root, spreadsheetNamespace, 'extLst');
    if (existing)
        return existing;
    const extensionList = ooxmlElement(ooxmlName(root.name.prefix, 'extLst', spreadsheetNamespace));
    insertWorksheetChild(root, spreadsheetNamespace, extensionList);
    return extensionList;
}
function insertWorksheetChild(root: OoxmlXmlElement, namespaceUri: string, element: OoxmlXmlElement): void {
    const order = xlsxWorksheetChildOrder(element.name.localName);
    if (order === undefined)
        throw new Error(`XLSX worksheet child is unsupported: ${element.name.localName}`);
    const insertion = root.children.findIndex((node) => node.kind === 'element'
        && node.name.namespaceUri === namespaceUri
        && (xlsxWorksheetChildOrder(node.name.localName) ?? Number.MAX_SAFE_INTEGER) > order);
    root.children.splice(insertion >= 0 ? insertion : root.children.length, 0, element);
}
function applyCollectionAttributes(element: OoxmlXmlElement, value: XlsxDataValidationCollectionModel): void {
    setOoxmlAttribute(element, ooxmlName('', 'disablePrompts', ''), value.disablePrompts ? '1' : undefined);
    setOoxmlAttribute(element, ooxmlName('', 'xWindow', ''), value.explicitXWindow ? String(value.xWindow) : undefined);
    setOoxmlAttribute(element, ooxmlName('', 'yWindow', ''), value.explicitYWindow ? String(value.yWindow) : undefined);
}
function validateCollectionEdit(value: XlsxDataValidationCollectionEdit | undefined): void {
    if (!value)
        return;
    if (value.disablePrompts !== undefined && typeof value.disablePrompts !== 'boolean') {
        throw new TypeError('XLSX data validation disablePrompts must be boolean');
    }
    for (const name of ['xWindow', 'yWindow'] as const) {
        const coordinate = value[name];
        if (coordinate !== undefined && coordinate !== null
            && (!Number.isInteger(coordinate) || coordinate < 0 || coordinate > 65_535)) {
            throw new RangeError(`XLSX data validation ${name} must be an integer from 0 through 65535`);
        }
    }
}
function setDefaultedAttribute(element: OoxmlXmlElement, name: string, value: string | undefined, fallback: string): void {
    setOoxmlAttribute(element, ooxmlName('', name, ''), value === undefined || value === fallback ? undefined : value);
}
function setTrueAttribute(element: OoxmlXmlElement, name: string, value: boolean | undefined): void {
    setOoxmlAttribute(element, ooxmlName('', name, ''), value ? '1' : undefined);
}
function setNullableAttribute(element: OoxmlXmlElement, name: string, value: string | null | undefined): void {
    setOoxmlAttribute(element, ooxmlName('', name, ''), value === null || value === undefined ? undefined : value);
}
function optionalText(value: string | null | undefined): string | undefined {
    return value === null || value === undefined ? undefined : value;
}
function ensureNamespace(root: OoxmlXmlElement, preferred: string, namespaceUri: string): string {
    const existing = root.attributes.find(({ name, value }) => name.namespaceUri === OOXML_NAMESPACE.xmlns && value === namespaceUri);
    if (existing)
        return existing.name.localName;
    let prefix = preferred;
    let suffix = 2;
    while (root.attributes.some(({ name }) => name.namespaceUri === OOXML_NAMESPACE.xmlns && name.localName === prefix)) {
        prefix = `${preferred}${suffix++}`;
    }
    root.attributes.push({ name: ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), value: namespaceUri });
    return prefix;
}
function ensureIgnorablePrefix(root: OoxmlXmlElement, prefix: string): void {
    const mcPrefix = ensureNamespace(root, 'mc', OOXML_NAMESPACE.markupCompatibility);
    const raw = getOoxmlAttribute(root, OOXML_NAMESPACE.markupCompatibility, 'Ignorable') ?? '';
    const prefixes = new Set(raw.trim().split(/\s+/u).filter(Boolean));
    prefixes.add(prefix);
    setOoxmlAttribute(root, ooxmlName(mcPrefix, 'Ignorable', OOXML_NAMESPACE.markupCompatibility), [...prefixes].join(' '));
}
