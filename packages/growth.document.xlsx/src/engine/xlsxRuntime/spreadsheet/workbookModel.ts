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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { isList } from './array.js';
import type { XlsxWorkbookSheetModel, XlsxPackageInspection, XlsxPasswordVerifier, XlsxSheetKind } from './spreadsheetTypes.js';
import type { OoxmlArchiveEntries, OoxmlXmlDocument, OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { worksheetNameIssue } from '@mokrew/xlsx-shared/worksheet-name';
import { fixedArrayChains, isArrayChainChild } from '../compatibility/arrayChain.js';
import { hasChainPayload } from './chainPayload.js';
import { readCalculationFeatures } from './calculationFeatures.js';
import { readXlsxFormulaSpace } from './formula.js';
import { SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { resolveXlsxCells, resolveXlsxRows } from './worksheetGridXml.js';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxWorkbookResourceCatalog, workbookViewOption } from './workbookResources.js';
import { viewRange } from './worksheetSelection.js';
import { inspectXlsxExtensions } from './extensions.js';
import { parseXlsxAdvancedDataCatalog } from './advancedData.js';
import { parseXlsxWorkbookRevisionHistory } from './revisionHistory.js';
import { parseXlsxSmartTagProperties, parseXlsxSmartTagTypes, } from './smartTag.js';
import { inspectXlsxPartTree, readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
export function parseXlsxWorkbookModel(entries: OoxmlArchiveEntries, { readXmlPart = (path: string) => inspectXlsxPartTree(entries, path) }: { readXmlPart?: (path: string) => OoxmlXmlDocument } = {}) {
    const inspection = inspectXlsxPackage(entries, undefined, readXmlPart);
    const document = processMarkupCompatibility(readXmlPart(inspection.parts.workbook), SUPPORTED_XLSX_NAMESPACES);
    const root = workbookRoot(document.children, inspection.profile.spreadsheetml, inspection.parts.workbook);
    const fileVersionElement = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'fileVersion');
    const workbookProperties = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'workbookPr');
    const date1904 = workbookProperties
        ? parseBooleanAttribute(workbookProperties, 'date1904', false)
        : false;
    const codeName = getOoxmlAttribute(workbookProperties, undefined, 'codeName');
    const defaultThemeVersion = optionalUnsignedInteger(workbookProperties, 'defaultThemeVersion');
    const bookViews = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'bookViews');
    const views = childOoxmlElements(bookViews ?? root, inspection.profile.spreadsheetml, 'workbookView')
        .map((view, index) => parseWorkbookView(view, index));
    const sheetsElement = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'sheets');
    if (!sheetsElement)
        throw new Error(`XLSX workbook sheets are missing: ${inspection.parts.workbook}`);
    const sheets = parseWorkbookSheets(childOoxmlElements(sheetsElement, inspection.profile.spreadsheetml, 'sheet'), inspection);
    if (!sheets.some(sheet => sheet.state === 'visible'))
        throw new Error('XLSX workbook must retain at least one visible sheet');
    for (const view of views) {
        if (!sheets[view.firstSheet] || !sheets[view.activeSheet])
            throw new Error(`XLSX workbook view ${view.id} has an out-of-range sheet index`);
    }
    const definedNames = parseWorkbookDefinedNames(root, inspection.profile.spreadsheetml, sheets);
    const properties = childOoxmlElements(root, inspection.profile.spreadsheetml, 'calcPr');
    if (properties.length > 1) throw new Error('Duplicate XLSX calcPr element');
    const calculation = parseCalculationProperties(properties[0]);
    const calculationFeatures = readCalculationFeatures(root);
    const calculationChain = parseCalculationChain(readXmlPart, inspection, sheets);
    const security = parseWorkbookSecurity(root, inspection.profile.spreadsheetml);
    const resources = parseXlsxWorkbookResourceCatalog(entries, inspection, root, sheets);
    const smartTagProperties = parseXlsxSmartTagProperties(firstOoxmlElement(root, inspection.profile.spreadsheetml, 'smartTagPr'));
    const smartTagTypes = parseXlsxSmartTagTypes(firstOoxmlElement(root, inspection.profile.spreadsheetml, 'smartTagTypes'), inspection.profile.spreadsheetml);
    const advancedData = parseXlsxAdvancedDataCatalog(entries, inspection);
    const extensions = inspectXlsxExtensions(entries, inspection, sheets, advancedData, root);
    const revisionHistory = parseXlsxWorkbookRevisionHistory(entries, inspection);
    return Object.freeze({
        partPath: inspection.parts.workbook,
        conformance: inspection.profile.conformance,
        ...(inspection.displayImages ? {displayImages:inspection.displayImages} : {}),
        identity: inspection.identity,
        ...(inspection.documentProperties && { documentProperties: inspection.documentProperties }),
        ...workbookState(root, inspection.profile.spreadsheetml),
        ...(fileVersionElement ? { fileVersion: parseFileVersion(fileVersionElement) } : {}),
        properties: Object.freeze({
            dateSystem: date1904 ? '1904' : '1900',
            showObjects: workbookViewOption(workbookProperties, 'showObjects'),
            updateLinks: workbookViewOption(workbookProperties, 'updateLinks'),
            ...Object.fromEntries(['showBorderUnselectedTables', 'showInkAnnotation', 'saveExternalLinkValues', 'autoCompressPictures']
                .map(key => [key, parseBooleanAttribute(workbookProperties, key, true)])),
            ...Object.fromEntries(['filterPrivacy', 'promptedSolutions', 'backupFile', 'hidePivotFieldList',
                'showPivotChartFilter', 'allowRefreshQuery', 'publishItems', 'checkCompatibility', 'refreshAllConnections']
                .map(key => [key, parseBooleanAttribute(workbookProperties, key, false)])),
            ...(codeName ? { codeName } : {}),
            ...(defaultThemeVersion !== undefined ? { defaultThemeVersion } : {}),
        }),
        views: Object.freeze(views),
        sheets: Object.freeze(sheets),
        definedNames: Object.freeze(definedNames),
        calculation,
        ...(calculationFeatures && { calculationFeatures }),
        ...(calculationChain ? { calculationChain } : {}),
        security,
        externalReferences: resources.externalReferences,
        connections: resources.connections,
        ...(resources.volatileDependencies ? {volatileDependencies: resources.volatileDependencies} : {}),
        localCubes: resources.localCubes,
        pivotCaches: resources.pivotCaches,
        webPublishObjects: resources.webPublishObjects,
        ...(resources.webPublishing ? { webPublishing: resources.webPublishing } : {}),
        customWorkbookViews: resources.customWorkbookViews,
        ...(smartTagProperties ? { smartTagProperties } : {}),
        smartTagTypes,
        extensions,
        advancedData,
        ...(revisionHistory ? { revisionHistory } : {}),
    });
}
function parseWorkbookSecurity(root: OoxmlXmlElement, namespaceUri: string) {
    const fileSharing = firstOoxmlElement(root, namespaceUri, 'fileSharing');
    const workbookProperties = firstOoxmlElement(root, namespaceUri, 'workbookPr');
    const protection = firstOoxmlElement(root, namespaceUri, 'workbookProtection');
    const userName = getOoxmlAttribute(fileSharing, undefined, 'userName');
    if (userName !== undefined && ([...userName].length < 1 || [...userName].length > 54)) {
        throw new Error(`XLSX file sharing user name must contain 1 to 54 characters: ${userName.length}`);
    }
    const sharingVerifier = parsePasswordVerifier(fileSharing, '', 'reservationPassword');
    if (sharingVerifier && !userName)
        throw new Error('XLSX file sharing password verifier requires a user name');
    const workbookVerifier = parsePasswordVerifier(protection, 'workbook', 'workbookPassword');
    const revisionsVerifier = parsePasswordVerifier(protection, 'revisions', 'revisionsPassword');
    return Object.freeze({
        protectionIsNotEncryption: true,
        sharing: Object.freeze({
            readOnlyRecommended: fileSharing ? parseBooleanAttribute(fileSharing, 'readOnlyRecommended', false) : false,
            ...(userName ? { userName } : {}),
            ...(sharingVerifier ? { verifier: sharingVerifier } : {}),
        }),
        protection: Object.freeze({
            lockStructure: protection ? parseBooleanAttribute(protection, 'lockStructure', false) : false,
            lockWindows: protection ? parseBooleanAttribute(protection, 'lockWindows', false) : false,
            lockRevision: protection ? parseBooleanAttribute(protection, 'lockRevision', false) : false,
            ...(workbookVerifier ? { workbookVerifier } : {}),
            ...(revisionsVerifier ? { revisionsVerifier } : {}),
        }),
        removePersonalInformationOnSave: workbookProperties
            ? parseBooleanAttribute(workbookProperties, 'filterPrivacy', false)
            : false,
    });
}
function parsePasswordVerifier(element: OoxmlXmlElement | undefined, prefix: '' | 'workbook' | 'revisions', legacyAttribute: 'reservationPassword' | 'workbookPassword' | 'revisionsPassword') {
    if (!element)
        return undefined;
    const attributeName = (suffix: string) => prefix ? `${prefix}${suffix.charAt(0).toUpperCase()}${suffix.slice(1)}` : suffix;
    // P4 §15.8.2 inherits the hexBinary whitespace rules.
    const legacyHash = getOoxmlAttribute(element, undefined, legacyAttribute);
    const algorithm = getOoxmlAttribute(element, undefined, attributeName('algorithmName'));
    const hash = getOoxmlAttribute(element, undefined, attributeName('hashValue'));
    const salt = getOoxmlAttribute(element, undefined, attributeName('saltValue'));
    const spinRaw = getOoxmlAttribute(element, undefined, attributeName('spinCount'));
    const hasModern = algorithm !== undefined || hash !== undefined || salt !== undefined || spinRaw !== undefined;
    if (legacyHash !== undefined && hasModern)
        throw new Error(`XLSX ${prefix || 'sharing'} password verifier is ambiguous`);
    if (legacyHash !== undefined) {
        if (!/^[\t\n\r ]*[0-9A-F]{4}[\t\n\r ]*$/iu.test(legacyHash))
            throw new Error(`XLSX ${prefix || 'sharing'} legacy password hash is invalid`);
        const characterSet = prefix ? getOoxmlAttribute(element, '', legacyAttribute + 'CharacterSet') : undefined;
        return Object.freeze({ kind: 'legacy', hash: legacyHash.trim().toUpperCase(), ...(characterSet !== undefined ? { characterSet } : {}) });
    }
    if (!hasModern)
        return undefined;
    if (!algorithm || !hash || !salt || !spinRaw) {
        throw new Error(`XLSX ${prefix || 'sharing'} modern password verifier is incomplete`);
    }
    const spinCount = optionalUnsignedInteger(element, attributeName('spinCount'));
    if (spinCount === undefined) throw new Error('Missing XLSX password spinCount');
    const verifier = { kind: 'modern' as const, algorithm, hash:hash.replace(/[\t\n\r ]/gu,''), salt:salt.replace(/[\t\n\r ]/gu,''), spinCount };
    validateXlsxPasswordVerifier(verifier, `${prefix || 'sharing'} password verifier`);
    return Object.freeze(verifier);
}
export type WorkbookSecurityEdit = {
    readOnlyRecommended?: boolean;
    userName?: string | null;
    removePersonalInformationOnSave?: boolean;
    lockStructure?: boolean;
    lockWindows?: boolean;
    lockRevision?: boolean;
    sharingVerifier?: XlsxPasswordVerifier | null;
    workbookVerifier?: XlsxPasswordVerifier | null;
    revisionsVerifier?: XlsxPasswordVerifier | null;
};
export type CalculationPropertiesEdit = {
    kind?: string;
    calculationId?: number | null;
    mode?: 'auto' | 'autoNoTable' | 'manual';
    referenceMode?: 'A1' | 'R1C1';
    fullCalculationOnLoad?: boolean;
    iterate?: boolean;
    iterationCount?: number;
    iterationDelta?: number;
    fullPrecision?: boolean;
    calculationCompleted?: boolean;
    calculateOnSave?: boolean;
    concurrentCalculation?: boolean;
    concurrentManualCount?: number | null;
    forceFullCalculation?: boolean;
};
type FunctionGroupsEdit = {
    builtInGroupCount?: number | null;
    names?: readonly (string | null)[];
};
export type WorkbookPropertiesEdit = {
    dateSystem?: '1900' | '1904';
    codeName?: string | null;
    defaultThemeVersion?: number | null;
    fileRecoveryChanges?: Parameters<typeof applyRecoveryChanges>[2];
    functionGroups?: FunctionGroupsEdit | null;
    fileVersion?: {
        applicationName?: string | null;
        lastEdited?: string | number | null;
        lowestEdited?: string | number | null;
        build?: string | null;
        codeName?: string | null;
    } | null;
};
export type WorkbookViewEdit = {viewId: string} &
    Partial<Omit<ReturnType<typeof parseWorkbookView>, 'id'|'x'|'y'|'width'|'height'>> &
    Partial<Record<'x'|'y'|'width'|'height', number | null>>;

export function applyXlsxWorkbookSecurityEdit(entries: Map<string, Uint8Array>, edit: WorkbookSecurityEdit) {
    validateWorkbookSecurityEdit(edit);
    const inspection = inspectXlsxPackage(entries);
    if (inspection.profile.conformance !== 'transitional' &&
        [edit.sharingVerifier,edit.workbookVerifier,edit.revisionsVerifier].some(item => item?.kind === 'legacy'))
        throw new TypeError('Legacy workbook protection is not valid in a Strict XLSX package');
    const partPath = inspection.parts.workbook;
    const document = readXlsxPartTree(entries, partPath);
    const root = workbookRoot(document.children, inspection.profile.spreadsheetml, partPath);
    if (edit.readOnlyRecommended !== undefined || edit.userName !== undefined || edit.sharingVerifier !== undefined) {
        const sharing = ensureWorkbookChild(root, inspection.profile.spreadsheetml, 'fileSharing');
        setBooleanAttribute(sharing, 'readOnlyRecommended', edit.readOnlyRecommended);
        setOptionalAttribute(sharing, 'userName', edit.userName);
        if (edit.sharingVerifier !== undefined)
            setPasswordVerifier(sharing, '', 'reservationPassword', edit.sharingVerifier);
    }
    if (edit.removePersonalInformationOnSave !== undefined) {
        const properties = ensureWorkbookChild(root, inspection.profile.spreadsheetml, 'workbookPr');
        setBooleanAttribute(properties, 'filterPrivacy', edit.removePersonalInformationOnSave);
    }
    if (edit.lockStructure !== undefined
        || edit.lockWindows !== undefined
        || edit.lockRevision !== undefined
        || edit.workbookVerifier !== undefined
        || edit.revisionsVerifier !== undefined) {
        const protection = ensureWorkbookChild(root, inspection.profile.spreadsheetml, 'workbookProtection');
        setBooleanAttribute(protection, 'lockStructure', edit.lockStructure);
        setBooleanAttribute(protection, 'lockWindows', edit.lockWindows);
        setBooleanAttribute(protection, 'lockRevision', edit.lockRevision);
        if (edit.workbookVerifier !== undefined) {
            setPasswordVerifier(protection, 'workbook', 'workbookPassword', edit.workbookVerifier);
        }
        if (edit.revisionsVerifier !== undefined) {
            setPasswordVerifier(protection, 'revisions', 'revisionsPassword', edit.revisionsVerifier);
        }
    }
    if (!writeXlsxPartTree(entries, partPath, document))
        return Object.freeze([]);
    parseXlsxWorkbookModel(entries);
    return Object.freeze([partPath]);
}
function validateWorkbookSecurityEdit(edit: WorkbookSecurityEdit) {
    for (const [name, value] of Object.entries({
        readOnlyRecommended: edit.readOnlyRecommended,
        removePersonalInformationOnSave: edit.removePersonalInformationOnSave,
        lockStructure: edit.lockStructure,
        lockWindows: edit.lockWindows,
        lockRevision: edit.lockRevision,
    })) {
        if (value !== undefined && typeof value !== 'boolean')
            throw new TypeError(`XLSX security ${name} must be a boolean`);
    }
    if (edit.userName !== undefined && edit.userName !== null
        && (typeof edit.userName !== 'string' || [...edit.userName].length < 1 || [...edit.userName].length > 54)) {
        throw new TypeError('XLSX file sharing user name must contain 1 to 54 characters or be null');
    }
    if (edit.sharingVerifier)
        validateXlsxPasswordVerifier(edit.sharingVerifier, 'sharing password verifier');
    if (edit.workbookVerifier)
        validateXlsxPasswordVerifier(edit.workbookVerifier, 'workbook password verifier');
    if (edit.revisionsVerifier)
        validateXlsxPasswordVerifier(edit.revisionsVerifier, 'revisions password verifier');
    if (edit.sharingVerifier && edit.userName === null) {
        throw new TypeError('XLSX sharing password verifier requires a user name');
    }
}
export function validateXlsxPasswordVerifier(verifier: XlsxPasswordVerifier | undefined, label: string) {
    if (!verifier) throw new Error('Missing XLSX '+label+' password verifier');
    if (verifier.kind === 'legacy') {
        if (!/^[0-9A-F]{4}$/iu.test(verifier.hash))
            throw new TypeError(`XLSX ${label} legacy hash is invalid`);
        return;
    }
    if (verifier.kind !== 'modern' || !validStateText(verifier.algorithm) || !verifier.algorithm.trim())
        throw new TypeError(`XLSX ${label} algorithm is invalid`);
    if (!isCanonicalBase64(verifier.hash) || !isCanonicalBase64(verifier.salt)) {
        throw new TypeError(`XLSX ${label} hash and salt must be canonical base64`);
    }
    if (!Number.isSafeInteger(verifier.spinCount) || verifier.spinCount <= 0 || verifier.spinCount > 10_000_000) {
        throw new TypeError(`XLSX ${label} spin count is invalid`);
    }
}
function isCanonicalBase64(value: string) {
    return typeof value === 'string' && value.length > 0 && Buffer.from(value, 'base64').toString('base64') === value;
}
function setPasswordVerifier(element: OoxmlXmlElement, prefix: '' | 'workbook' | 'revisions', legacyAttribute: 'reservationPassword' | 'workbookPassword' | 'revisionsPassword', verifier: XlsxPasswordVerifier | null) {
    const attributeName = (suffix: string) => prefix ? `${prefix}${suffix.charAt(0).toUpperCase()}${suffix.slice(1)}` : suffix;
    for (const name of [legacyAttribute, attributeName('algorithmName'), attributeName('hashValue'), attributeName('saltValue'), attributeName('spinCount')]) {
        setOoxmlAttribute(element, ooxmlName('', name, ''), undefined);
    }
    if (prefix) {
        const characterSet = verifier?.kind === 'legacy' ? verifier.characterSet : undefined;
        if (characterSet !== undefined && !validStateText(characterSet))
            throw new TypeError('Invalid XLSX protection character set');
        setOoxmlAttribute(element, ooxmlName('', legacyAttribute + 'CharacterSet', ''), characterSet);
    }
    if (!verifier)
        return;
    if (verifier.kind === 'legacy') {
        setOoxmlAttribute(element, ooxmlName('', legacyAttribute, ''), verifier.hash.toUpperCase());
        return;
    }
    setOoxmlAttribute(element, ooxmlName('', attributeName('algorithmName'), ''), verifier.algorithm);
    setOoxmlAttribute(element, ooxmlName('', attributeName('hashValue'), ''), verifier.hash);
    setOoxmlAttribute(element, ooxmlName('', attributeName('saltValue'), ''), verifier.salt);
    setOoxmlAttribute(element, ooxmlName('', attributeName('spinCount'), ''), String(verifier.spinCount));
}
function parseCalculationChain(readXmlPart: (path: string) => OoxmlXmlDocument, inspection: XlsxPackageInspection, sheets: XlsxWorkbookSheetModel[]) {
    const partPath = inspection.parts.calcChain;
    if (!partPath)
        return undefined;
    const raw = readXmlPart(partPath);
    const document = processMarkupCompatibility(raw, SUPPORTED_XLSX_NAMESPACES);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== inspection.profile.spreadsheetml || root.name.localName !== 'calcChain') {
        throw new Error(`XLSX calculation chain root is invalid: ${partPath}`);
    }
    const elements = root.children.filter(node => node.kind === 'element');
    const ns = inspection.profile.spreadsheetml;
    if (elements.at(-1)?.name.localName === 'extLst' && elements.at(-1)?.name.namespaceUri === ns)
        elements.pop();
    if (!elements.length || elements.some(({name}) => name.namespaceUri !== ns || name.localName !== 'c'))
        throw new Error('XLSX calculation chain requires one or more cells followed by at most one extLst');
    const listed = new Set(elements.flatMap(element => {
        const ref=getOoxmlAttribute(element,undefined,'r');
        return ref ? [ref.toUpperCase()] : [];
    }));
    const formulas = new Map(sheets.filter(sheet => sheet.kind === 'worksheet')
        .map(sheet => [sheet.sheetId, {sheet, ...calculationFormulaCells(readXmlPart(sheet.partPath), ns, listed)}]));
    const arrays = fixedArrayChains();
    let currentSheetId: number | undefined, childChain = false;
    let previousArray: Parameters<typeof arrays.declare>[0] | undefined;
    const identities = new Set<string>();
    const cells = elements.map((element, index) => {
        const explicitSheetId = optionalSignedInteger(element, 'i');
        if (explicitSheetId !== undefined)
            currentSheetId = explicitSheetId;
        if (currentSheetId === undefined)
            throw new Error('XLSX calculation chain first cell must specify a sheet id');
        const {sheet, cells: sheetCells, cached} = formulas.get(currentSheetId) ?? {};
        if (!sheet || !sheetCells || !cached || sheet.kind !== 'worksheet') {
            throw new Error(`XLSX calculation chain sheet was not found or is not a worksheet: ${currentSheetId}`);
        }
        const reference = getOoxmlAttribute(element, undefined, 'r');
        const legacyReference = getOoxmlAttribute(element, undefined, 'ref');
        if (legacyReference !== undefined && inspection.profile.conformance !== 'transitional')
            throw new Error('XLSX Strict calculation chain does not allow ref');
        if (reference !== undefined && legacyReference !== undefined)
            throw new Error('XLSX calculation chain attributes r and ref are mutually exclusive');
        const cell = reference ?? legacyReference ?? '';
        validateCalculationCellReference(cell);
        const address = cell.toUpperCase();
        const identity = `${sheet.id}!${address}`;
        const declaredChild = calculationFlag(element, 's', undefined);
        // P1 §18.6.1 specifies inheritance even though the XSD supplies false.
        childChain = declaredChild ?? childChain;
        const declaredArray = calculationFlag(element, 'a', false);
        const newDependencyLevel = calculationFlag(element, 'l', false);
        const newThread = calculationFlag(element, 't', false);
        const member = {identity, sheetId:sheet.id, cell:address, ...optionalField('declaredChild', declaredChild), childChain, declaredArray, newDependencyLevel, newThread};
        const repeated = identities.has(identity);
        const resultOwner = arrays.consume(member, !!reference, cached.has(address) && !repeated, elements.length-index);
        let formula = resultOwner ?? sheetCells.get(address);
        if (!resultOwner && repeated) {
            if (!reference || !previousArray || !isArrayChainChild(previousArray, member))
                throw new Error(`Duplicate XLSX calculation chain cell: ${identity}`);
            arrays.retire(previousArray);
            formula = previousArray.formula;
        }
        if (!formula)
            throw new Error(`XLSX calculation chain cell does not contain a formula: ${identity}`);
        identities.add(identity);
        sheetCells.delete(address);
        previousArray = reference && declaredArray
            ? {identity, sheetId:sheet.id, cell:address, formula, ...optionalField('declaredChild', declaredChild), newThread, newDependencyLevel} : undefined;
        if (previousArray) arrays.declare(previousArray, elements.length-index-1);
        const arrayFormula = formula.type === undefined ? declaredArray : formula.type === 'array';
        return Object.freeze({
            id: `workbook:calc-chain:${index}`,
            sheetId: sheet.id,
            cell: address,
            referenceAttribute: reference === undefined ? 'ref' : 'r',
            newDependencyLevel,
            childChain,
            newThread,
            arrayFormula,
            ...(arrayFormula !== declaredArray && {declaredArray}),
        });
    });
    // A stale chain is optional. Keep its source intact and report missing
    // formulas until an explicit rebuild or an edit invalidates the chain.
    const omissions: Readonly<{ sheetId: string; count: number; first: string; }>[] = [];
    for (const {sheet, cells} of formulas.values()) {
        const first = cells.keys().next();
        if (!first.done) omissions.push(Object.freeze({sheetId:sheet.id, count:cells.size, first:first.value}));
    }
    return Object.freeze({partPath, cells:Object.freeze(cells), ...(hasChainPayload(raw) && {opaquePayload:true}), ...(omissions.length && {omissions:Object.freeze(omissions)})});
}
function calculationFormulaCells(document: OoxmlXmlDocument, namespace: string, listed: Set<string> | undefined) {
    const source = processMarkupCompatibility(document, SUPPORTED_XLSX_NAMESPACES);
    const root = source.children.find(node => node.kind === 'element');
    const data = root && firstOoxmlElement(root, namespace, 'sheetData');
    const formulas = new Map<string, NonNullable<Parameters<typeof isArrayChainChild>[0]>['formula']>(), cached = new Set<string>();
    if (data) for (const row of resolveXlsxRows(data, namespace)) {
        for (const {element,address} of resolveXlsxCells(row.element, row.index, namespace)) {
            const formula = firstOoxmlElement(element, namespace, 'f');
            if (formula) {
                const type = getOoxmlAttribute(formula, undefined, 't');
                formulas.set(address, type === 'array' ? {type, ...optionalField('ref', getOoxmlAttribute(formula, undefined, 'ref')),
                    fixed:getOoxmlAttribute(element, undefined, 'cm') === undefined &&
                        formula.children.some(node => node.kind === 'text' && node.value.trim()),
                    cached:!!firstOoxmlElement(element, namespace, 'v')} : optionalField('type', type));
            } else if (listed?.has(address) && getOoxmlAttribute(element, undefined, 'cm') === undefined &&
                firstOoxmlElement(element, namespace, 'v')) cached.add(address);
        }
    }
    return {cells:formulas, cached};
}
function calculationFlag(element: OoxmlXmlElement, name: string, fallback: boolean): boolean;
function calculationFlag(element: OoxmlXmlElement, name: string, fallback: undefined): boolean | undefined;
function calculationFlag(element: OoxmlXmlElement, name: string, fallback: boolean | undefined) {
    const raw = getOoxmlAttribute(element, undefined, name)?.trim();
    if (raw === undefined) return fallback;
    if (raw === '1' || raw === 'true') return true;
    if (raw === '0' || raw === 'false') return false;
    throw new Error(`XLSX calculation ${name} boolean is invalid: ${raw}`);
}
function validateCalculationCellReference(value: string) {
    const match = /^([A-Z]+)([1-9]\d*)$/iu.exec(value);
    if (!match)
        throw new Error(`XLSX calculation chain cell reference is invalid: ${value || '<empty>'}`);
    let column = 0;
    for (const character of itemAt(match,1).toUpperCase())
        column = column * 26 + character.charCodeAt(0) - 64;
    const row = Number(match[2]);
    if (column < 1 || column > 16_384 || row < 1 || row > 1_048_576) {
        throw new Error(`XLSX calculation chain cell reference is outside the worksheet range: ${value}`);
    }
}
function parseCalculationProperties(element: OoxmlXmlElement | undefined) {
    const mode = getOoxmlAttribute(element, undefined, 'calcMode') ?? 'auto';
    if (mode !== 'auto' && mode !== 'autoNoTable' && mode !== 'manual') {
        throw new Error(`XLSX calculation mode is invalid: ${mode}`);
    }
    const referenceMode = getOoxmlAttribute(element, undefined, 'refMode') ?? 'A1';
    if (referenceMode !== 'A1' && referenceMode !== 'R1C1') {
        throw new Error(`XLSX calculation reference mode is invalid: ${referenceMode}`);
    }
    const calculationId = optionalUnsignedInteger(element, 'calcId');
    const concurrentManualCount = optionalUnsignedInteger(element, 'concurrentManualCount');
    return Object.freeze({
        ...(calculationId !== undefined ? { calculationId } : {}),
        mode,
        referenceMode,
        fullCalculationOnLoad: element ? calculationFlag(element, 'fullCalcOnLoad', false) : false,
        iterate: element ? calculationFlag(element, 'iterate', false) : false,
        iterationCount: optionalUnsignedInteger(element, 'iterateCount') ?? 100,
        iterationDelta: optionalFiniteNumber(element, 'iterateDelta') ?? 0.001,
        fullPrecision: element ? calculationFlag(element, 'fullPrecision', true) : true,
        calculationCompleted: element ? calculationFlag(element, 'calcCompleted', true) : true,
        calculateOnSave: element ? calculationFlag(element, 'calcOnSave', true) : true,
        concurrentCalculation: element ? calculationFlag(element, 'concurrentCalc', true) : true,
        ...(concurrentManualCount !== undefined ? { concurrentManualCount } : {}),
        forceFullCalculation: element ? calculationFlag(element, 'forceFullCalc', false) : false,
    });
}
export function applyXlsxCalculationPropertiesEdit(entries: Map<string, Uint8Array>, edit: CalculationPropertiesEdit) {
    validateCalculationPropertiesEdit(edit);
    const inspection = inspectXlsxPackage(entries);
    const partPath = inspection.parts.workbook;
    const document = readXlsxPartTree(entries, partPath);
    const root = workbookRoot(document.children, inspection.profile.spreadsheetml, partPath);
    const element = ensureWorkbookChild(root, inspection.profile.spreadsheetml, 'calcPr');
    setOptionalAttribute(element, 'calcId', edit.calculationId);
    setOptionalAttribute(element, 'calcMode', edit.mode);
    setOptionalAttribute(element, 'refMode', edit.referenceMode);
    setBooleanAttribute(element, 'fullCalcOnLoad', edit.fullCalculationOnLoad);
    setBooleanAttribute(element, 'iterate', edit.iterate);
    setOptionalAttribute(element, 'iterateCount', edit.iterationCount);
    setOptionalAttribute(element, 'iterateDelta', edit.iterationDelta);
    setBooleanAttribute(element, 'fullPrecision', edit.fullPrecision);
    setBooleanAttribute(element, 'calcCompleted', edit.calculationCompleted);
    setBooleanAttribute(element, 'calcOnSave', edit.calculateOnSave);
    setBooleanAttribute(element, 'concurrentCalc', edit.concurrentCalculation);
    setOptionalAttribute(element, 'concurrentManualCount', edit.concurrentManualCount);
    setBooleanAttribute(element, 'forceFullCalc', edit.forceFullCalculation);
    if (!writeXlsxPartTree(entries, partPath, document))
        return Object.freeze([]);
    return Object.freeze([partPath]);
}
export function validateCalculationPropertiesEdit(edit: CalculationPropertiesEdit) {
    if (edit.iterationCount === null) throw new TypeError('XLSX calculation iteration count cannot be null');
    validateOptionalUnsignedInteger('calculation id', edit.calculationId, 0xFFFF_FFFF);
    if (edit.mode !== undefined && edit.mode !== 'auto' && edit.mode !== 'autoNoTable' && edit.mode !== 'manual') {
        throw new TypeError(`XLSX calculation mode is invalid: ${edit.mode}`);
    }
    if (edit.referenceMode !== undefined && edit.referenceMode !== 'A1' && edit.referenceMode !== 'R1C1') {
        throw new TypeError(`XLSX calculation reference mode is invalid: ${edit.referenceMode}`);
    }
    for (const [name, value] of Object.entries({
        fullCalculationOnLoad: edit.fullCalculationOnLoad,
        iterate: edit.iterate,
        fullPrecision: edit.fullPrecision,
        calculationCompleted: edit.calculationCompleted,
        calculateOnSave: edit.calculateOnSave,
        concurrentCalculation: edit.concurrentCalculation,
        forceFullCalculation: edit.forceFullCalculation,
    })) {
        if (value !== undefined && typeof value !== 'boolean')
            throw new TypeError(`XLSX calculation ${name} must be a boolean`);
    }
    validateOptionalUnsignedInteger('calculation iteration count', edit.iterationCount, 0xFFFF_FFFF);
    validateOptionalUnsignedInteger('calculation concurrent manual count', edit.concurrentManualCount, 0xFFFF_FFFF);
    if (edit.iterationDelta !== undefined && (!Number.isFinite(edit.iterationDelta) || edit.iterationDelta < 0)) {
        throw new TypeError('XLSX calculation iteration delta must be a finite non-negative number');
    }
}
function parseWorkbookDefinedNames(root: OoxmlXmlElement, namespaceUri: string, sheets: XlsxWorkbookSheetModel[]) {
    const container = firstOoxmlElement(root, namespaceUri, 'definedNames');
    if (!container)
        return Object.freeze([]);
    const identities = new Set<string>();
    const definitions = childOoxmlElements(container, namespaceUri);
    if (definitions.some(node => node.name.localName !== 'definedName'))
        throw new Error('Invalid XLSX definedNames child');
    return definitions.map((element) => {
        if (childOoxmlElements(element, namespaceUri).length)
            throw new Error('Invalid XLSX definedName child');
        const name = getOoxmlAttribute(element, undefined, 'name') ?? '';
        validateXlsxDefinedName(name);
        const localSheetId = optionalUnsignedInteger(element, 'localSheetId');
        const sheet = localSheetId === undefined ? undefined : sheets[localSheetId];
        if (localSheetId !== undefined && !sheet) {
            throw new Error(`XLSX defined name localSheetId is outside the workbook sheet range: ${localSheetId}`);
        }
        const scope = sheet
            ? Object.freeze({ kind: 'sheet', sheetId: sheet.id })
            : Object.freeze({ kind: 'workbook' });
        const identityScope = sheet?.id ?? 'global';
        const identity = `${identityScope.toLocaleLowerCase('und')}\u0000${name.toLocaleLowerCase('und')}`;
        if (identities.has(identity))
            throw new Error(`Duplicate XLSX defined name in one scope: ${name}`);
        identities.add(identity);
        // Preserve authored metadata on the name, including an explicit false.
        // These flags alone never activate a procedure or publish a value.
        const metadata: Record<string, boolean | string | number> = {};
        for (const key of ['customMenu', 'description', 'help', 'statusBar', 'shortcutKey']) {
            const value = getOoxmlAttribute(element, '', key);
            if (value !== undefined) metadata[key] = value;
        }
        for (const key of ['function', 'vbProcedure', 'xlm', 'publishToServer', 'workbookParameter']) {
            const value = parseBooleanAttribute(element, key, undefined);
            if (value !== undefined) metadata[key] = value;
        }
        const groupId = optionalUnsignedInteger(element, 'functionGroupId');
        if (groupId !== undefined) metadata.functionGroupId = groupId;
        const xmlSpace = readXlsxFormulaSpace(element);
        const comment = getOoxmlAttribute(element, undefined, 'comment');
        return Object.freeze({
            id: `workbook:defined-name:${encodeURIComponent(identityScope)}:${encodeURIComponent(name)}`,
            name,
            scope,
            formula: elementText(element),
            ...metadata,
            ...(xmlSpace !== undefined && { xmlSpace }),
            ...(comment !== undefined && { comment }),

            hidden: parseBooleanAttribute(element, 'hidden', false),
            type: name === '_xlnm.Print_Area'
                ? 'printArea'
                : name === '_xlnm.Print_Titles'
                    ? 'printTitles'
                    : 'name',
        });
    });
}
function elementText(element: OoxmlXmlElement) {
    return element.children
        .filter((node) => node.kind === 'text' || node.kind === 'cdata')
        .map(({ value }) => value)
        .join('');
}
export function validateXlsxDefinedName(name: string) {
    if (!name || [...name].length > 255 || !/^[\p{L}_\\][\p{L}\p{N}_.\\]*$/u.test(name)) {
        throw new TypeError(`XLSX defined name is invalid: ${name || '<empty>'}`);
    }
    if (/^[RC]$/iu.test(name) || /^\$?[A-Z]{1,3}\$?[1-9]\d*$/iu.test(name) || /^R\d+C\d+$/iu.test(name)) {
        throw new TypeError(`XLSX defined name cannot be a cell reference: ${name}`);
    }
}
function parseWorkbookSheets(elements: OoxmlXmlElement[], inspection: XlsxPackageInspection) {
    if (elements.length === 0)
        throw new Error(`XLSX workbook contains no sheets: ${inspection.parts.workbook}`);
    const ids = new Set<number>();
    const names = new Set<string>();
    const relationships = new Set<string>();
    const targets = new Set<string>();
    return elements.map((element, position) => {
        const name = getOoxmlAttribute(element, undefined, 'name') ?? '';
        validateXlsxSheetName(name);
        const sheetId = optionalUnsignedInteger(element, 'sheetId');
        if (sheetId === undefined) throw new Error(`XLSX sheetId is missing for ${name}`);
        const relationshipId = getOoxmlAttribute(element, inspection.profile.relationshipAttributes, 'id') ?? '';
        if (!relationshipId)
            throw new Error(`XLSX sheet relationship is missing: ${name}`);
        const state = getOoxmlAttribute(element, undefined, 'state') ?? 'visible';
        if (state !== 'visible' && state !== 'hidden' && state !== 'veryHidden') {
            throw new Error(`XLSX sheet state is invalid for ${name}: ${state}`);
        }
        const normalizedName = name.toLocaleLowerCase('und');
        if (ids.has(sheetId))
            throw new Error(`Duplicate XLSX sheet id: ${sheetId}`);
        if (names.has(normalizedName))
            throw new Error(`Duplicate XLSX sheet name: ${name}`);
        if (relationships.has(relationshipId))
            throw new Error(`Duplicate XLSX sheet relationship: ${relationshipId}`);
        ids.add(sheetId);
        names.add(normalizedName);
        relationships.add(relationshipId);
        const part = inspection.parts.sheets.find((candidate) => candidate.relationshipId === relationshipId);
        if (!part)
            throw new Error(`XLSX sheet relationship is unresolved: ${name} (${relationshipId})`);
        if (targets.has(part.partPath))
            throw new Error(`Duplicate XLSX sheet target: ${name} (${part.partPath})`);
        targets.add(part.partPath);
        return Object.freeze({
            id: `workbook:sheet:${sheetId}`,
            sheetId,
            relationshipId,
            name,
            position,
            state,
            kind: part.kind,
            ...(part.macroLocale ? { macroLocale: part.macroLocale } : {}),
            capabilities: sheetCapabilities(part.kind),
            partPath: part.partPath,
        });
    });
}
function sheetCapabilities(kind: XlsxSheetKind) {
    if (kind === 'worksheet') {
        return Object.freeze({ content: 'grid-read-write', structuralEditing: true, execution: 'not-applicable' });
    }
    if (kind === 'chartSheet') {
        return Object.freeze({
            content: 'chart-read-only',
            structuralEditing: true,
            execution: 'not-applicable',
        });
    }
    if (kind === 'dialogSheet') {
        return Object.freeze({
            content: 'preserve-only',
            structuralEditing: true,
            execution: 'not-applicable',
            limitation: 'dialog-sheet-content-unsupported',
        });
    }
    return Object.freeze({
        content: 'preserve-only',
        structuralEditing: true,
        execution: 'blocked',
        limitation: 'macro-sheet-content-unsafe',
    });
}
export function validateXlsxSheetName(name: string) {
    if (worksheetNameIssue(name)) {
        throw new Error(`XLSX sheet name is invalid: ${name || '<empty>'}`);
    }
}
export function applyXlsxWorkbookPropertiesEdit(entries: Map<string, Uint8Array>, edit: WorkbookPropertiesEdit) {
    validateWorkbookPropertiesEdit(edit);
    const inspection = inspectXlsxPackage(entries);
    const partPath = inspection.parts.workbook;
    const document = readXlsxPartTree(entries, partPath);
    const root = workbookRoot(document.children, inspection.profile.spreadsheetml, partPath);
    const namespace = inspection.profile.spreadsheetml;
    if (edit.fileRecoveryChanges !== undefined) applyRecoveryChanges(root, namespace, edit.fileRecoveryChanges);
    if (edit.functionGroups !== undefined) applyFunctionGroups(root, namespace, edit.functionGroups);
    if (edit.fileVersion === null) {
        const existing = firstOoxmlElement(root, namespace, 'fileVersion');
        if (existing) root.children.splice(root.children.indexOf(existing), 1);
    } else if (edit.fileVersion) {
        const fileVersion = ensureWorkbookChild(root, inspection.profile.spreadsheetml, 'fileVersion');
        setOptionalAttribute(fileVersion, 'appName', edit.fileVersion.applicationName);
        setOptionalAttribute(fileVersion, 'lastEdited', edit.fileVersion.lastEdited);
        setOptionalAttribute(fileVersion, 'lowestEdited', edit.fileVersion.lowestEdited);
        setOptionalAttribute(fileVersion, 'rupBuild', edit.fileVersion.build);
        setOptionalAttribute(fileVersion, 'codeName', edit.fileVersion.codeName);
    }
    if (edit.dateSystem !== undefined || edit.codeName !== undefined || edit.defaultThemeVersion !== undefined) {
        const properties = ensureWorkbookChild(root, inspection.profile.spreadsheetml, 'workbookPr');
        if (edit.dateSystem !== undefined)
            setOptionalAttribute(properties, 'date1904', edit.dateSystem === '1904' ? '1' : '0');
        setOptionalAttribute(properties, 'codeName', edit.codeName);
        setOptionalAttribute(properties, 'defaultThemeVersion', edit.defaultThemeVersion);
    }
    if (!writeXlsxPartTree(entries, partPath, document))
        return Object.freeze([]);
    return Object.freeze([partPath]);
}
export function applyXlsxWorkbookViewEdit(entries: Map<string, Uint8Array>, edit: WorkbookViewEdit) {
    validateWorkbookViewEdit(edit);
    const inspection = inspectXlsxPackage(entries);
    const partPath = inspection.parts.workbook;
    const document = readXlsxPartTree(entries, partPath);
    const root = workbookRoot(document.children, inspection.profile.spreadsheetml, partPath);
    let bookViews = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'bookViews');
    if (!bookViews) {
        bookViews = ensureWorkbookChild(root, inspection.profile.spreadsheetml, 'bookViews');
    }
    const viewIndex = workbookViewIndex(edit.viewId);
    if (edit.firstSheet !== undefined || edit.activeSheet !== undefined) {
        const container = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'sheets');
        const sheets = childOoxmlElements(container ?? root, inspection.profile.spreadsheetml, 'sheet');
        if (edit.firstSheet !== undefined && !sheets[edit.firstSheet])
            throw new RangeError('XLSX workbook view first sheet is outside the sheet range');
        if (edit.activeSheet !== undefined && (!sheets[edit.activeSheet] ||
            (getOoxmlAttribute(sheets[edit.activeSheet], undefined, 'state') ?? 'visible') !== 'visible'))
            throw new RangeError('XLSX workbook view active sheet must be visible');
    }
    const views = childOoxmlElements(bookViews, inspection.profile.spreadsheetml, 'workbookView');
    if (viewIndex > views.length)
        throw new Error(`XLSX workbook view was not found: ${edit.viewId}`);
    const view = views[viewIndex] ?? ooxmlElement(ooxmlName(bookViews.name.prefix, 'workbookView', inspection.profile.spreadsheetml));
    if (!views[viewIndex])
        bookViews.children.push(view);
    setOptionalAttribute(view, 'visibility', edit.visibility);
    setBooleanAttribute(view, 'minimized', edit.minimized);
    setBooleanAttribute(view, 'showHorizontalScroll', edit.showHorizontalScroll);
    setBooleanAttribute(view, 'showVerticalScroll', edit.showVerticalScroll);
    setBooleanAttribute(view, 'showSheetTabs', edit.showSheetTabs);
    setOptionalAttribute(view, 'xWindow', edit.x);
    setOptionalAttribute(view, 'yWindow', edit.y);
    setOptionalAttribute(view, 'windowWidth', edit.width);
    setOptionalAttribute(view, 'windowHeight', edit.height);
    setOptionalAttribute(view, 'tabRatio', edit.tabRatio);
    setOptionalAttribute(view, 'firstSheet', edit.firstSheet);
    setOptionalAttribute(view, 'activeTab', edit.activeSheet);
    setBooleanAttribute(view, 'autoFilterDateGrouping', edit.autoFilterDateGrouping);
    if (!writeXlsxPartTree(entries, partPath, document))
        return Object.freeze([]);
    return Object.freeze([partPath]);
}
function parseWorkbookView(element: OoxmlXmlElement, index: number) {
    const visibility = getOoxmlAttribute(element, undefined, 'visibility') ?? 'visible';
    if (visibility !== 'visible' && visibility !== 'hidden' && visibility !== 'veryHidden') {
        throw new Error(`XLSX workbook view visibility is invalid: ${visibility}`);
    }
    const x = optionalSignedInteger(element, 'xWindow');
    const y = optionalSignedInteger(element, 'yWindow');
    const width = optionalUnsignedInteger(element, 'windowWidth');
    const height = optionalUnsignedInteger(element, 'windowHeight');
    return Object.freeze({
        id: `workbook:view:${index}`,
        visibility,
        minimized: parseBooleanAttribute(element, 'minimized', false),
        showHorizontalScroll: parseBooleanAttribute(element, 'showHorizontalScroll', true),
        showVerticalScroll: parseBooleanAttribute(element, 'showVerticalScroll', true),
        showSheetTabs: parseBooleanAttribute(element, 'showSheetTabs', true),
        ...(x !== undefined ? { x } : {}),
        ...(y !== undefined ? { y } : {}),
        ...(width !== undefined ? { width } : {}),
        ...(height !== undefined ? { height } : {}),
        tabRatio: optionalUnsignedInteger(element, 'tabRatio') ?? 600,
        firstSheet: optionalUnsignedInteger(element, 'firstSheet') ?? 0,
        activeSheet: optionalUnsignedInteger(element, 'activeTab') ?? 0,
        autoFilterDateGrouping: parseBooleanAttribute(element, 'autoFilterDateGrouping', true),
    });
}
function validateWorkbookViewEdit(edit: WorkbookViewEdit) {
    workbookViewIndex(edit.viewId);
    if (edit.visibility !== undefined
        && edit.visibility !== 'visible'
        && edit.visibility !== 'hidden'
        && edit.visibility !== 'veryHidden') {
        throw new TypeError(`XLSX workbook view visibility is invalid: ${edit.visibility}`);
    }
    for (const [name, value] of Object.entries({
        minimized: edit.minimized,
        showHorizontalScroll: edit.showHorizontalScroll,
        showVerticalScroll: edit.showVerticalScroll,
        showSheetTabs: edit.showSheetTabs,
        autoFilterDateGrouping: edit.autoFilterDateGrouping,
    })) {
        if (value !== undefined && typeof value !== 'boolean')
            throw new TypeError(`XLSX workbook view ${name} must be a boolean`);
    }
    validateOptionalSignedInteger('workbook view x', edit.x);
    validateOptionalSignedInteger('workbook view y', edit.y);
    validateOptionalUnsignedInteger('workbook view width', edit.width, 0xFFFF_FFFF);
    validateOptionalUnsignedInteger('workbook view height', edit.height, 0xFFFF_FFFF);
    validateOptionalUnsignedInteger('workbook view tab ratio', edit.tabRatio, 1_000);
    validateOptionalUnsignedInteger('workbook view first sheet', edit.firstSheet, 0xFFFF_FFFF);
    validateOptionalUnsignedInteger('workbook view active sheet', edit.activeSheet, 0xFFFF_FFFF);
}
function workbookViewIndex(viewId: string) {
    const match = /^workbook:view:(0|[1-9]\d*)$/u.exec(viewId);
    if (!match)
        throw new TypeError(`Invalid XLSX workbook view id: ${viewId}`);
    const index = Number(match[1]);
    if (!Number.isSafeInteger(index))
        throw new TypeError(`Invalid XLSX workbook view id: ${viewId}`);
    return index;
}
const workbookStateSingletons = ['fileVersion','fileSharing','workbookPr','workbookProtection','bookViews',
    'sheets','oleSize','customWorkbookViews',
    'functionGroups','smartTagPr','smartTagTypes','webPublishing','webPublishObjects'];
const recoveryFields = ['autoRecover','crashSave','dataExtractLoad','repairLoad'] as const;
const fileVersionGuid = /^\{[A-F\d]{8}-(?:[A-F\d]{4}-){3}[A-F\d]{12}\}$/iu;
function workbookState(root: OoxmlXmlElement, namespace: string) {
    for (const name of workbookStateSingletons) {
        if (childOoxmlElements(root, namespace, name).length > 1)
            throw new Error('Duplicate XLSX workbook element: ' + name);
    }
    const fileRecoveryProperties = childOoxmlElements(root, namespace, 'fileRecoveryPr').map(element => {
        // The prose in §18.2.11 says false, but both Strict and Transitional
        // CT_FileRecoveryPr schemas default autoRecover to true. Preserve the
        // difference between an authored flag and a schema default.
        const explicit: string[] = [];
        const flags: Record<string, boolean> = {};
        for (const key of recoveryFields) {
            const raw = getOoxmlAttribute(element, '', key)?.trim();
            if (raw !== undefined) {
                explicit.push(key);
                if (!['true','1','false','0'].includes(raw)) throw new Error('Invalid XLSX fileRecoveryPr ' + key);
            }
            flags[key] = raw === undefined ? key === 'autoRecover' : raw === 'true' || raw === '1';
        }
        return Object.freeze({ ...flags, explicit:Object.freeze(explicit) });
    });
    const groups = firstOoxmlElement(root, namespace, 'functionGroups');
    const oleSize = firstOoxmlElement(root, namespace, 'oleSize');
    const functionGroups = groups && Object.freeze({
        builtInGroupCount:optionalUnsignedInteger(groups, 'builtInGroupCount') ?? 16,
        names:Object.freeze(childOoxmlElements(groups, namespace, 'functionGroup')
            .map(element => getOoxmlAttribute(element, '', 'name') ?? null)),
    });
    return {
        fileRecoveryProperties:Object.freeze(fileRecoveryProperties),
        ...(oleSize ? { oleSize: viewRange(getOoxmlAttribute(oleSize, '', 'ref') ?? '').reference } : {}),
        ...(functionGroups ? { functionGroups } : {}),
    };
}

function applyRecoveryChanges(root: OoxmlXmlElement, namespace: string, changes: readonly ({index: number} & Partial<Record<typeof recoveryFields[number], boolean | null>>)[] | null) {
    const records = childOoxmlElements(root, namespace, 'fileRecoveryPr');
    if (changes === null) {
        for (const record of records) root.children.splice(root.children.indexOf(record), 1);
        return;
    }
    if (!isList(changes) || !changes.length) throw new TypeError('Expected XLSX file recovery changes');
    const indexes = new Set<number>();
    for (const change of changes) {
        const index = change?.index;
        if (!Number.isSafeInteger(index) || index < 0 || index > records.length || indexes.has(index))
            throw new RangeError('Invalid XLSX file recovery index');
        indexes.add(index);
        let element = records[index];
        if (!element) {
            element = ensureWorkbookChild(root, namespace, 'fileRecoveryPr', true);
            records.push(element);
        }
        for (const [name, value] of Object.entries(change)) {
            if (name === 'index') continue;
            if (!recoveryFields.some(field=>field===name) || (value !== null && typeof value !== 'boolean'))
                throw new TypeError('Invalid XLSX fileRecoveryPr field: ' + name);
            setOptionalAttribute(element, name, value === null ? null : value ? '1' : '0');
        }
    }
}

function validStateText(value: string) {
    return typeof value === 'string' && !/[\x00-\x08\x0b\x0c\x0e-\x1f]/u.test(value);
}

function applyFunctionGroups(root: OoxmlXmlElement, namespace: string, edit: FunctionGroupsEdit | null) {
    if (edit === null) {
        const existing = firstOoxmlElement(root, namespace, 'functionGroups');
        if (existing) root.children.splice(root.children.indexOf(existing), 1);
        return;
    }
    if (!edit || typeof edit !== 'object' || isList(edit)) throw new TypeError('Invalid XLSX functionGroups');
    validateOptionalUnsignedInteger('builtInGroupCount', edit.builtInGroupCount, 0xFFFF_FFFF);
    const groups = ensureWorkbookChild(root, namespace, 'functionGroups');
    setOptionalAttribute(groups, 'builtInGroupCount', edit.builtInGroupCount);
    if (edit.names === undefined) return;
    if (!isList(edit.names) || edit.names.some(name => name !== null && !validStateText(name)))
        throw new TypeError('Invalid XLSX functionGroup name');
    const existing = childOoxmlElements(groups, namespace, 'functionGroup');
    edit.names.forEach((name, index) => {
        const element = existing[index] ?? ooxmlElement(ooxmlName(groups.name.prefix, 'functionGroup', namespace));
        if (!existing[index]) groups.children.push(element);
        setOptionalAttribute(element, 'name', name);
    });
    for (const element of existing.slice(edit.names.length)) groups.children.splice(groups.children.indexOf(element), 1);
}

function parseFileVersion(element: OoxmlXmlElement) {
    const values: Record<string, string> = {};
    for (const [field, attribute] of Object.entries({
        applicationName:'appName', lastEdited:'lastEdited', lowestEdited:'lowestEdited', build:'rupBuild', codeName:'codeName',
    })) {
        const value = getOoxmlAttribute(element, '', attribute);
        if (value === undefined) continue;
        if (field === 'codeName' && !fileVersionGuid.test(value)) throw new Error('Invalid XLSX fileVersion codeName GUID');
        // P1 §18.2.13 permits application-defined version strings, including
        // leading zeros, non-numeric labels and incremental release names.
        values[field] = value;
    }
    return Object.freeze(values);
}
function validateWorkbookPropertiesEdit(edit: WorkbookPropertiesEdit) {
    if (edit.dateSystem !== undefined && edit.dateSystem !== '1900' && edit.dateSystem !== '1904') {
        throw new TypeError(`XLSX date system is invalid: ${edit.dateSystem}`);
    }
    validateOptionalString('workbook code name', edit.codeName);
    validateOptionalUnsignedInteger('default theme version', edit.defaultThemeVersion, 0xFFFF_FFFF);
    if (edit.fileVersion == null) return;
    if (typeof edit.fileVersion !== 'object' || isList(edit.fileVersion))
        throw new TypeError('Invalid XLSX fileVersion');
    for (const [field, value] of Object.entries(edit.fileVersion)) {
        if (!['applicationName','build','codeName','lastEdited','lowestEdited'].includes(field))
            throw new TypeError('Unknown XLSX fileVersion field: ' + field);
        if (value == null) continue;
        if ((field === 'lastEdited' || field === 'lowestEdited') && typeof value === 'number')
            validateOptionalUnsignedInteger('fileVersion ' + field, value, 0xFFFF_FFFF);
        else if (typeof value !== 'string' || !validStateText(value) || (field === 'codeName' && !fileVersionGuid.test(value)))
            throw new TypeError('Invalid XLSX fileVersion ' + field);
    }
}
function validateOptionalString(label: string, value: string | null | undefined) {
    if (value !== undefined && value !== null && (typeof value !== 'string' || value.length === 0)) {
        throw new TypeError(`XLSX ${label} must be a non-empty string or null`);
    }
}
function validateOptionalUnsignedInteger(label: string, value: number | null | undefined, max: number) {
    if (value !== undefined && value !== null && (!Number.isSafeInteger(value) || value < 0 || value > max)) {
        throw new TypeError(`XLSX ${label} must be an unsigned integer no greater than ${max}`);
    }
}
function optionalUnsignedInteger(element: OoxmlXmlElement | undefined, name: string) {
    const raw = getOoxmlAttribute(element, undefined, name)?.trim();
    if (raw === undefined)
        return undefined;
    if (!/^(?:\+?\d+|-0+)$/u.test(raw))
        throw new Error(`XLSX ${name} must be an unsigned integer: ${raw}`);
    const value = Number(raw);
    if (!Number.isSafeInteger(value) || value > 0xFFFF_FFFF)
        throw new Error(`XLSX ${name} is out of range: ${raw}`);
    return value || 0;
}
function optionalSignedInteger(element: OoxmlXmlElement | undefined, name: string) {
    const raw = getOoxmlAttribute(element, undefined, name)?.trim();
    if (raw === undefined)
        return undefined;
    if (!/^[+-]?\d+$/u.test(raw))
        throw new Error(`XLSX ${name} must be an integer: ${raw}`);
    const value = Number(raw);
    if (!Number.isSafeInteger(value) || value < -0x8000_0000 || value > 0x7FFF_FFFF) {
        throw new Error(`XLSX ${name} is out of range: ${raw}`);
    }
    return value;
}
function optionalFiniteNumber(element: OoxmlXmlElement | undefined, name: string) {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return undefined;
    const value = Number(raw);
    if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/u.test(raw.trim()) || !Number.isFinite(value))
        throw new Error(`XLSX ${name} must be a finite number: ${raw}`);
    return value;
}
function validateOptionalSignedInteger(label: string, value: number | null | undefined) {
    if (value !== undefined && value !== null
        && (!Number.isSafeInteger(value) || value < -0x8000_0000 || value > 0x7FFF_FFFF)) {
        throw new TypeError(`XLSX ${label} must be a signed 32-bit integer or null`);
    }
}
function parseBooleanAttribute(element: OoxmlXmlElement | undefined, name: string, fallback: boolean): boolean;
function parseBooleanAttribute(element: OoxmlXmlElement | undefined, name: string, fallback: boolean | undefined): boolean | undefined;
function parseBooleanAttribute(element: OoxmlXmlElement | undefined, name: string, fallback: boolean | undefined) {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return fallback;
    if (raw === '1' || raw === 'true' || raw === 'on')
        return true;
    if (raw === '0' || raw === 'false' || raw === 'off')
        return false;
    throw new Error(`XLSX ${name} boolean is invalid: ${raw}`);
}
function ensureWorkbookChild(root: OoxmlXmlElement, namespaceUri: string, localName: 'fileRecoveryPr' | 'functionGroups' | 'fileVersion' | 'fileSharing' | 'workbookPr' | 'workbookProtection' | 'bookViews' | 'calcPr', append = false) {
    const existing = firstOoxmlElement(root, namespaceUri, localName);
    if (existing && !append)
        return existing;
    const element = ooxmlElement(ooxmlName(root.name.prefix, localName, namespaceUri));
    const order = new Map([
        ['fileVersion', 0],
        ['fileSharing', 1],
        ['workbookPr', 2],
        ['workbookProtection', 3],
        ['bookViews', 4],
        ['sheets', 5],
        ['functionGroups', 6],
        ['externalReferences', 7],
        ['definedNames', 8],
        ['calcPr', 9],
        ['oleSize', 10],
        ['customWorkbookViews', 11],
        ['pivotCaches', 12],
        ['smartTagPr', 13],
        ['smartTagTypes', 14],
        ['webPublishing', 15],
        ['fileRecoveryPr', 16],
        ['webPublishObjects', 17],
        ['extLst', 18],
    ]);
    const desiredOrder = order.get(localName) ?? Number.MAX_SAFE_INTEGER;
    const insertionIndex = root.children.findIndex((node) => node.kind === 'element'
        && node.name.namespaceUri === namespaceUri
        && (order.get(node.name.localName) ?? Number.MAX_SAFE_INTEGER) > desiredOrder);
    root.children.splice(insertionIndex >= 0 ? insertionIndex : root.children.length, 0, element);
    return element;
}
function setOptionalAttribute(element: OoxmlXmlElement, name: string, value: string | number | null | undefined) {
    if (value === undefined)
        return;
    setOoxmlAttribute(element, ooxmlName('', name, ''), value === null ? undefined : String(value));
}
function setBooleanAttribute(element: OoxmlXmlElement, name: string, value: boolean | undefined) {
    if (value === undefined)
        return;
    setOoxmlAttribute(element, ooxmlName('', name, ''), value ? '1' : '0');
}
function workbookRoot(nodes: OoxmlXmlNode[], namespaceUri: string, partPath: string) {
    const root = nodes.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== namespaceUri || root.name.localName !== 'workbook') {
        throw new Error(`XLSX workbook root is invalid: ${partPath}`);
    }
    return root;
}
