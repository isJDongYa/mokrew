// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/workbookModel.mjs
import { SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { childOoxmlElements, findOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxWorkbookResourceCatalog, } from './workbookResources.js';
import { inspectXlsxExtensions } from './extensions.js';
import { parseXlsxAdvancedDataCatalog } from './advancedData.js';
import { parseXlsxWorkbookRevisionHistory } from './revisionHistory.js';
import { parseXlsxSmartTagProperties, parseXlsxSmartTagTypes, } from './smartTag.js';
import { inspectXlsxPartTree, readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
export function parseXlsxWorkbookModel(entries, { readXmlPart = path => inspectXlsxPartTree(entries, path) } = {}) {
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
    const calculation = parseCalculationProperties(firstOoxmlElement(root, inspection.profile.spreadsheetml, 'calcPr'));
    const calculationChain = parseCalculationChain(readXmlPart, inspection, sheets);
    const security = parseWorkbookSecurity(root, inspection.profile.spreadsheetml);
    const resources = parseXlsxWorkbookResourceCatalog(entries, inspection, root, sheets);
    const smartTagProperties = parseXlsxSmartTagProperties(firstOoxmlElement(root, inspection.profile.spreadsheetml, 'smartTagPr'));
    const smartTagTypes = parseXlsxSmartTagTypes(firstOoxmlElement(root, inspection.profile.spreadsheetml, 'smartTagTypes'), inspection.profile.spreadsheetml);
    const extensions = inspectXlsxExtensions(entries);
    const advancedData = parseXlsxAdvancedDataCatalog(entries, inspection);
    const revisionHistory = parseXlsxWorkbookRevisionHistory(entries, inspection);
    return Object.freeze({
        partPath: inspection.parts.workbook,
        conformance: inspection.profile.conformance,
        identity: inspection.identity,
        documentProperties: inspection.documentProperties,
        ...(fileVersionElement ? { fileVersion: parseFileVersion(fileVersionElement) } : {}),
        properties: Object.freeze({
            dateSystem: date1904 ? '1904' : '1900',
            ...(codeName ? { codeName } : {}),
            ...(defaultThemeVersion !== undefined ? { defaultThemeVersion } : {}),
        }),
        views: Object.freeze(views),
        sheets: Object.freeze(sheets),
        definedNames: Object.freeze(definedNames),
        calculation,
        ...(calculationChain ? { calculationChain } : {}),
        security,
        externalReferences: resources.externalReferences,
        connections: resources.connections,
        localCubes: resources.localCubes,
        pivotCaches: resources.pivotCaches,
        ...(resources.webPublishing ? { webPublishing: resources.webPublishing } : {}),
        customWorkbookViews: resources.customWorkbookViews,
        ...(smartTagProperties ? { smartTagProperties } : {}),
        smartTagTypes,
        extensions,
        advancedData,
        ...(revisionHistory ? { revisionHistory } : {}),
    });
}
function parseWorkbookSecurity(root, namespaceUri) {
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
function parsePasswordVerifier(element, prefix, legacyAttribute) {
    if (!element)
        return undefined;
    const attributeName = (suffix) => prefix ? `${prefix}${suffix[0].toUpperCase()}${suffix.slice(1)}` : suffix;
    const legacyHash = getOoxmlAttribute(element, undefined, legacyAttribute);
    const algorithm = getOoxmlAttribute(element, undefined, attributeName('algorithmName'));
    const hash = getOoxmlAttribute(element, undefined, attributeName('hashValue'));
    const salt = getOoxmlAttribute(element, undefined, attributeName('saltValue'));
    const spinRaw = getOoxmlAttribute(element, undefined, attributeName('spinCount'));
    const hasModern = algorithm !== undefined || hash !== undefined || salt !== undefined || spinRaw !== undefined;
    if (legacyHash && hasModern)
        throw new Error(`XLSX ${prefix || 'sharing'} password verifier is ambiguous`);
    if (legacyHash) {
        if (!/^[0-9A-F]{4}$/iu.test(legacyHash))
            throw new Error(`XLSX ${prefix || 'sharing'} legacy password hash is invalid`);
        return Object.freeze({ kind: 'legacy', hash: legacyHash.toUpperCase() });
    }
    if (!hasModern)
        return undefined;
    if (!algorithm || !hash || !salt || !spinRaw) {
        throw new Error(`XLSX ${prefix || 'sharing'} modern password verifier is incomplete`);
    }
    const spinCount = Number(spinRaw);
    const verifier = { kind: 'modern', algorithm, hash, salt, spinCount };
    validateXlsxPasswordVerifier(verifier, `${prefix || 'sharing'} password verifier`);
    return Object.freeze(verifier);
}
export function applyXlsxWorkbookSecurityEdit(entries, edit) {
    validateWorkbookSecurityEdit(edit);
    const inspection = inspectXlsxPackage(entries);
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
function validateWorkbookSecurityEdit(edit) {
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
export function validateXlsxPasswordVerifier(verifier, label) {
    if (verifier.kind === 'legacy') {
        if (!/^[0-9A-F]{4}$/iu.test(verifier.hash))
            throw new TypeError(`XLSX ${label} legacy hash is invalid`);
        return;
    }
    if (verifier.kind !== 'modern' || !verifier.algorithm.trim())
        throw new TypeError(`XLSX ${label} algorithm is invalid`);
    if (!isCanonicalBase64(verifier.hash) || !isCanonicalBase64(verifier.salt)) {
        throw new TypeError(`XLSX ${label} hash and salt must be canonical base64`);
    }
    if (!Number.isSafeInteger(verifier.spinCount) || verifier.spinCount <= 0 || verifier.spinCount > 10_000_000) {
        throw new TypeError(`XLSX ${label} spin count is invalid`);
    }
}
function isCanonicalBase64(value) {
    return /^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/u.test(value) && value.length > 0;
}
function setPasswordVerifier(element, prefix, legacyAttribute, verifier) {
    const attributeName = (suffix) => prefix ? `${prefix}${suffix[0].toUpperCase()}${suffix.slice(1)}` : suffix;
    for (const name of [legacyAttribute, attributeName('algorithmName'), attributeName('hashValue'), attributeName('saltValue'), attributeName('spinCount')]) {
        setOoxmlAttribute(element, ooxmlName('', name, ''), undefined);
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
function parseCalculationChain(readXmlPart, inspection, sheets) {
    const partPath = inspection.parts.calcChain;
    if (!partPath)
        return undefined;
    const document = processMarkupCompatibility(readXmlPart(partPath), SUPPORTED_XLSX_NAMESPACES);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== inspection.profile.spreadsheetml || root.name.localName !== 'calcChain') {
        throw new Error(`XLSX calculation chain root is invalid: ${partPath}`);
    }
    const formulaCells = calculationFormulaCells(readXmlPart, inspection, sheets);
    let currentSheetId;
    const identities = new Set();
    const cells = childOoxmlElements(root, inspection.profile.spreadsheetml, 'c').map((element, index) => {
        const explicitSheetId = optionalUnsignedInteger(element, 'i');
        if (explicitSheetId !== undefined)
            currentSheetId = explicitSheetId;
        if (currentSheetId === undefined)
            throw new Error('XLSX calculation chain first cell must specify a sheet id');
        if (currentSheetId < 1 || currentSheetId > 65_534) {
            throw new Error(`XLSX calculation chain sheet id is out of the Excel range: ${currentSheetId}`);
        }
        const sheet = sheets.find(({ sheetId }) => sheetId === currentSheetId);
        if (!sheet || sheet.kind !== 'worksheet') {
            throw new Error(`XLSX calculation chain sheet was not found or is not a worksheet: ${currentSheetId}`);
        }
        const reference = getOoxmlAttribute(element, undefined, 'r');
        const legacyReference = inspection.profile.conformance === 'transitional'
            ? getOoxmlAttribute(element, undefined, 'ref') : undefined;
        if (reference !== undefined && legacyReference !== undefined && reference.toUpperCase() !== legacyReference.toUpperCase())
            throw new Error('XLSX calculation chain attributes r and ref disagree');
        const cell = reference ?? legacyReference ?? '';
        validateCalculationCellReference(cell);
        const identity = `${sheet.id}!${cell.toUpperCase()}`;
        if (identities.has(identity))
            throw new Error(`Duplicate XLSX calculation chain cell: ${identity}`);
        identities.add(identity);
        if (!formulaCells.get(sheet.id)?.has(cell.toUpperCase())) {
            throw new Error(`XLSX calculation chain cell does not contain a formula: ${identity}`);
        }
        const newDependencyLevel = parseBooleanAttribute(element, 'l', false);
        const childChain = parseBooleanAttribute(element, 's', false);
        if (newDependencyLevel && childChain)
            throw new Error(`XLSX calculation chain cell cannot set both l and s: ${identity}`);
        return Object.freeze({
            id: `workbook:calc-chain:${index}`,
            sheetId: sheet.id,
            cell: cell.toUpperCase(),
            referenceAttribute: reference === undefined ? 'ref' : 'r',
            newDependencyLevel,
            childChain,
            newThread: parseBooleanAttribute(element, 't', false),
            arrayFormula: parseBooleanAttribute(element, 'a', false),
        });
    });
    return Object.freeze({ partPath, cells: Object.freeze(cells) });
}
function calculationFormulaCells(readXmlPart, inspection, sheets) {
    const output = new Map();
    for (const sheet of sheets) {
        if (sheet.kind !== 'worksheet')
            continue;
        const document = processMarkupCompatibility(readXmlPart(sheet.partPath), SUPPORTED_XLSX_NAMESPACES);
        const formulas = new Set();
        for (const cell of findOoxmlElements(document, inspection.profile.spreadsheetml, 'c')) {
            if (!firstOoxmlElement(cell, inspection.profile.spreadsheetml, 'f'))
                continue;
            const reference = getOoxmlAttribute(cell, undefined, 'r') ?? '';
            validateCalculationCellReference(reference);
            formulas.add(reference.toUpperCase());
        }
        output.set(sheet.id, formulas);
    }
    return output;
}
function validateCalculationCellReference(value) {
    const match = /^([A-Z]+)([1-9]\d*)$/iu.exec(value);
    if (!match)
        throw new Error(`XLSX calculation chain cell reference is invalid: ${value || '<empty>'}`);
    let column = 0;
    for (const character of match[1].toUpperCase())
        column = column * 26 + character.charCodeAt(0) - 64;
    const row = Number(match[2]);
    if (column < 1 || column > 16_384 || row < 1 || row > 1_048_576) {
        throw new Error(`XLSX calculation chain cell reference is outside the worksheet range: ${value}`);
    }
}
function parseCalculationProperties(element) {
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
        fullCalculationOnLoad: element ? parseBooleanAttribute(element, 'fullCalcOnLoad', false) : false,
        iterate: element ? parseBooleanAttribute(element, 'iterate', false) : false,
        iterationCount: optionalUnsignedInteger(element, 'iterateCount') ?? 100,
        iterationDelta: optionalFiniteNumber(element, 'iterateDelta') ?? 0.001,
        fullPrecision: element ? parseBooleanAttribute(element, 'fullPrecision', true) : true,
        calculationCompleted: element ? parseBooleanAttribute(element, 'calcCompleted', true) : true,
        calculateOnSave: element ? parseBooleanAttribute(element, 'calcOnSave', true) : true,
        concurrentCalculation: element ? parseBooleanAttribute(element, 'concurrentCalc', true) : true,
        ...(concurrentManualCount !== undefined ? { concurrentManualCount } : {}),
        forceFullCalculation: element ? parseBooleanAttribute(element, 'forceFullCalc', false) : false,
    });
}
export function applyXlsxCalculationPropertiesEdit(entries, edit) {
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
function validateCalculationPropertiesEdit(edit) {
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
function parseWorkbookDefinedNames(root, namespaceUri, sheets) {
    const container = firstOoxmlElement(root, namespaceUri, 'definedNames');
    if (!container)
        return Object.freeze([]);
    const identities = new Set();
    return childOoxmlElements(container, namespaceUri, 'definedName').map((element) => {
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
        return Object.freeze({
            id: `workbook:defined-name:${encodeURIComponent(identityScope)}:${encodeURIComponent(name)}`,
            name,
            scope,
            formula: elementText(element),
            ...(getOoxmlAttribute(element, undefined, 'comment')!==undefined &&
                {comment:getOoxmlAttribute(element,undefined,'comment')}),
            hidden: parseBooleanAttribute(element, 'hidden', false),
            type: name === '_xlnm.Print_Area'
                ? 'printArea'
                : name === '_xlnm.Print_Titles'
                    ? 'printTitles'
                    : 'name',
        });
    });
}
function elementText(element) {
    return element.children
        .filter((node) => node.kind === 'text' || node.kind === 'cdata')
        .map(({ value }) => value)
        .join('');
}
export function validateXlsxDefinedName(name) {
    if (!name || [...name].length > 255 || !/^[\p{L}_\\][\p{L}\p{N}_.\\]*$/u.test(name)) {
        throw new TypeError(`XLSX defined name is invalid: ${name || '<empty>'}`);
    }
    if (/^[RC]$/iu.test(name) || /^\$?[A-Z]{1,3}\$?[1-9]\d*$/iu.test(name) || /^R\d+C\d+$/iu.test(name)) {
        throw new TypeError(`XLSX defined name cannot be a cell reference: ${name}`);
    }
}
function parseWorkbookSheets(elements, inspection) {
    if (elements.length === 0)
        throw new Error(`XLSX workbook contains no sheets: ${inspection.parts.workbook}`);
    const ids = new Set();
    const names = new Set();
    const relationships = new Set();
    const targets = new Set();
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
function sheetCapabilities(kind) {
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
export function validateXlsxSheetName(name) {
    if (!name || [...name].length > 31 || /[\u0000\u0003\\/*?:\[\]]/u.test(name) || name.startsWith("'") || name.endsWith("'")) {
        throw new Error(`XLSX sheet name is invalid: ${name || '<empty>'}`);
    }
}
export function applyXlsxWorkbookPropertiesEdit(entries, edit) {
    validateWorkbookPropertiesEdit(edit);
    const inspection = inspectXlsxPackage(entries);
    const partPath = inspection.parts.workbook;
    const document = readXlsxPartTree(entries, partPath);
    const root = workbookRoot(document.children, inspection.profile.spreadsheetml, partPath);
    if (edit.fileVersion) {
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
export function applyXlsxWorkbookViewEdit(entries, edit) {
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
function parseWorkbookView(element, index) {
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
function validateWorkbookViewEdit(edit) {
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
function workbookViewIndex(viewId) {
    const match = /^workbook:view:(0|[1-9]\d*)$/u.exec(viewId);
    if (!match)
        throw new TypeError(`Invalid XLSX workbook view id: ${viewId}`);
    const index = Number(match[1]);
    if (!Number.isSafeInteger(index))
        throw new TypeError(`Invalid XLSX workbook view id: ${viewId}`);
    return index;
}
function parseFileVersion(element) {
    const applicationName = getOoxmlAttribute(element, undefined, 'appName');
    const lastEdited = optionalUnsignedInteger(element, 'lastEdited');
    const lowestEdited = optionalUnsignedInteger(element, 'lowestEdited');
    const build = getOoxmlAttribute(element, undefined, 'rupBuild');
    const codeName = getOoxmlAttribute(element, undefined, 'codeName');
    return Object.freeze({
        ...(applicationName ? { applicationName } : {}),
        ...(lastEdited !== undefined ? { lastEdited } : {}),
        ...(lowestEdited !== undefined ? { lowestEdited } : {}),
        ...(build ? { build } : {}),
        ...(codeName ? { codeName } : {}),
    });
}
function validateWorkbookPropertiesEdit(edit) {
    if (edit.dateSystem !== undefined && edit.dateSystem !== '1900' && edit.dateSystem !== '1904') {
        throw new TypeError(`XLSX date system is invalid: ${edit.dateSystem}`);
    }
    validateOptionalString('workbook code name', edit.codeName);
    validateOptionalUnsignedInteger('default theme version', edit.defaultThemeVersion, 0xFFFF_FFFF);
    if (!edit.fileVersion)
        return;
    validateOptionalString('fileVersion application name', edit.fileVersion.applicationName);
    validateOptionalString('fileVersion build', edit.fileVersion.build);
    validateOptionalString('fileVersion code name', edit.fileVersion.codeName);
    validateOptionalUnsignedInteger('fileVersion lastEdited', edit.fileVersion.lastEdited, 0xFFFF_FFFF);
    validateOptionalUnsignedInteger('fileVersion lowestEdited', edit.fileVersion.lowestEdited, 0xFFFF_FFFF);
}
function validateOptionalString(label, value) {
    if (value !== undefined && value !== null && (typeof value !== 'string' || value.length === 0)) {
        throw new TypeError(`XLSX ${label} must be a non-empty string or null`);
    }
}
function validateOptionalUnsignedInteger(label, value, max) {
    if (value !== undefined && value !== null && (!Number.isSafeInteger(value) || value < 0 || value > max)) {
        throw new TypeError(`XLSX ${label} must be an unsigned integer no greater than ${max}`);
    }
}
function optionalUnsignedInteger(element, name) {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return undefined;
    if (!/^\d+$/u.test(raw))
        throw new Error(`XLSX ${name} must be an unsigned integer: ${raw}`);
    const value = Number(raw);
    if (!Number.isSafeInteger(value) || value > 0xFFFF_FFFF)
        throw new Error(`XLSX ${name} is out of range: ${raw}`);
    return value;
}
function optionalSignedInteger(element, name) {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return undefined;
    if (!/^-?\d+$/u.test(raw))
        throw new Error(`XLSX ${name} must be an integer: ${raw}`);
    const value = Number(raw);
    if (!Number.isSafeInteger(value) || value < -0x8000_0000 || value > 0x7FFF_FFFF) {
        throw new Error(`XLSX ${name} is out of range: ${raw}`);
    }
    return value;
}
function optionalFiniteNumber(element, name) {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return undefined;
    const value = Number(raw);
    if (!Number.isFinite(value))
        throw new Error(`XLSX ${name} must be a finite number: ${raw}`);
    return value;
}
function validateOptionalSignedInteger(label, value) {
    if (value !== undefined && value !== null
        && (!Number.isSafeInteger(value) || value < -0x8000_0000 || value > 0x7FFF_FFFF)) {
        throw new TypeError(`XLSX ${label} must be a signed 32-bit integer or null`);
    }
}
function parseBooleanAttribute(element, name, fallback) {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return fallback;
    if (raw === '1' || raw === 'true' || raw === 'on')
        return true;
    if (raw === '0' || raw === 'false' || raw === 'off')
        return false;
    throw new Error(`XLSX ${name} boolean is invalid: ${raw}`);
}
function ensureWorkbookChild(root, namespaceUri, localName) {
    const existing = firstOoxmlElement(root, namespaceUri, localName);
    if (existing)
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
function setOptionalAttribute(element, name, value) {
    if (value === undefined)
        return;
    setOoxmlAttribute(element, ooxmlName('', name, ''), value === null ? undefined : String(value));
}
function setBooleanAttribute(element, name, value) {
    if (value === undefined)
        return;
    setOoxmlAttribute(element, ooxmlName('', name, ''), value ? '1' : '0');
}
function workbookRoot(nodes, namespaceUri, partPath) {
    const root = nodes.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== namespaceUri || root.name.localName !== 'workbook') {
        throw new Error(`XLSX workbook root is invalid: ${partPath}`);
    }
    return root;
}
