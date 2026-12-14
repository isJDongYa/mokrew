// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/definedNameEditor.mjs
import { readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxWorkbookModel, validateXlsxDefinedName } from './workbookModel.js';
export function applyXlsxDefinedNameEdit(entries, edit) {
    validateXlsxDefinedName(edit.name);
    const inspection = inspectXlsxPackage(entries);
    const model = parseXlsxWorkbookModel(entries);
    const localSheetId = edit.scopeSheetId === undefined
        ? undefined
        : model.sheets.find(({ id }) => id === edit.scopeSheetId)?.position;
    if (edit.scopeSheetId !== undefined && localSheetId === undefined) {
        throw new Error(`XLSX defined name scope sheet was not found: ${edit.scopeSheetId}`);
    }
    const partPath = inspection.parts.workbook;
    const document = readXlsxPartTree(entries, partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== inspection.profile.spreadsheetml || root.name.localName !== 'workbook') {
        throw new Error(`XLSX workbook root is invalid: ${partPath}`);
    }
    let container = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'definedNames');
    const existing = container
        ? childOoxmlElements(container, inspection.profile.spreadsheetml, 'definedName').find((element) => (getOoxmlAttribute(element, undefined, 'name') ?? '').toLocaleLowerCase('und') === edit.name.toLocaleLowerCase('und')
            && parsedLocalSheetId(element) === localSheetId)
        : undefined;
    if (edit.kind === 'moveDefinedNameScope') {
        if (!container || !existing) throw new Error(`找不到名称：${edit.name}`);
        const destinationId = edit.destinationScopeSheetId === undefined
            ? undefined : model.sheets.find(({ id }) => id === edit.destinationScopeSheetId)?.position;
        if (edit.destinationScopeSheetId !== undefined && destinationId === undefined) throw new Error('找不到名称的新作用域');
        if (destinationId === localSheetId) return Object.freeze([]);
        const duplicate = childOoxmlElements(container, inspection.profile.spreadsheetml, 'definedName').some(element =>
            (getOoxmlAttribute(element, undefined, 'name') ?? '').toLocaleLowerCase('und') === edit.name.toLocaleLowerCase('und')
            && parsedLocalSheetId(element) === destinationId);
        if (duplicate) throw new Error(`目标作用域中已有名称：${edit.name}`);
        setOoxmlAttribute(existing, ooxmlName('', 'localSheetId', ''), destinationId === undefined ? undefined : String(destinationId));
    }
    else if (edit.kind === 'deleteDefinedName') {
        if (!container || !existing)
            throw new Error(`XLSX defined name was not found: ${edit.name}`);
        container.children.splice(container.children.indexOf(existing), 1);
        if (childOoxmlElements(container, inspection.profile.spreadsheetml, 'definedName').length === 0) {
            root.children.splice(root.children.indexOf(container), 1);
        }
    }
    else {
        if (typeof edit.formula !== 'string' || edit.formula.length === 0) {
            throw new TypeError(`XLSX defined name formula must be a non-empty string: ${edit.name}`);
        }
        if (edit.hidden !== undefined && typeof edit.hidden !== 'boolean') {
            throw new TypeError(`XLSX defined name hidden must be a boolean: ${edit.name}`);
        }
        container ??= ensureDefinedNames(root, inspection.profile.spreadsheetml);
        const element = existing ?? ooxmlElement(ooxmlName(container.name.prefix, 'definedName', inspection.profile.spreadsheetml), [{ name: ooxmlName('', 'name', ''), value: edit.name }]);
        if (!existing)
            container.children.push(element);
        setOoxmlAttribute(element, ooxmlName('', 'name', ''), edit.name);
        setOoxmlAttribute(element, ooxmlName('', 'localSheetId', ''), localSheetId === undefined ? undefined : String(localSheetId));
        if (edit.hidden !== undefined) {
            setOoxmlAttribute(element, ooxmlName('', 'hidden', ''), edit.hidden ? '1' : undefined);
        }
        if (edit.comment!==undefined) {
            if (typeof edit.comment!=='string' || edit.comment.length>255) throw new TypeError('Invalid defined name comment');
            setOoxmlAttribute(element,ooxmlName('', 'comment', ''),edit.comment||undefined);
        }
        replaceElementText(element, edit.formula);
    }
    if (!writeXlsxPartTree(entries, partPath, document))
        return Object.freeze([]);
    return Object.freeze([partPath]);
}
function parsedLocalSheetId(element) {
    const raw = getOoxmlAttribute(element, undefined, 'localSheetId');
    if (raw === undefined)
        return undefined;
    if (!/^\d+$/u.test(raw))
        throw new Error(`XLSX defined name localSheetId is invalid: ${raw}`);
    return Number(raw);
}
function ensureDefinedNames(root, namespaceUri) {
    const element = ooxmlElement(ooxmlName(root.name.prefix, 'definedNames', namespaceUri));
    const order = new Map([
        ['sheets', 0],
        ['functionGroups', 1],
        ['externalReferences', 2],
        ['definedNames', 3],
        ['calcPr', 4],
        ['oleSize', 5],
        ['customWorkbookViews', 6],
        ['pivotCaches', 7],
        ['extLst', 8],
    ]);
    const desired = order.get('definedNames');
    const index = root.children.findIndex((node) => node.kind === 'element'
        && node.name.namespaceUri === namespaceUri
        && (order.get(node.name.localName) ?? Number.MAX_SAFE_INTEGER) > desired);
    root.children.splice(index >= 0 ? index : root.children.length, 0, element);
    return element;
}
function replaceElementText(element, value) {
    const output = [];
    let inserted = false;
    for (const node of element.children) {
        if (node.kind === 'text' || node.kind === 'cdata') {
            if (!inserted)
                output.push({ kind: 'text', value });
            inserted = true;
        }
        else {
            output.push(node);
        }
    }
    if (!inserted)
        output.push({ kind: 'text', value });
    element.children = output;
}
