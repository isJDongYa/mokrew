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
import type { XlsxDefinedNameEdit } from './spreadsheetTypes.js';
import type { OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { relatedFormulaOwners, rewriteFormulaHost, visitFormulaElements } from './formulaHosts.js';
import { parseXlsxFormula, rewriteXlsxFormulaNames } from './formulaLanguage.js';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxWorkbookModel, validateXlsxDefinedName } from './workbookModel.js';
export function applyXlsxDefinedNameEdit(entries: Map<string, Uint8Array>, edit: XlsxDefinedNameEdit): readonly string[] {
    validateXlsxDefinedName(edit.name);
    const inspection = inspectXlsxPackage(entries);
    const model = parseXlsxWorkbookModel(entries);
    const localSheetId = edit.scopeSheetId === undefined
        ? undefined
        : model.sheets.find(({ id }: { id: string }) => id === edit.scopeSheetId)?.position;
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
    if (edit.kind === 'renameDefinedName') {
        if (!existing) throw new Error(`找不到名称：${edit.name}`);
        validateXlsxDefinedName(edit.newName);
        if (/^_xlnm\./iu.test(edit.name) || /^_xlnm\./iu.test(edit.newName) || /^(?:TRUE|FALSE)$/iu.test(edit.newName))
            throw new Error('不能使用保留名称');
        const previous = getOoxmlAttribute(existing, undefined, 'name');
        if (previous === edit.newName) return Object.freeze([]);
        const target = model.definedNames.find(n => (n.scope.kind === 'sheet' ? n.scope.sheetId : undefined) === edit.scopeSheetId && n.name === previous);
        if (model.definedNames.some(n => n !== target && (n.scope.kind === 'sheet' ? n.scope.sheetId : undefined) === edit.scopeSheetId && fold(n.name) === fold(edit.newName)))
            throw new Error(`目标作用域中已有名称：${edit.newName}`);
        setOoxmlAttribute(existing, ooxmlName('', 'name', ''), edit.newName);
        writeXlsxPartTree(entries, partPath, document);
        if (!target) throw new Error('Missing XLSX defined name');
        return renameConsumers(entries, model, target, edit.newName, partPath);
    }
    if (edit.kind === 'moveDefinedNameScope') {
        if (!container || !existing) throw new Error(`找不到名称：${edit.name}`);
        const destinationId = edit.destinationScopeSheetId === undefined
            ? undefined : model.sheets.find(({ id }: { id: string }) => id === edit.destinationScopeSheetId)?.position;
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
        if (/^\s|\s$/u.test(edit.formula) && !existing)
            setOoxmlAttribute(element, ooxmlName('xml', 'space', OOXML_NAMESPACE.xml), 'preserve');
        replaceElementText(element, edit.formula);
    }
    if (!writeXlsxPartTree(entries, partPath, document))
        return Object.freeze([]);
    return Object.freeze([partPath]);
}
function parsedLocalSheetId(element: OoxmlXmlElement): number | undefined {
    const raw = getOoxmlAttribute(element, undefined, 'localSheetId');
    if (raw === undefined)
        return undefined;
    if (!/^\d+$/u.test(raw))
        throw new Error(`XLSX defined name localSheetId is invalid: ${raw}`);
    return Number(raw);
}
function ensureDefinedNames(root: OoxmlXmlElement, namespaceUri: string): OoxmlXmlElement {
    const element = ooxmlElement(ooxmlName(root.name.prefix, 'definedNames', namespaceUri));
    const order = new Map([
        ['fileVersion', -5],
        ['fileSharing', -4],
        ['workbookPr', -3],
        ['workbookProtection', -2],
        ['bookViews', -1],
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
        && (order.get(node.name.localName) ?? Number.MAX_SAFE_INTEGER) > (desired ?? Number.MAX_SAFE_INTEGER));
    root.children.splice(index >= 0 ? index : root.children.length, 0, element);
    return element;
}
function replaceElementText(element: OoxmlXmlElement, value: string): void {
    const output: OoxmlXmlNode[] = [];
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

const fold = (value: string) => value.toLocaleLowerCase('und');
function renameConsumers(entries: Map<string, Uint8Array>, model: ReturnType<typeof parseXlsxWorkbookModel>, target: {name: string; formula: string; scope: {kind?:string; sheetId?:string}}, newName: string, workbookPart: string) {
    const sheets = new Map<string, string>(model.sheets.map((sheet) => [sheet.partPath, sheet.id]));
    const owners = new Map<string, string | undefined>(sheets);
    for (const [part, owner] of relatedFormulaOwners(entries, sheets)) owners.set(part,owner);
    owners.set(workbookPart,undefined);
    const updated = new Set([workbookPart]);
    const byName = new Map(model.sheets.map((sheet) => [fold(sheet.name),sheet.id]));
    const old = fold(target.name);
    const localScopes = (name: string) => new Set(model.definedNames.flatMap(n=>fold(n.name)===name && n.scope.kind === 'sheet' ? [n.scope.sheetId] : []));
    const locals = localScopes(old), shadows = localScopes(fold(newName));
    let callable = false;
    try {
        let expression = parseXlsxFormula(target.formula);
        while (expression.kind === 'group') expression = expression.expression;
        callable = expression.kind === 'call' && expression.name === 'LAMBDA';
    } catch { /* An unsupported definition can still be referenced by name. */ }
    for (const [part,owner] of owners) {
        if (!entries.has(part) || !part.endsWith('.xml')) continue;
        const document = readXlsxPartTree(entries, part);
        let changed = false;
        visitFormulaElements(document, element => {
            const { localName, namespaceUri } = element.name;
            if (localName === 'table' && ([OOXML_NAMESPACE.spreadsheetml,OOXML_NAMESPACE.strictSpreadsheetml]).some(uri=>uri===namespaceUri)) {
                if (['displayName','name'].some(key => fold(getOoxmlAttribute(element,undefined,key) ?? '') === fold(newName)))
                    throw new Error('名称与表格名称冲突');
            }
            const workbookName = localName === 'definedName' && part === workbookPart;
                const localId = workbookName ? parsedLocalSheetId(element) : undefined;
            const home = localId !== undefined ? model.sheets[localId]?.id : workbookName ? undefined : owner;
            changed = rewriteFormulaHost(element, text => {
                if (!fold(text).includes(old)) return text;
                return rewriteXlsxFormulaNames(text, (name: string, qualifier, call) => {
                    if (fold(name) !== old || call && !callable) return;
                    const scope = qualifier === undefined ? home : byName.get(fold(qualifier));
                    if (qualifier !== undefined && !scope) return;
                    if (target.scope.sheetId !== undefined) return scope === target.scope.sheetId ? newName : undefined;
                    if (qualifier !== undefined || scope !== undefined && locals.has(scope)) return;
                    if (scope !== undefined && shadows.has(scope)) throw new Error(`改名后的引用会被工作表名称 ${newName} 遮蔽`);
                    return newName;
                });
            }) || changed;
        });
        if (changed && writeXlsxPartTree(entries,part,document)) updated.add(part);
    }
    return Object.freeze([...updated]);
}
