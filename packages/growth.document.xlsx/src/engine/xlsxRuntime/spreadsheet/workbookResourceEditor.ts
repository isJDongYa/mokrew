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
import type { XlsxWorkbookResourceEdit } from './spreadsheetTypes.js';
import type { OoxmlXmlDocument, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { readXlsxPackageGraph, readXlsxPartTree, writeXlsxPartTree, xlsxPartDrafts } from '../opc/partTrees.js';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { localQueryNode,localSourceKind,localTextProperties,validateLocalConnectionDescription,
    validateLocalQuery,validateLocalQueryUpdate } from './localQuery.js';
import { ensureLocalQueryTableStyle } from './styleEditor.js';
import { setTextEncoding } from './textConnection.js';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { requireUnusedConnection } from './dataSourceBindings.js';
import { validateWebScreenSize } from './workbookResources.js';
import { patchWebPublishRecords } from './webPublish.js';
import { inspectXlsxPackage } from './package.js';
import { rewriteXlsxExternalReferenceIndexes } from './formulaReferences.js';
import { deleteOwnedPartGraph } from './workbookEditor.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
export function applyXlsxWorkbookResourceEdit(entries: Map<string, Uint8Array>, edit: XlsxWorkbookResourceEdit): readonly string[] {
    if (edit.kind === 'setConnection' || edit.kind === 'removeConnection')
        return editConnection(entries, edit);
    if (edit.kind === 'setPivotCache' || edit.kind === 'removePivotCache')
        return editPivotCache(entries, edit);
    if (edit.kind === 'removeExternalReference')
        return removeExternalReference(entries, edit);
    if (edit.kind === 'setWebPublishing')
        return setWebPublishing(entries, edit);
    return editCustomView(entries, edit);
}
// Update the two recipe copies together. The table/query association and
// destination are checked against the source AST before the grid write.
export function updateLocalQuerySteps(entries: Map<string, Uint8Array>, {part,connectionId,nextSpec}: {part:string;connectionId:number;nextSpec:string},tablePart?: string) {
    const inspection=inspectXlsxPackage(entries), ns=inspection.profile.spreadsheetml;
    const link=singleWorkbookRelationship(readXlsxPackageGraph(entries),inspection.parts.workbook,
        inspection.profile.documentRelationships+'/connections','connections');
    if (!link || link.targetMode!=='Internal') throw new Error('本地查询的连接已失效。');
    const connections=readXlsxPartTree(entries,link.resolvedTarget);
    const list=requiredRoot(connections,ns,'connections',link.resolvedTarget);
    const connection=childOoxmlElements(list,ns,'connection').find(c=>Number(getOoxmlAttribute(c,'','id'))===connectionId);
    const table=readXlsxPartTree(entries,part);
    const query=requiredRoot(table,ns,'queryTable',part);
    if (!connection||Number(getOoxmlAttribute(query,'','connectionId'))!==connectionId)
        throw new Error('本地查询的连接已变更。');
    const first=localQueryNode(connection), second=localQueryNode(query);
    const previous=getOoxmlAttribute(first,'','spec');
    if (!previous||previous!==getOoxmlAttribute(second,'','spec'))throw new Error('本地查询参数已变更。');
    const sorted=validateLocalQueryUpdate(previous,nextSpec);
    if(previous===nextSpec)return;
    // A query-editor sort updates the preset, never a user-selected style.
    if(tablePart&&sorted){
        const tree=readXlsxPartTree(entries,tablePart);
        const host=requiredRoot(tree,ns,'table',tablePart);
        const style=firstOoxmlElement(host,ns,'tableStyleInfo');
        if(style && getOoxmlAttribute(style,'','name')==='TableStylePreset3_Accent1'){
            setOoxmlAttribute(style,ooxmlName('','name',''),ensureLocalQueryTableStyle(entries,'sorted'));
            writeXlsxPartTree(entries,tablePart,tree);
        }
    }
    if (!first || !second) throw new Error('Missing XLSX local query specification');
    for(const node of [first,second])setOoxmlAttribute(node,ooxmlName('','spec',''),nextSpec);
    writeXlsxPartTree(entries,link.resolvedTarget,connections);
    writeXlsxPartTree(entries,part,table);
}

function updateLocalTextConnection(root: OoxmlXmlElement,connection: OoxmlXmlElement,edit: Extract<XlsxWorkbookResourceEdit,{kind:'setConnection'}>) {
    const ns=connection.name.namespaceUri;
    const attr=(key: string)=>getOoxmlAttribute(connection,'',key);
    const recipe=localQueryNode(connection), text=childOoxmlElements(connection,ns,'textPr');
    if(attr('type')!=='6'||!recipe||localSourceKind(getOoxmlAttribute(recipe,'','spec'))!=='text'
        ||text.length!==1||getOoxmlAttribute(text[0],'','sourceFile')!==''||
        ['dbPr','olapPr','webPr','parameters'].some(key=>firstOoxmlElement(connection,ns,key))||
        ['sourceFile','odcFile','credentials','singleSignOnId'].some(key=>attr(key)!==undefined)||
        ['deleted','savePassword','refreshOnLoad','background','keepAlive'].some(key=>['1','true'].includes(attr(key)??'')))
        throw new Error('只能编辑未绑定的本地文本连接。');
    const name=edit.name===undefined?attr('name'):edit.name;
    const spec=edit.localSpec===undefined?getOoxmlAttribute(recipe,'','spec'):edit.localSpec;
    if (name === undefined || spec === undefined) throw new TypeError('本地查询名称或来源参数无效，不能保存文件路径或连接凭据。');
    validateLocalQuery({name,spec});
    if(localSourceKind(spec)!=='text')throw new Error('本地文本连接只能更换为本地文本来源。');
    if(childOoxmlElements(root,ns,'connection').some(item=>item!==connection&&
        getOoxmlAttribute(item,'','name')?.toLowerCase()===name.toLowerCase()))
        throw new Error('此连接名称已存在。');
    if(edit.description!==undefined){
        validateLocalConnectionDescription(edit.description);
        setOoxmlAttribute(connection,ooxmlName('','description',''),edit.description||undefined);
    }
    if(edit.name!==undefined){
        setOoxmlAttribute(connection,ooxmlName('','name',''),name);
        setOoxmlAttribute(recipe,ooxmlName('','title',''),name);
    }
    if(edit.localSpec!==undefined){
        const properties=localTextProperties(itemAt(text, 0).name.prefix,ns,spec);
        connection.children[connection.children.indexOf(itemAt(text, 0))]=properties;
        setOoxmlAttribute(recipe,ooxmlName('','spec',''),spec);
    }
}

function editConnection(entries: Map<string, Uint8Array>, edit: Extract<XlsxWorkbookResourceEdit, { kind: 'setConnection' | 'removeConnection' }>): readonly string[] {
    validatePositiveId(edit.connectionId, 'connection id');
    const inspection = inspectXlsxPackage(entries);
    const packageModel = readXlsxPackageGraph(entries);
    const relationship = singleWorkbookRelationship(packageModel, inspection.parts.workbook, `${inspection.profile.documentRelationships}/connections`, 'connections');
    if (!relationship || relationship.targetMode !== 'Internal' || !entries.has(relationship.resolvedTarget)) {
        throw new Error(`XLSX connection was not found: ${edit.connectionId}`);
    }
    const partPath = relationship.resolvedTarget;
    const document = readXlsxPartTree(entries, partPath);
    const root = requiredRoot(document, inspection.profile.spreadsheetml, 'connections', partPath);
    const connection = childOoxmlElements(root, inspection.profile.spreadsheetml, 'connection').find((element) => Number(getOoxmlAttribute(element, undefined, 'id')) === edit.connectionId);
    if (!connection)
        throw new Error(`XLSX connection was not found: ${edit.connectionId}`);
    if (edit.kind === 'removeConnection') {
        requireUnusedConnection(entries, packageModel, inspection, edit.connectionId);
        root.children.splice(root.children.indexOf(connection), 1);
        if (childOoxmlElements(root, inspection.profile.spreadsheetml, 'connection').length === 0) {
            updateOoxmlRelationships(entries, inspection.parts.workbook, { removeIds: [relationship.id] }, xlsxPartDrafts(entries));
            deleteOwnedPartGraph(entries, packageModel, partPath);
            updateOoxmlContentTypes(entries, { cleanupOrphans: true, cleanupUnusedDefaults: true }, xlsxPartDrafts(entries));
            return Object.freeze([inspection.parts.workbook, partPath, '[Content_Types].xml']);
        }
    }
    else {
        const recipe=localQueryNode(connection);
        if(recipe&&(edit.background||edit.refreshOnLoad||edit.keepAlive||edit.textEncoding!==undefined))
            throw new Error('本地查询不支持后台访问或独立更改连接编码。');
        if(edit.localSpec!==undefined||edit.name!==undefined||edit.description!==undefined){
            requireUnusedConnection(entries,packageModel,inspection,edit.connectionId);
            updateLocalTextConnection(root,connection,edit);
        }
        if (edit.textEncoding !== undefined) {
            const ns = inspection.profile.spreadsheetml;
            setTextEncoding(firstOoxmlElement(connection, ns, 'textPr'), edit.textEncoding, ns === OOXML_NAMESPACE.strictSpreadsheetml);
        }
        setBoolean(connection, 'background', edit.background);
        setBoolean(connection, 'refreshOnLoad', edit.refreshOnLoad);
        setBoolean(connection, 'saveData', edit.saveData);
        setBoolean(connection, 'keepAlive', edit.keepAlive);
    }
    if (!writeXlsxPartTree(entries, partPath, document))
        return Object.freeze([]);
    return Object.freeze([partPath]);
}
function editPivotCache(entries: Map<string, Uint8Array>, edit: Extract<XlsxWorkbookResourceEdit, { kind: 'setPivotCache' | 'removePivotCache' }>): readonly string[] {
    validatePositiveId(edit.cacheId, 'pivot cache id');
    const context = workbookContext(entries);
    const cache = context.model.pivotCaches.find(({ cacheId }: { cacheId: number }) => cacheId === edit.cacheId);
    if (!cache)
        throw new Error(`XLSX pivot cache was not found: ${edit.cacheId}`);
    if (edit.kind === 'setPivotCache') {
        const document = readXlsxPartTree(entries, cache.partPath);
        const root = requiredRoot(document, context.inspection.profile.spreadsheetml, 'pivotCacheDefinition', cache.partPath);
        setBoolean(root, 'saveData', edit.saveData);
        setBoolean(root, 'refreshOnLoad', edit.refreshOnLoad);
        if (!writeXlsxPartTree(entries, cache.partPath, document))
            return Object.freeze([]);
        return Object.freeze([cache.partPath]);
    }
    assertNoExternalInbound(context.packageModel, cache.partPath, context.inspection.parts.workbook, cache.relationshipId, 'pivot cache');
    const container = firstOoxmlElement(context.root, context.inspection.profile.spreadsheetml, 'pivotCaches');
    const element = childOoxmlElements(container ?? context.root, context.inspection.profile.spreadsheetml, 'pivotCache').find((candidate) => Number(getOoxmlAttribute(candidate, undefined, 'cacheId')) === edit.cacheId);
    if (!container || !element)
        throw new Error(`XLSX pivot cache declaration was not found: ${edit.cacheId}`);
    container.children.splice(container.children.indexOf(element), 1);
    if (childOoxmlElements(container, context.inspection.profile.spreadsheetml, 'pivotCache').length === 0) {
        context.root.children.splice(context.root.children.indexOf(container), 1);
    }
    writeXlsxPartTree(entries, context.partPath, context.document);
    updateOoxmlRelationships(entries, context.partPath, { removeIds: [cache.relationshipId] }, xlsxPartDrafts(entries));
    deleteOwnedPartGraph(entries, context.packageModel, cache.partPath);
    updateOoxmlContentTypes(entries, { cleanupOrphans: true, cleanupUnusedDefaults: true }, xlsxPartDrafts(entries));
    return Object.freeze([context.partPath, cache.partPath, '[Content_Types].xml']);
}
function removeExternalReference(entries: Map<string, Uint8Array>, { externalReferenceId, keepValues, part }: Extract<XlsxWorkbookResourceEdit, {kind: 'removeExternalReference'}>): readonly string[] {
    const context = workbookContext(entries);
    const reference = context.model.externalReferences.find(({ id }: { id: string }) => id === externalReferenceId);
    if (!reference)
        throw new Error(`XLSX external reference was not found: ${externalReferenceId}`);
    const externalReferenceIndex = context.model.externalReferences.indexOf(reference) + 1;
    if (keepValues !== undefined && typeof keepValues !== 'boolean') throw new TypeError('Invalid keepValues option');
    if ((keepValues || part !== undefined) && (reference.kind !== 'externalBook' || part !== reference.partPath))
        throw new Error('The selected external workbook has changed');
    const freeze = keepValues ? {
        namespace: context.inspection.profile.spreadsheetml,
        worksheets: new Set(context.model.sheets.filter((s) => s.kind === 'worksheet').map((s) => s.partPath)),
    } : undefined;
    const container = firstOoxmlElement(context.root, context.inspection.profile.spreadsheetml, 'externalReferences');
    const element = childOoxmlElements(container ?? context.root, context.inspection.profile.spreadsheetml, 'externalReference').find((candidate) => getOoxmlAttribute(candidate, context.inspection.profile.relationshipAttributes, 'id') === reference.relationshipId);
    if (!container || !element)
        throw new Error(`XLSX external reference declaration was not found: ${externalReferenceId}`);
    container.children.splice(container.children.indexOf(element), 1);
    if (childOoxmlElements(container, context.inspection.profile.spreadsheetml, 'externalReference').length === 0) {
        context.root.children.splice(context.root.children.indexOf(container), 1);
    }
    writeXlsxPartTree(entries, context.partPath, context.document);
    updateOoxmlRelationships(entries, context.partPath, { removeIds: [reference.relationshipId] }, xlsxPartDrafts(entries));
    deleteOwnedPartGraph(entries, context.packageModel, reference.partPath);
    updateOoxmlContentTypes(entries, { cleanupOrphans: true, cleanupUnusedDefaults: true }, xlsxPartDrafts(entries));
    rewriteXlsxExternalReferenceIndexes(entries, externalReferenceIndex, freeze);
    return Object.freeze([context.partPath, reference.partPath, '[Content_Types].xml']);
}
function setWebPublishing(entries: Map<string, Uint8Array>, edit: Extract<XlsxWorkbookResourceEdit, { kind: 'setWebPublishing' }>): readonly string[] {
    validateOptionalUnsigned(edit.dpi, 'web publishing dpi');
    validateOptionalUnsigned(edit.codePage, 'web publishing code page');
    validateOptionalText(edit.targetScreenSize, 'web publishing target screen size');
    validateOptionalText(edit.characterSet, 'web publishing character set');
    validateWebScreenSize(edit.targetScreenSize ?? undefined);
    const context = workbookContext(entries);
    if (edit.codePage != null && context.inspection.profile.conformance !== 'transitional')
        throw new TypeError('codePage is a Transitional XLSX web publishing attribute');
    if (edit.objectChanges !== undefined) {
        const namespace = context.inspection.profile.spreadsheetml;
        patchWebPublishRecords(firstOoxmlElement(context.root, namespace, 'webPublishObjects'), edit.objectChanges, namespace);
        const options = ['css', 'thicket', 'longFileNames', 'vml', 'allowPng', 'targetScreenSize', 'dpi', 'codePage', 'characterSet'] as const;
        if (!options.some(key => edit[key] !== undefined)) {
            return Object.freeze(writeXlsxPartTree(entries, context.partPath, context.document) ? [context.partPath] : []);
        }
    }
    const element = firstOoxmlElement(context.root, context.inspection.profile.spreadsheetml, 'webPublishing')
        ?? insertWorkbookElement(context.root, context.inspection.profile.spreadsheetml, 'webPublishing', 15);
    setBoolean(element, 'css', edit.css);
    setBoolean(element, 'thicket', edit.thicket);
    setBoolean(element, 'longFileNames', edit.longFileNames);
    setBoolean(element, 'vml', edit.vml);
    setBoolean(element, 'allowPng', edit.allowPng);
    setOptional(element, 'targetScreenSize', edit.targetScreenSize);
    setOptional(element, 'dpi', edit.dpi);
    setOptional(element, 'codePage', edit.codePage);
    setOptional(element, 'characterSet', edit.characterSet);
    if (!writeXlsxPartTree(entries, context.partPath, context.document))
        return Object.freeze([]);
    return Object.freeze([context.partPath]);
}
function editCustomView(entries: Map<string, Uint8Array>, edit: Extract<XlsxWorkbookResourceEdit, { kind: 'upsertCustomView' | 'deleteCustomView' }>): readonly string[] {
    validateGuid(edit.guid);
    const context = workbookContext(entries);
    let container = firstOoxmlElement(context.root, context.inspection.profile.spreadsheetml, 'customWorkbookViews');
    const existing = childOoxmlElements(container ?? context.root, context.inspection.profile.spreadsheetml, 'customWorkbookView').find((element) => (getOoxmlAttribute(element, undefined, 'guid') ?? '').toUpperCase() === edit.guid.toUpperCase());
    if (edit.kind === 'deleteCustomView') {
        if (!container || !existing)
            throw new Error(`XLSX custom workbook view was not found: ${edit.guid}`);
        container.children.splice(container.children.indexOf(existing), 1);
        if (childOoxmlElements(container, context.inspection.profile.spreadsheetml, 'customWorkbookView').length === 0) {
            context.root.children.splice(context.root.children.indexOf(container), 1);
        }
    }
    else {
        if (typeof edit.name !== 'string' || !edit.name.trim())
            throw new TypeError('XLSX custom workbook view name is invalid');
        if (!Number.isSafeInteger(edit.activeSheet) || edit.activeSheet < 0 || context.model.sheets[edit.activeSheet]?.state !== 'visible') {
            throw new TypeError(`XLSX custom workbook view active sheet is invalid: ${edit.activeSheet}`);
        }
        if (edit.includePrintSettings !== undefined && typeof edit.includePrintSettings !== 'boolean') {
            throw new TypeError('XLSX custom workbook view includePrintSettings must be a boolean');
        }
        container ??= insertWorkbookElement(context.root, context.inspection.profile.spreadsheetml, 'customWorkbookViews', 11);
        const element = existing ?? ooxmlElement(ooxmlName(container.name.prefix, 'customWorkbookView', context.inspection.profile.spreadsheetml));
        if (!existing)
            container.children.push(element);
        setOptional(element, 'name', edit.name);
        setOptional(element, 'guid', edit.guid.toUpperCase());
        setOptional(element, 'activeSheetId', itemAt(context.model.sheets, edit.activeSheet).sheetId);
        // Leave dimensions captured by the original window alone. Required
        // extents default to the current view, or zero for a headless book.
        if (getOoxmlAttribute(element, undefined, 'windowWidth') === undefined)
            setOptional(element, 'windowWidth', context.model.views[0]?.width ?? 0);
        if (getOoxmlAttribute(element, undefined, 'windowHeight') === undefined)
            setOptional(element, 'windowHeight', context.model.views[0]?.height ?? 0);
        setBoolean(element, 'includePrintSettings', edit.includePrintSettings);
    }
    const changed: string[] = [];
    if (writeXlsxPartTree(entries, context.partPath, context.document)) {
        changed.push(context.partPath);
    }
    if (edit.kind === 'deleteCustomView') {
        changed.push(...removeCustomSheetViewReferences(entries, context, edit.guid));
    }
    return Object.freeze([...new Set(changed)].sort());
}
function removeCustomSheetViewReferences(entries: Map<string, Uint8Array>, context: ReturnType<typeof workbookContext>, guid: string): string[] {
    const changed: string[] = [];
    for (const sheet of context.model.sheets) {
        // All three sheet kinds can have a view linked by the workbook GUID.
        if (!['worksheet', 'chartSheet', 'dialogSheet'].includes(sheet.kind))
            continue;
        const document = readXlsxPartTree(entries, sheet.partPath);
        const root = requiredRoot(document, context.inspection.profile.spreadsheetml, sheet.kind.toLowerCase(), sheet.partPath);
        const container = firstOoxmlElement(root, context.inspection.profile.spreadsheetml, 'customSheetViews');
        if (!container)
            continue;
        for (const view of [...childOoxmlElements(container, context.inspection.profile.spreadsheetml, 'customSheetView')]) {
            if ((getOoxmlAttribute(view, undefined, 'guid') ?? '').toUpperCase() === guid.toUpperCase()) {
                container.children.splice(container.children.indexOf(view), 1);
            }
        }
        if (childOoxmlElements(container, context.inspection.profile.spreadsheetml, 'customSheetView').length === 0) {
            root.children.splice(root.children.indexOf(container), 1);
        }
        if (writeXlsxPartTree(entries, sheet.partPath, document)) {
            changed.push(sheet.partPath);
        }
    }
    return changed;
}
function workbookContext(entries: Map<string, Uint8Array>) {
    const inspection = inspectXlsxPackage(entries);
    const model = parseXlsxWorkbookModel(entries);
    const packageModel = readXlsxPackageGraph(entries);
    const partPath = inspection.parts.workbook;
    const document = readXlsxPartTree(entries, partPath);
    const root = requiredRoot(document, inspection.profile.spreadsheetml, 'workbook', partPath);
    return { inspection, model, packageModel, partPath, document, root };
}
function singleWorkbookRelationship(model: ReturnType<typeof parseOoxmlPackageModel>, workbookPart: string, type: string, label: string) {
    const matches = model.relationshipSets.find(({ sourcePart }) => sourcePart === workbookPart)?.relationships.filter((relationship) => relationship.type === type) ?? [];
    if (matches.length > 1)
        throw new Error(`XLSX workbook has multiple ${label} relationships`);
    return matches[0];
}
function assertNoExternalInbound(model: ReturnType<typeof parseOoxmlPackageModel>, targetPart: string, allowedSource: string, allowedRelationshipId: string, label: string): void {
    const incoming = model.relationshipSets.flatMap((set) => set.relationships
        .filter((relationship) => relationship.targetMode === 'Internal'
        && relationship.resolvedTarget === targetPart
        && !(set.sourcePart === allowedSource && relationship.id === allowedRelationshipId))
        .map((relationship) => `${set.sourcePart}#${relationship.id}`));
    if (incoming.length > 0)
        throw new Error(`Cannot remove XLSX ${label}; it is still referenced by ${incoming.join(', ')}`);
}
function requiredRoot(document: OoxmlXmlDocument, namespaceUri: string, localName: string, partPath: string): OoxmlXmlElement {
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== namespaceUri || root.name.localName !== localName) {
        throw new Error(`XLSX ${localName} root is invalid: ${partPath}`);
    }
    return root;
}
function insertWorkbookElement(root: OoxmlXmlElement, namespaceUri: string, localName: string, desiredOrder: number): OoxmlXmlElement {
    const order = new Map([
        ['fileVersion', 0], ['fileSharing', 1], ['workbookPr', 2], ['workbookProtection', 3], ['bookViews', 4],
        ['sheets', 5], ['functionGroups', 6], ['externalReferences', 7], ['definedNames', 8], ['calcPr', 9],
        ['oleSize', 10], ['customWorkbookViews', 11], ['pivotCaches', 12], ['smartTagPr', 13], ['smartTagTypes', 14],
        ['webPublishing', 15], ['fileRecoveryPr', 16], ['webPublishObjects', 17], ['extLst', 18],
    ]);
    const element = ooxmlElement(ooxmlName(root.name.prefix, localName, namespaceUri));
    const index = root.children.findIndex((node) => node.kind === 'element'
        && node.name.namespaceUri === namespaceUri
        && (order.get(node.name.localName) ?? Number.MAX_SAFE_INTEGER) > desiredOrder);
    root.children.splice(index >= 0 ? index : root.children.length, 0, element);
    return element;
}
function setBoolean(element: OoxmlXmlElement, name: string, value: boolean | undefined): void {
    if (value === undefined)
        return;
    if (typeof value !== 'boolean')
        throw new TypeError(`XLSX ${name} must be a boolean`);
    setOoxmlAttribute(element, ooxmlName('', name, ''), value ? '1' : '0');
}
function setOptional(element: OoxmlXmlElement, name: string, value: string | number | null | undefined): void {
    if (value === undefined)
        return;
    setOoxmlAttribute(element, ooxmlName('', name, ''), value === null ? undefined : String(value));
}
function validatePositiveId(value: number, label: string): void {
    if (!Number.isSafeInteger(value) || value <= 0 || value > 0xFFFF_FFFF)
        throw new TypeError(`XLSX ${label} is invalid: ${value}`);
}
function validateOptionalUnsigned(value: number | null | undefined, label: string): void {
    if (value !== undefined && value !== null && (!Number.isSafeInteger(value) || value < 0 || value > 0xFFFF_FFFF)) {
        throw new TypeError(`XLSX ${label} is invalid: ${value}`);
    }
}
function validateOptionalText(value: string | null | undefined, label: string): void {
    if (value !== undefined && value !== null && (typeof value !== 'string' || value.length === 0)) {
        throw new TypeError(`XLSX ${label} is invalid`);
    }
}
function validateGuid(guid: string): void {
    if (!/^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/iu.test(guid)) {
        throw new TypeError(`XLSX custom workbook view GUID is invalid: ${guid}`);
    }
}
