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
import type { WorkbookEditContext, XlsxWorkbookStructureEdit } from './spreadsheetTypes.js';
import type { OoxmlPackageModel, OoxmlRelationshipMutation, OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { availableWorksheetName } from '@mokrew/xlsx-shared/worksheet-name';
import { renamePivotSheetLinks } from './chartSheetLinks.js';
import { shiftVolatileDependencies } from './volatileDependencies.js';
import { syncDeclaredSharedStringCount } from './sharedStrings.js';
import { copyXlsxPackagePart, diffXlsxPartState, readXlsxPackageGraph, readXlsxPartTree, snapshotXlsxPartState, writeXlsxPartTree, writeXlsxTemplatePart, xlsxPartDrafts } from '../opc/partTrees.js';
import * as path from 'node:path';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { ooxmlContentTypeForPart, } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, cloneOoxmlNode, findOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute, visitOoxmlElements, } from '@mokrew/document/opc/ooxml/xmlAst';
import { assignCopiedLegacyIds } from './legacyDrawingIds.js';
import { rebaseXlsxFormControls } from './worksheetFormControls.js';
import { rewriteFormulaTextNodes, rewriteXlsxSheetReferences, rewriteXlsxFormulaSheetReference } from './formulaReferences.js';
import { inspectXlsxPackage } from './package.js';
import { tokenizeXlsxFormula } from './formulaLanguage.js';
import { parseXlsxWorkbookModel, validateXlsxSheetName } from './workbookModel.js';
import { applyXlsxDefinedNameEdit } from './definedNameEditor.js';
import { maximumXlsxSheetId, retainXlsxSheetIdCeiling, xlsxSheetIdCeiling } from './sheetIdentity.js';
const TABLE_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml';
const WORKSHEET_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml';
const CHARTSHEET_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml';
export function applyXlsxWorkbookStructureEdit(entries: Map<string, Uint8Array>, edit: XlsxWorkbookStructureEdit): readonly string[] {
    const before = snapshotXlsxPartState(entries);
    const context = workbookEditContext(entries);
    if (edit.kind === 'addSheet')
        addSheet(entries, context, edit);
    else if (edit.kind === 'renameSheet')
        renameSheet(entries, context, edit);
    else if (edit.kind === 'copySheet')
        copySheet(entries, context, edit);
    else if (edit.kind === 'moveSheet')
        moveSheet(entries, context, edit);
    else if (edit.kind === 'setSheetState')
        setSheetState(entries, context, edit);
    else
        deleteSheet(entries, context, edit);
    return Object.freeze(diffXlsxPartState(before, entries));
}
export function applyXlsxWorksheetTransferParts(entries: Map<string, Uint8Array>, source: import("./worksheetTransfer.js").WorksheetTransfer, preferred: string, position: number | undefined) {
    const before = workbookEditContext(entries);
    validateXlsxSheetName(preferred);
    const names = new Set<string>(before.model.sheets.map((sheet)=>sheet.name.toLocaleLowerCase('und')));
    const name = availableWorksheetName(preferred, names);
    addSheet(entries,before,{kind:'addSheet',name,...optionalField('position', position)});
    const after = workbookEditContext(entries);
    const sheet = after.model.sheets.find((item)=>item.name===name);
    if (!sheet) throw new Error('找不到复制后的目标工作表。');
    const map = new Map([[source.root,sheet.partPath]]);
    for (const part of source.parts) {
        if (map.has(part.name)) continue;
        const extension=path.posix.extname(part.name);
        const stem=part.name.slice(0,-extension.length);
        map.set(part.name,allocateUniquePartPath(entries,`${stem}-import-${sheet.position+1}${extension}`));
    }
    if (!source.parts.some(part=>part.name===source.root)) throw new Error('复制内容缺少工作表部件。');
    const overrides: Record<string, string> = {};
    const cloned = new Set<string>();
    for (const part of source.parts) {
        const target=map.get(part.name);
        if (!target) throw new Error('复制内容缺少工作表部件。');
        if (cloned.has(target)) throw new Error('复制内容包含重复的工作表部件。');
        entries.set(target,Buffer.from(part.base64,'base64'));
        cloned.add(target);
        overrides[target]=part.contentType;
        const upsert=part.relationships.map(rel=>{
            if (rel.targetMode==='External') return rel;
            const {partPath,suffix}=splitTargetSuffix(rel.target);
            const related=map.get(partPath);
            if (!related) throw new Error('复制内容缺少来源关联部件。');
            return {...rel,target:relativeRelationshipTarget(target,related)+suffix};
        });
        if (upsert.length) updateOoxmlRelationships(entries,target,{upsert}, xlsxPartDrafts(entries));
    }
    updateOoxmlContentTypes(entries,{overrides}, xlsxPartDrafts(entries));
    assignCopiedLegacyIds(entries,sheet.partPath,cloned);
    const tableNames=assignCopyTableIdentities(entries,cloned,source.namespace);
    rewriteXlsxSheetReferences(entries,source.name,name,cloned);
    for (const local of source.localNames) {
        const text={kind:'text' as const,value:rewriteXlsxFormulaSheetReference(local.formula,source.name,name)};
        rewriteCopiedTableFormula([text],tableNames);
        applyXlsxDefinedNameEdit(entries,{kind:'upsertDefinedName',scopeSheetId:sheet.id,name:local.name,formula:text.value,...optionalField('hidden', local.hidden)});
    }
    return {name,sheetId:sheet.id,partPath:sheet.partPath,parts:cloned};
}
export function appendXlsxStandaloneChartSheet(entries: Map<string, Uint8Array>,name: string,drawingPart: string) {
    return addSheet(entries,workbookEditContext(entries),{kind:'addSheet',name,drawingPart});
}
function addSheet(entries: Map<string, Uint8Array>, context: WorkbookEditContext, edit: Extract<XlsxWorkbookStructureEdit, { kind: 'addSheet' }> & Partial<{ drawingPart: string }>) {
    assertAvailableSheetName(context, edit.name);
    const position = insertionPosition(edit.position, context.model.sheets.length);
    const sheetId = allocateSheetId(context);
    const relationshipId = allocateRelationshipId(context, sheetId);
    const chart = Boolean(edit.drawingPart);
    const profile = context.inspection.profile;
    const partPath = chart ? allocateUniquePartPath(entries,path.posix.join(path.posix.dirname(context.partPath),
        'chartsheets',`mokrew-chart-sheet-${sheetId}.xml`)) : allocateSheetPartPath(entries, context.partPath, sheetId);
    if (edit.drawingPart) {
        writeXlsxTemplatePart(entries,partPath,`<chartsheet xmlns="${profile.spreadsheetml}" xmlns:r="${profile.relationshipAttributes}">`
            + '<sheetViews><sheetView workbookViewId="0"/></sheetViews><drawing r:id="rIdDrawing1"/></chartsheet>');
        updateOoxmlRelationships(entries,partPath,{upsert:[{id:'rIdDrawing1',type:profile.documentRelationships+'/drawing',
            target:relativeRelationshipTarget(partPath,edit.drawingPart),targetMode:'Internal'}]}, xlsxPartDrafts(entries));
    } else writeXlsxTemplatePart(entries, partPath, `<worksheet xmlns="${profile.spreadsheetml}"><sheetData/></worksheet>`);
    updateOoxmlContentTypes(entries, { overrides: { [partPath]: chart ? CHARTSHEET_CONTENT_TYPE : WORKSHEET_CONTENT_TYPE } }, xlsxPartDrafts(entries));
    updateOoxmlRelationships(entries, context.partPath, {
        upsert: [{
                id: relationshipId,
                type: `${profile.documentRelationships}/${chart?'chartsheet':'worksheet'}`,
                target: relativeRelationshipTarget(context.partPath, partPath),
                targetMode: 'Internal',
            }],
    }, xlsxPartDrafts(entries));
    for (const container of context.sheetsContainers) {
        insertSheetElement(container, position, newSheetElement(container, context, edit.name, sheetId, relationshipId));
    }
    shiftDefinedNameScopesForInsert(context, position);
    adjustWorkbookViewsForInsert(context, position);
    writeWorkbook(entries, context);
    return { id:`workbook:sheet:${sheetId}`,partPath };
}
function renameSheet(entries: Map<string, Uint8Array>, context: WorkbookEditContext, edit: Extract<XlsxWorkbookStructureEdit, { kind: 'renameSheet' }>): void {
    const sheet = requiredSheet(context, edit.sheetId);
    assertAvailableSheetName(context, edit.name, sheet.id);
    if (sheet.name === edit.name)
        return;
    rebaseXlsxFormControls(entries,context.model,(value: string)=>rewriteXlsxFormulaSheetReference(value,sheet.name,edit.name));
    for (const container of context.sheetsContainers) {
        const element = requiredSheetElement(container, context, sheet.relationshipId);
        setOoxmlAttribute(element, ooxmlName('', 'name', ''), edit.name);
    }
    writeWorkbook(entries, context);
    renamePivotSheetLinks(entries, context.model.advancedData, sheet, edit.name, edit.workbookName);
    rewriteXlsxSheetReferences(entries, sheet.name, edit.name);
}
function copySheet(entries: Map<string, Uint8Array>, context: WorkbookEditContext, edit: Extract<XlsxWorkbookStructureEdit, { kind: 'copySheet' }>): void {
    const source = requiredSheet(context, edit.sheetId);
    assertAvailableSheetName(context, edit.name);
    const position = insertionPosition(edit.position, context.model.sheets.length);
    const sheetId = allocateSheetId(context);
    const relationshipId = allocateRelationshipId(context, sheetId);
    const partPath = allocateSiblingCopyPath(entries, source.partPath, sheetId);
    const clonedParts = cloneXlsxPartGraph(entries, context.packageModel, source.partPath, partPath, sheetId);
    assignCopiedLegacyIds(entries,partPath,clonedParts);
    const tableNames = assignCopyTableIdentities(entries, clonedParts, context.inspection.profile.spreadsheetml);
    const sourceRelationship = context.packageModel.relationshipSets
        .find(({ sourcePart }) => sourcePart === context.partPath)?.relationships
        .find(({ id }) => id === source.relationshipId);
    if (!sourceRelationship)
        throw new Error(`XLSX source sheet relationship was not found: ${source.name}`);
    updateOoxmlRelationships(entries, context.partPath, {
        upsert: [{
                id: relationshipId,
                type: sourceRelationship.type,
                target: relativeRelationshipTarget(context.partPath, partPath),
                targetMode: 'Internal',
            }],
    }, xlsxPartDrafts(entries));
    for (const container of context.sheetsContainers) {
        const sourceElement = requiredSheetElement(container, context, source.relationshipId);
        const copiedElement = cloneOoxmlNode(sourceElement);
        setOoxmlAttribute(copiedElement, ooxmlName('', 'name', ''), edit.name);
        setOoxmlAttribute(copiedElement, ooxmlName('', 'sheetId', ''), String(sheetId));
        setOoxmlAttribute(copiedElement, ooxmlName(sourceElement.name.prefix === 'r' ? 'r' : 'r', 'id', context.inspection.profile.relationshipAttributes), relationshipId);
        insertSheetElement(container, position, copiedElement);
    }
    copyDefinedNameScopes(context, source.position, position, source.name, edit.name, tableNames);
    adjustWorkbookViewsForInsert(context, position);
    writeWorkbook(entries, context);
    rewriteXlsxSheetReferences(entries, source.name, edit.name, clonedParts);
    syncSheetStrings(entries, context, source);
}
function assignCopyTableIdentities(entries: Map<string, Uint8Array>, clonedParts: Set<string>, namespace: string) {
    const packageModel = readXlsxPackageGraph(entries);
    const names = new Set<string>();
    const copied: { part: string; xml: import('@mokrew/document/opc/ooxml/index').OoxmlXmlDocument; root: OoxmlXmlNode; name: string | undefined; displayName: string | undefined; }[] = [];
    let nextId = 0;
    for (const part of entries.keys()) {
        if (ooxmlContentTypeForPart(packageModel.contentTypes, part) !== TABLE_CONTENT_TYPE) continue;
        const xml = readXlsxPartTree(entries, part);
        const root = xml.children.find(node => node.kind === 'element' && node.name.namespaceUri === namespace && node.name.localName === 'table');
        if (!root) continue;
        const value = { part, xml, root, name: getOoxmlAttribute(root, undefined, 'name'),
            displayName: getOoxmlAttribute(root, undefined, 'displayName') };
        if (clonedParts.has(part)) {
            copied.push(value);
            continue;
        }
        for (const label of [value.name,value.displayName]) if (label) names.add(label.toLocaleLowerCase());
        nextId = Math.max(nextId, Number(getOoxmlAttribute(root, undefined, 'id')));
    }
    const tableNames = new Map<string, string>();
    for (const {part,xml,root,name,displayName} of copied) {
        const base = (displayName ?? name ?? 'Table').slice(0,240);
        let suffix = 2;
        while (names.has((base+'_'+suffix).toLocaleLowerCase())) suffix++;
        const renamed = base+'_'+suffix;
        names.add(renamed.toLocaleLowerCase());
        for (const label of [name,displayName]) if (label) tableNames.set(label.toLocaleLowerCase(),renamed);
        setOoxmlAttribute(root,ooxmlName('','id',''),String(++nextId));
        setOoxmlAttribute(root,ooxmlName('','name',''),name ? renamed : undefined);
        setOoxmlAttribute(root,ooxmlName('','displayName',''),renamed);
        writeXlsxPartTree(entries, part, xml);
    }
    if (tableNames.size) for (const part of clonedParts) {
        if (!part.endsWith('.xml')) continue;
        const xml = readXlsxPartTree(entries, part);
        visitOoxmlElements(xml,element => {
            if (!['f','formula','formula1','formula2','calculatedColumnFormula','totalsRowFormula'].includes(element.name.localName)) return;
            rewriteCopiedTableFormula(element.children,tableNames);
        });
        writeXlsxPartTree(entries, part, xml);
    }
    return tableNames;
}

function rewriteCopiedTableFormula(children: readonly OoxmlXmlNode[], tableNames: ReadonlyMap<string, string>) {
    if (!tableNames.size) return;
    for (const child of children) {
        if (child.kind!=='text' && child.kind!=='cdata') continue;
        let tokens: ReturnType<typeof tokenizeXlsxFormula>;
        try { tokens = tokenizeXlsxFormula(child.value) } catch { continue }
        for (let index=tokens.length-2; index>=0; index--) {
            const token = itemAt(tokens, index);
            const renamed = token.type==='identifier' && itemAt(tokens, index+1).type==='structured'
                ? tableNames.get(token.value.toLocaleLowerCase()) : undefined;
            if (renamed) child.value = child.value.slice(0,token.start)+renamed+child.value.slice(token.end);
        }
    }
}
function moveSheet(entries: Map<string, Uint8Array>, context: WorkbookEditContext, edit: Extract<XlsxWorkbookStructureEdit, { kind: 'moveSheet' }>): void {
    const sheet = requiredSheet(context, edit.sheetId);
    const position = existingPosition(edit.position, context.model.sheets.length);
    if (position === sheet.position)
        return;
    for (const container of context.sheetsContainers) {
        moveSheetElement(container, context, sheet.relationshipId, position);
    }
    remapDefinedNameScopes(context, (value) => movedIndex(value, sheet.position, position));
    remapWorkbookViews(context, (value) => movedIndex(value, sheet.position, position));
    writeWorkbook(entries, context);
    rewriteXlsxSheetReferences(entries, sheet.name, sheet.name, undefined, { sheets:context.model.sheets, move:true, position });
}
function setSheetState(entries: Map<string, Uint8Array>, context: WorkbookEditContext, edit: Extract<XlsxWorkbookStructureEdit, { kind: 'setSheetState' }>): void {
    const sheet = requiredSheet(context, edit.sheetId);
    if (edit.state !== 'visible' && edit.state !== 'hidden' && edit.state !== 'veryHidden') {
        throw new TypeError(`XLSX sheet state is invalid: ${edit.state}`);
    }
    if (sheet.state === edit.state)
        return;
    if (edit.state !== 'visible') {
        const visible = context.model.sheets.filter((candidate) => candidate.state === 'visible' && candidate.id !== sheet.id);
        if (visible.length === 0)
            throw new Error('XLSX workbook must retain at least one visible sheet');
        remapActiveViewsAfterHide(context, sheet.position, itemAt(visible, 0).position);
    }
    for (const container of context.sheetsContainers) {
        const element = requiredSheetElement(container, context, sheet.relationshipId);
        setOoxmlAttribute(element, ooxmlName('', 'state', ''), edit.state === 'visible' ? undefined : edit.state);
    }
    writeWorkbook(entries, context);
}
function deleteSheet(entries: Map<string, Uint8Array>, context: WorkbookEditContext, edit: Extract<XlsxWorkbookStructureEdit, { kind: 'deleteSheet' }>): void {
    const sheet = requiredSheet(context, edit.sheetId);
    if (context.model.sheets.length === 1)
        throw new Error('XLSX workbook must retain at least one sheet');
    if (sheet.state === 'visible' && context.model.sheets.filter(({ state }) => state === 'visible').length === 1) {
        throw new Error('XLSX workbook must retain at least one visible sheet');
    }
    shiftVolatileDependencies(entries,context.model,sheet);
    const previousCeiling = xlsxSheetIdCeiling(context.root);
    for (const container of context.sheetsContainers) {
        removeSheetElement(container, context, sheet.relationshipId);
    }
    if (xlsxSheetIdCeiling(context.root) < previousCeiling) retainXlsxSheetIdCeiling(context.root, previousCeiling);
    removeAndRemapDefinedNameScopes(context, sheet.position);
    adjustWorkbookViewsForDelete(context, sheet.position);
    writeWorkbook(entries, context);
    updateOoxmlRelationships(entries, context.partPath, { removeIds: [sheet.relationshipId] }, xlsxPartDrafts(entries));
    deleteOwnedPartGraph(entries, context.packageModel, sheet.partPath);
    updateOoxmlContentTypes(entries, { cleanupOrphans: true, cleanupUnusedDefaults: true }, xlsxPartDrafts(entries));
    rewriteXlsxSheetReferences(entries, sheet.name, null, undefined, { sheets:context.model.sheets });
    syncSheetStrings(entries, context, sheet);
}
function syncSheetStrings(entries: Map<string, Uint8Array>, context: WorkbookEditContext, sheet: WorkbookEditContext['model']['sheets'][number]) {
    if (sheet.kind === 'worksheet' && context.inspection.parts.sharedStrings) syncDeclaredSharedStringCount(entries);
}
function workbookEditContext(entries: Map<string, Uint8Array>): WorkbookEditContext {
    const inspection = inspectXlsxPackage(entries);
    const model = parseXlsxWorkbookModel(entries);
    const packageModel = readXlsxPackageGraph(entries);
    const partPath = inspection.parts.workbook;
    const document = readXlsxPartTree(entries, partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== inspection.profile.spreadsheetml || root.name.localName !== 'workbook') {
        throw new Error(`XLSX workbook root is invalid: ${partPath}`);
    }
    const sheetsContainers = findOoxmlElements(root, inspection.profile.spreadsheetml, 'sheets');
    if (sheetsContainers.length === 0)
        throw new Error(`XLSX workbook sheets are missing: ${partPath}`);
    return { inspection, model, packageModel, partPath, document, root, sheetsContainers };
}
function requiredSheet(context: WorkbookEditContext, sheetId: string) {
    const sheet = context.model.sheets.find(({ id }: { id: string }) => id === sheetId);
    if (!sheet)
        throw new Error(`XLSX sheet was not found: ${sheetId}`);
    return sheet;
}
export function assertAvailableSheetName(context: {model: {sheets: readonly { id: string; name: string }[]}}, name: string, excludedId?: string): void {
    validateXlsxSheetName(name);
    const duplicate = context.model.sheets.find(({ id, name: candidate }) => id !== excludedId && candidate.toLocaleLowerCase('und') === name.toLocaleLowerCase('und'));
    if (duplicate)
        throw new Error(`Duplicate XLSX sheet name: ${name}`);
}
function allocateSheetId(context: WorkbookEditContext): number {
    const maximum = xlsxSheetIdCeiling(context.root);
    if (maximum >= maximumXlsxSheetId)
        throw new Error('XLSX sheet id space is exhausted');
    return maximum + 1;
}
function allocateRelationshipId(context: WorkbookEditContext, sheetId: number): string {
    const used = new Set(context.packageModel.relationshipSets
        .find(({ sourcePart }) => sourcePart === context.partPath)?.relationships.map(({ id }) => id) ?? []);
    let suffix = 0;
    while (true) {
        const candidate = `rIdMokrewSheet${sheetId}${suffix ? `_${suffix}` : ''}`;
        if (!used.has(candidate))
            return candidate;
        suffix += 1;
    }
}
function allocateSheetPartPath(entries: Map<string, Uint8Array>, workbookPart: string, sheetId: number): string {
    const directory = path.posix.join(path.posix.dirname(workbookPart), 'worksheets');
    return allocateUniquePartPath(entries, path.posix.join(directory, `mokrew-sheet-${sheetId}.xml`));
}
function allocateSiblingCopyPath(entries: Map<string, Uint8Array>, sourcePart: string, sheetId: number): string {
    const extension = path.posix.extname(sourcePart);
    const stem = path.posix.basename(sourcePart, extension);
    return allocateUniquePartPath(entries, path.posix.join(path.posix.dirname(sourcePart), `${stem}-copy-${sheetId}${extension}`));
}
function allocateUniquePartPath(entries: Map<string, Uint8Array>, preferred: string): string {
    if (!entries.has(preferred))
        return preferred;
    const extension = path.posix.extname(preferred);
    const stem = preferred.slice(0, -extension.length);
    let suffix = 2;
    while (entries.has(`${stem}-${suffix}${extension}`))
        suffix += 1;
    return `${stem}-${suffix}${extension}`;
}
function insertionPosition(position: number | undefined, length: number): number {
    const value = position ?? length;
    if (!Number.isSafeInteger(value) || value < 0 || value > length) {
        throw new TypeError(`XLSX sheet insertion position must be between 0 and ${length}: ${value}`);
    }
    return value;
}
function existingPosition(position: number, length: number): number {
    if (!Number.isSafeInteger(position) || position < 0 || position >= length) {
        throw new TypeError(`XLSX sheet position must be between 0 and ${length - 1}: ${position}`);
    }
    return position;
}
function newSheetElement(container: OoxmlXmlElement, context: WorkbookEditContext, name: string, sheetId: number, relationshipId: string): OoxmlXmlElement {
    const prefix = container.name.prefix === 'r' ? 'rel' : 'r';
    const namespace = context.inspection.profile.relationshipAttributes;
    return ooxmlElement(ooxmlName(container.name.prefix, 'sheet', context.inspection.profile.spreadsheetml), [
        { name: ooxmlName('', 'name', ''), value: name },
        { name: ooxmlName('', 'sheetId', ''), value: String(sheetId) },
        { name: ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), value: namespace },
        { name: ooxmlName(prefix, 'id', namespace), value: relationshipId },
    ]);
}
function sheetElements(container: OoxmlXmlElement, context: WorkbookEditContext): OoxmlXmlElement[] {
    return childOoxmlElements(container, context.inspection.profile.spreadsheetml, 'sheet');
}
function requiredSheetElement(container: OoxmlXmlElement, context: WorkbookEditContext, relationshipId: string): OoxmlXmlElement {
    const element = sheetElements(container, context).find((candidate) => getOoxmlAttribute(candidate, context.inspection.profile.relationshipAttributes, 'id') === relationshipId);
    if (!element)
        throw new Error(`XLSX sheet declaration was not found for relationship ${relationshipId}`);
    return element;
}
function insertSheetElement(container: OoxmlXmlElement, position: number, element: OoxmlXmlElement): void {
    const elements = childOoxmlElements(container);
    const target = elements[position];
    if (target)
        container.children.splice(container.children.indexOf(target), 0, element);
    else
        container.children.push(element);
}
function moveSheetElement(container: OoxmlXmlElement, context: WorkbookEditContext, relationshipId: string, position: number): void {
    const element = requiredSheetElement(container, context, relationshipId);
    const oldIndex = container.children.indexOf(element);
    container.children.splice(oldIndex, 1);
    const remaining = sheetElements(container, context);
    const target = remaining[position];
    if (target)
        container.children.splice(container.children.indexOf(target), 0, element);
    else
        container.children.push(element);
}
function removeSheetElement(container: OoxmlXmlElement, context: WorkbookEditContext, relationshipId: string): void {
    const element = requiredSheetElement(container, context, relationshipId);
    container.children.splice(container.children.indexOf(element), 1);
}
function definedNameElements(context: WorkbookEditContext): OoxmlXmlElement[] {
    return findOoxmlElements(context.root, context.inspection.profile.spreadsheetml, 'definedName');
}
function definedNameScope(element: OoxmlXmlElement): number | undefined {
    const raw = getOoxmlAttribute(element, undefined, 'localSheetId');
    if (raw === undefined)
        return undefined;
    if (!/^\d+$/u.test(raw))
        throw new Error(`XLSX defined name localSheetId is invalid: ${raw}`);
    const value = Number(raw);
    if (!Number.isSafeInteger(value))
        throw new Error(`XLSX defined name localSheetId is out of range: ${raw}`);
    return value;
}
function setDefinedNameScope(element: OoxmlXmlElement, value: number): void {
    setOoxmlAttribute(element, ooxmlName('', 'localSheetId', ''), String(value));
}
function shiftDefinedNameScopesForInsert(context: WorkbookEditContext, position: number): void {
    for (const element of definedNameElements(context)) {
        const scope = definedNameScope(element);
        if (scope !== undefined && scope >= position)
            setDefinedNameScope(element, scope + 1);
    }
}
function copyDefinedNameScopes(context: WorkbookEditContext, sourcePosition: number, position: number, sourceName: string, copyName: string, tableNames: ReadonlyMap<string, string>): void {
    const sources = definedNameElements(context).filter((element) => definedNameScope(element) === sourcePosition);
    shiftDefinedNameScopesForInsert(context, position);
    for (const source of sources) {
        const clone = cloneOoxmlNode(source);
        setDefinedNameScope(clone, position);
        rewriteFormulaTextNodes(clone.children, sourceName, copyName);
        rewriteCopiedTableFormula(clone.children, tableNames);
        const parent = findElementParent(context.root, source);
        if (!parent)
            throw new Error('XLSX defined name parent was not found');
        parent.children.push(clone);
    }
}
function remapDefinedNameScopes(context: WorkbookEditContext, map: (value: number) => number): void {
    for (const element of definedNameElements(context)) {
        const scope = definedNameScope(element);
        if (scope !== undefined)
            setDefinedNameScope(element, map(scope));
    }
}
function removeAndRemapDefinedNameScopes(context: WorkbookEditContext, deletedPosition: number): void {
    for (const element of [...definedNameElements(context)]) {
        const scope = definedNameScope(element);
        if (scope === undefined)
            continue;
        if (scope === deletedPosition) {
            const parent = findElementParent(context.root, element);
            if (parent)
                parent.children.splice(parent.children.indexOf(element), 1);
        }
        else if (scope > deletedPosition) {
            setDefinedNameScope(element, scope - 1);
        }
    }
}
function findElementParent(root: OoxmlXmlElement, target: OoxmlXmlElement): OoxmlXmlElement | undefined {
    for (const child of root.children) {
        if (child === target)
            return root;
        if (child.kind !== 'element')
            continue;
        const parent = findElementParent(child, target);
        if (parent)
            return parent;
    }
    return undefined;
}
function workbookViews(context: WorkbookEditContext): OoxmlXmlElement[] {
    return findOoxmlElements(context.root, context.inspection.profile.spreadsheetml, 'workbookView');
}
function viewIndex(view: OoxmlXmlElement, attribute: 'activeTab' | 'firstSheet' | 'activeSheetId'): number {
    const raw = getOoxmlAttribute(view, undefined, attribute);
    if (raw === undefined)
        return 0;
    if (!/^\d+$/u.test(raw))
        throw new Error(`XLSX workbook view ${attribute} is invalid: ${raw}`);
    return Number(raw);
}
function setViewIndex(view: OoxmlXmlElement, attribute: 'activeTab' | 'firstSheet' | 'activeSheetId', value: number): void {
    setOoxmlAttribute(view, ooxmlName('', attribute, ''), String(value));
}
// activeSheetId is stable across reordering, unlike activeTab and
// localSheetId. Resolve legacy zero-based input before positions change.
function retainCustomViewTargets(context: WorkbookEditContext, removed?: number, replacement?: number) {
    if (!context.model.customWorkbookViews.length) return;
    const targets = new Map(context.model.customWorkbookViews.map(view => {
        const index = view.activeSheet === removed && replacement !== undefined ? replacement : view.activeSheet;
        return [view.guid.toUpperCase(), itemAt(context.model.sheets, index).sheetId];
    }));
    bindCustomViewTargets(context.root, targets);
}
function bindCustomViewTargets(root: OoxmlXmlElement | undefined, targets: ReadonlyMap<string, number>) {
    let changed = false;
    if (!root) throw new Error("Missing XLSX workbook root");
    for (const container of childOoxmlElements(root, root.name.namespaceUri, 'customWorkbookViews')) {
        for (const view of childOoxmlElements(container, root.name.namespaceUri, 'customWorkbookView')) {
            const guid = getOoxmlAttribute(view, undefined, 'guid')?.toUpperCase();
            const sheetId = guid === undefined ? undefined : targets.get(guid);
            if (sheetId !== undefined && viewIndex(view, 'activeSheetId') !== sheetId) {
                setViewIndex(view, 'activeSheetId', sheetId);
                changed = true;
            }
        }
    }
    return changed;
}
// Domain changes may be batched and materialized in a different order
// (move then hide). The replacement chosen at hide time belongs to the AST.
export function writeXlsxCustomViewTargets(entries: Map<string, Uint8Array>, workbook: ReturnType<typeof parseXlsxWorkbookModel>) {
    const targets = new Map(workbook.customWorkbookViews.map(view =>
        [view.guid.toUpperCase(), itemAt(workbook.sheets, view.activeSheet).sheetId]));
    const document = readXlsxPartTree(entries, workbook.partPath);
    const root = document.children.find(node => node.kind === 'element');
    if (bindCustomViewTargets(root, targets)) writeXlsxPartTree(entries, workbook.partPath, document);
}
function adjustWorkbookViewsForInsert(context: WorkbookEditContext, position: number): void {
    retainCustomViewTargets(context);
    for (const view of workbookViews(context)) {
        for (const attribute of ['activeTab', 'firstSheet'] as const) {
            const value = viewIndex(view, attribute);
            if (value >= position)
                setViewIndex(view, attribute, value + 1);
        }
    }
}
function remapWorkbookViews(context: WorkbookEditContext, map: (value: number) => number): void {
    retainCustomViewTargets(context);
    for (const view of workbookViews(context)) {
        for (const attribute of ['activeTab', 'firstSheet'] as const) {
            setViewIndex(view, attribute, map(viewIndex(view, attribute)));
        }
    }
}
function remapActiveViewsAfterHide(context: WorkbookEditContext, hidden: number, replacement: number): void {
    retainCustomViewTargets(context, hidden, replacement);
    for (const view of workbookViews(context)) {
        if (viewIndex(view, 'activeTab') === hidden)
            setViewIndex(view, 'activeTab', replacement);
        if (viewIndex(view, 'firstSheet') === hidden)
            setViewIndex(view, 'firstSheet', replacement);
    }
}
function adjustWorkbookViewsForDelete(context: WorkbookEditContext, deleted: number): void {
    const remainingVisible = context.model.sheets.filter((sheet) => sheet.position !== deleted && sheet.state === 'visible');
    const replacementOriginal = remainingVisible[0]?.position ?? context.model.sheets.find(({ position }) => position !== deleted)?.position ?? 0;
    retainCustomViewTargets(context, deleted, replacementOriginal);
    const replacement = replacementOriginal > deleted ? replacementOriginal - 1 : replacementOriginal;
    for (const view of workbookViews(context)) {
        for (const attribute of ['activeTab', 'firstSheet'] as const) {
            const value = viewIndex(view, attribute);
            setViewIndex(view, attribute, value === deleted ? replacement : value > deleted ? value - 1 : value);
        }
    }
}
function movedIndex(value: number, from: number, to: number): number {
    if (value === from)
        return to;
    if (from < to && value > from && value <= to)
        return value - 1;
    if (to < from && value >= to && value < from)
        return value + 1;
    return value;
}
function writeWorkbook(entries: Map<string, Uint8Array>, context: WorkbookEditContext): void {
    writeXlsxPartTree(entries, context.partPath, context.document);
}
function relativeRelationshipTarget(sourcePart: string, targetPart: string): string {
    const relative = path.posix.relative(path.posix.dirname(sourcePart), targetPart);
    if (!relative || relative.startsWith('/'))
        throw new Error(`Cannot create OPC relationship target from ${sourcePart} to ${targetPart}`);
    return relative;
}
function relationshipPartForSource(sourcePart: string): string {
    return path.posix.join(path.posix.dirname(sourcePart), '_rels', `${path.posix.basename(sourcePart)}.rels`);
}
export function cloneXlsxPartGraph(entries: Map<string, Uint8Array>, packageModel: OoxmlPackageModel, sourceRoot: string, targetRoot: string, suffix: number | string) {
    const mapping = new Map([[sourceRoot, targetRoot]]);
    const changed = new Set<string>();
    const overrides: Record<string, string> = {};
    const clone = (sourcePart: string) => {
        const targetPart = mapping.get(sourcePart) ?? allocateCloneTarget(sourcePart);
        if (changed.has(targetPart))
            return targetPart;
        copyXlsxPackagePart(entries, sourcePart, targetPart);
        changed.add(targetPart);
        const contentType = ooxmlContentTypeForPart(packageModel.contentTypes, sourcePart);
        if (!contentType)
            throw new Error(`XLSX copied part content type is missing: ${sourcePart}`);
        overrides[targetPart] = contentType;
        const relationshipSet = packageModel.relationshipSets.find(({ sourcePart: candidate }) => candidate === sourcePart);
        if (relationshipSet) {
            const upsert = relationshipSet.relationships.map((relationship): OoxmlRelationshipMutation => {
                if (relationship.targetMode === 'External') {
                    return { id: relationship.id, type: relationship.type, target: relationship.target, targetMode: 'External' };
                }
                const { partPath, suffix: targetSuffix } = splitTargetSuffix(relationship.resolvedTarget);
                const clonedTarget = clone(partPath);
                return {
                    id: relationship.id,
                    type: relationship.type,
                    target: `${relativeRelationshipTarget(targetPart, clonedTarget)}${targetSuffix}`,
                    targetMode: 'Internal',
                };
            });
            if (upsert.length > 0)
                updateOoxmlRelationships(entries, targetPart, { upsert }, xlsxPartDrafts(entries));
        }
        return targetPart;
    };
    const allocateCloneTarget = (sourcePart: string) => {
        const extension = path.posix.extname(sourcePart);
        const stem = sourcePart.slice(0, -extension.length);
        const target = allocateUniquePartPath(entries, `${stem}-copy-${suffix}${extension}`);
        mapping.set(sourcePart, target);
        return target;
    };
    clone(sourceRoot);
    updateOoxmlContentTypes(entries, { overrides }, xlsxPartDrafts(entries));
    return Object.freeze(changed);
}
export function deleteOwnedPartGraph(entries: Map<string, Uint8Array>, packageModel: OoxmlPackageModel, rootPart: string): void {
    const reachable = new Set<string>([rootPart]);
    const queue = [rootPart];
    while (queue.length > 0) {
        const source = queue.shift();
        const set = packageModel.relationshipSets.find(({ sourcePart }) => sourcePart === source);
        for (const relationship of set?.relationships ?? []) {
            if (relationship.targetMode !== 'Internal')
                continue;
            const target = splitTargetSuffix(relationship.resolvedTarget).partPath;
            if (!reachable.has(target)) {
                reachable.add(target);
                queue.push(target);
            }
        }
    }
    const deleting = new Set<string>([rootPart]);
    let changed = true;
    while (changed) {
        changed = false;
        for (const target of reachable) {
            if (deleting.has(target))
                continue;
            const incoming = packageModel.relationshipSets.flatMap((set) => set.relationships
                .filter((relationship) => relationship.targetMode === 'Internal'
                && splitTargetSuffix(relationship.resolvedTarget).partPath === target)
                .map(() => set.sourcePart));
            if (incoming.every((source) => deleting.has(source))) {
                deleting.add(target);
                changed = true;
            }
        }
    }
    for (const partPath of deleting) {
        entries.delete(partPath);
        entries.delete(relationshipPartForSource(partPath));
    }
}
function splitTargetSuffix(target: string): { partPath: string; suffix: string } {
    const index = target.search(/[?#]/u);
    return index < 0 ? { partPath: target, suffix: '' } : { partPath: target.slice(0, index), suffix: target.slice(index) };
}
