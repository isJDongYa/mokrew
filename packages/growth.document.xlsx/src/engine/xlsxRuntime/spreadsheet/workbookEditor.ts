// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/workbookEditor.mjs
import { availableWorksheetName } from '@mokrew/xlsx-shared/worksheet-name';
import { renamePivotSheetLinks } from './chartSheetLinks.js';
import { shiftVolatileDependencies } from './volatileDependencies.js';
import { parseXlsxSharedStringTable,synchronizeSharedStringCounts } from './sharedStrings.js';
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
export function applyXlsxWorkbookStructureEdit(entries, edit) {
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
export function applyXlsxWorksheetTransferParts(entries, source, preferred, position) {
    const before = workbookEditContext(entries);
    validateXlsxSheetName(preferred);
    const names = new Set(before.model.sheets.map(sheet=>sheet.name.toLocaleLowerCase('und')));
    const name = availableWorksheetName(preferred, names);
    addSheet(entries,before,{name,position});
    const after = workbookEditContext(entries);
    const sheet = after.model.sheets.find(item=>item.name===name);
    if (!sheet) throw new Error('找不到复制后的目标工作表。');
    const map = new Map([[source.root,sheet.partPath]]);
    for (const part of source.parts) {
        if (map.has(part.name)) continue;
        const extension=path.posix.extname(part.name);
        const stem=part.name.slice(0,-extension.length);
        map.set(part.name,allocateUniquePartPath(entries,`${stem}-import-${sheet.position+1}${extension}`));
    }
    if (!source.parts.some(part=>part.name===source.root)) throw new Error('复制内容缺少工作表部件。');
    const overrides = {};
    const cloned = new Set();
    for (const part of source.parts) {
        const target=map.get(part.name);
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
        const body=[{kind:'text',value:rewriteXlsxFormulaSheetReference(local.formula,source.name,name)}];
        rewriteCopiedTableFormula(body,tableNames);
        applyXlsxDefinedNameEdit(entries,{kind:'upsertDefinedName',scopeSheetId:sheet.id,name:local.name,formula:body[0].value,hidden:local.hidden});
    }
    return {name,sheetId:sheet.id,partPath:sheet.partPath,parts:cloned};
}
export function appendXlsxStandaloneChartSheet(entries,name,drawingPart) {
    return addSheet(entries,workbookEditContext(entries),{name,drawingPart});
}
function addSheet(entries, context, edit) {
    assertAvailableSheetName(context, edit.name);
    const position = insertionPosition(edit.position, context.model.sheets.length);
    const sheetId = allocateSheetId(context);
    const relationshipId = allocateRelationshipId(context, sheetId);
    const chart = Boolean(edit.drawingPart);
    const profile = context.inspection.profile;
    const partPath = chart ? allocateUniquePartPath(entries,path.posix.join(path.posix.dirname(context.partPath),
        'chartsheets',`mokrew-chart-sheet-${sheetId}.xml`)) : allocateSheetPartPath(entries, context.partPath, sheetId);
    if (chart) {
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
function renameSheet(entries, context, edit) {
    const sheet = requiredSheet(context, edit.sheetId);
    assertAvailableSheetName(context, edit.name, sheet.id);
    if (sheet.name === edit.name)
        return;
    rebaseXlsxFormControls(entries,context.model,value=>rewriteXlsxFormulaSheetReference(value,sheet.name,edit.name));
    for (const container of context.sheetsContainers) {
        const element = requiredSheetElement(container, context, sheet.relationshipId);
        setOoxmlAttribute(element, ooxmlName('', 'name', ''), edit.name);
    }
    writeWorkbook(entries, context);
    renamePivotSheetLinks(entries, context.model.advancedData, sheet, edit.name, edit.workbookName);
    rewriteXlsxSheetReferences(entries, sheet.name, edit.name);
}
function copySheet(entries, context, edit) {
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
function assignCopyTableIdentities(entries, clonedParts, namespace) {
    const packageModel = readXlsxPackageGraph(entries);
    const names = new Set();
    const copied = [];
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
    const tableNames = new Map();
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

function rewriteCopiedTableFormula(children, tableNames) {
    if (!tableNames.size) return;
    for (const child of children) {
        if (child.kind!=='text' && child.kind!=='cdata') continue;
        let tokens;
        try { tokens = tokenizeXlsxFormula(child.value) } catch { continue }
        for (let index=tokens.length-2; index>=0; index--) {
            const token = tokens[index];
            const renamed = token.type==='identifier' && tokens[index+1].type==='structured'
                ? tableNames.get(token.value.toLocaleLowerCase()) : undefined;
            if (renamed) child.value = child.value.slice(0,token.start)+renamed+child.value.slice(token.end);
        }
    }
}
function moveSheet(entries, context, edit) {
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
function setSheetState(entries, context, edit) {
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
        remapActiveViewsAfterHide(context, sheet.position, visible[0].position);
    }
    for (const container of context.sheetsContainers) {
        const element = requiredSheetElement(container, context, sheet.relationshipId);
        setOoxmlAttribute(element, ooxmlName('', 'state', ''), edit.state === 'visible' ? undefined : edit.state);
    }
    writeWorkbook(entries, context);
}
function deleteSheet(entries, context, edit) {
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
function syncSheetStrings(entries, context, sheet) {
    if (sheet.kind === 'worksheet' && context.inspection.parts.sharedStrings) {
        const strings=parseXlsxSharedStringTable(entries);
        if (strings?.declaredCount!==undefined && strings.declaredCount!==strings.referenceCount)
            synchronizeSharedStringCounts(entries,strings.items);
    }
}
function workbookEditContext(entries) {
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
function requiredSheet(context, sheetId) {
    const sheet = context.model.sheets.find(({ id }) => id === sheetId);
    if (!sheet)
        throw new Error(`XLSX sheet was not found: ${sheetId}`);
    return sheet;
}
export function assertAvailableSheetName(context, name, excludedId) {
    validateXlsxSheetName(name);
    const duplicate = context.model.sheets.find(({ id, name: candidate }) => id !== excludedId && candidate.toLocaleLowerCase('und') === name.toLocaleLowerCase('und'));
    if (duplicate)
        throw new Error(`Duplicate XLSX sheet name: ${name}`);
}
function allocateSheetId(context) {
    const maximum = xlsxSheetIdCeiling(context.root);
    if (maximum >= maximumXlsxSheetId)
        throw new Error('XLSX sheet id space is exhausted');
    return maximum + 1;
}
function allocateRelationshipId(context, sheetId) {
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
function allocateSheetPartPath(entries, workbookPart, sheetId) {
    const directory = path.posix.join(path.posix.dirname(workbookPart), 'worksheets');
    return allocateUniquePartPath(entries, path.posix.join(directory, `mokrew-sheet-${sheetId}.xml`));
}
function allocateSiblingCopyPath(entries, sourcePart, sheetId) {
    const extension = path.posix.extname(sourcePart);
    const stem = path.posix.basename(sourcePart, extension);
    return allocateUniquePartPath(entries, path.posix.join(path.posix.dirname(sourcePart), `${stem}-copy-${sheetId}${extension}`));
}
function allocateUniquePartPath(entries, preferred) {
    if (!entries.has(preferred))
        return preferred;
    const extension = path.posix.extname(preferred);
    const stem = preferred.slice(0, -extension.length);
    let suffix = 2;
    while (entries.has(`${stem}-${suffix}${extension}`))
        suffix += 1;
    return `${stem}-${suffix}${extension}`;
}
function insertionPosition(position, length) {
    const value = position ?? length;
    if (!Number.isSafeInteger(value) || value < 0 || value > length) {
        throw new TypeError(`XLSX sheet insertion position must be between 0 and ${length}: ${value}`);
    }
    return value;
}
function existingPosition(position, length) {
    if (!Number.isSafeInteger(position) || position < 0 || position >= length) {
        throw new TypeError(`XLSX sheet position must be between 0 and ${length - 1}: ${position}`);
    }
    return position;
}
function newSheetElement(container, context, name, sheetId, relationshipId) {
    const prefix = container.name.prefix === 'r' ? 'rel' : 'r';
    const namespace = context.inspection.profile.relationshipAttributes;
    return ooxmlElement(ooxmlName(container.name.prefix, 'sheet', context.inspection.profile.spreadsheetml), [
        { name: ooxmlName('', 'name', ''), value: name },
        { name: ooxmlName('', 'sheetId', ''), value: String(sheetId) },
        { name: ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), value: namespace },
        { name: ooxmlName(prefix, 'id', namespace), value: relationshipId },
    ]);
}
function sheetElements(container, context) {
    return childOoxmlElements(container, context.inspection.profile.spreadsheetml, 'sheet');
}
function requiredSheetElement(container, context, relationshipId) {
    const element = sheetElements(container, context).find((candidate) => getOoxmlAttribute(candidate, context.inspection.profile.relationshipAttributes, 'id') === relationshipId);
    if (!element)
        throw new Error(`XLSX sheet declaration was not found for relationship ${relationshipId}`);
    return element;
}
function insertSheetElement(container, position, element) {
    const elements = childOoxmlElements(container);
    const target = elements[position];
    if (target)
        container.children.splice(container.children.indexOf(target), 0, element);
    else
        container.children.push(element);
}
function moveSheetElement(container, context, relationshipId, position) {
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
function removeSheetElement(container, context, relationshipId) {
    const element = requiredSheetElement(container, context, relationshipId);
    container.children.splice(container.children.indexOf(element), 1);
}
function definedNameElements(context) {
    return findOoxmlElements(context.root, context.inspection.profile.spreadsheetml, 'definedName');
}
function definedNameScope(element) {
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
function setDefinedNameScope(element, value) {
    setOoxmlAttribute(element, ooxmlName('', 'localSheetId', ''), String(value));
}
function shiftDefinedNameScopesForInsert(context, position) {
    for (const element of definedNameElements(context)) {
        const scope = definedNameScope(element);
        if (scope !== undefined && scope >= position)
            setDefinedNameScope(element, scope + 1);
    }
}
function copyDefinedNameScopes(context, sourcePosition, position, sourceName, copyName, tableNames) {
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
function remapDefinedNameScopes(context, map) {
    for (const element of definedNameElements(context)) {
        const scope = definedNameScope(element);
        if (scope !== undefined)
            setDefinedNameScope(element, map(scope));
    }
}
function removeAndRemapDefinedNameScopes(context, deletedPosition) {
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
function findElementParent(root, target) {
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
function workbookViews(context) {
    return findOoxmlElements(context.root, context.inspection.profile.spreadsheetml, 'workbookView');
}
function viewIndex(view, attribute) {
    const raw = getOoxmlAttribute(view, undefined, attribute);
    if (raw === undefined)
        return 0;
    if (!/^\d+$/u.test(raw))
        throw new Error(`XLSX workbook view ${attribute} is invalid: ${raw}`);
    return Number(raw);
}
function setViewIndex(view, attribute, value) {
    setOoxmlAttribute(view, ooxmlName('', attribute, ''), String(value));
}
// activeSheetId is stable across reordering, unlike activeTab and
// localSheetId. Resolve legacy zero-based input before positions change.
function retainCustomViewTargets(context, removed, replacement) {
    if (!context.model.customWorkbookViews.length) return;
    const targets = new Map(context.model.customWorkbookViews.map(view => {
        const index = view.activeSheet === removed ? replacement : view.activeSheet;
        return [view.guid.toUpperCase(), context.model.sheets[index].sheetId];
    }));
    bindCustomViewTargets(context.root, targets);
}
function bindCustomViewTargets(root, targets) {
    let changed = false;
    for (const container of childOoxmlElements(root, root.name.namespaceUri, 'customWorkbookViews')) {
        for (const view of childOoxmlElements(container, root.name.namespaceUri, 'customWorkbookView')) {
            const guid = getOoxmlAttribute(view, undefined, 'guid')?.toUpperCase();
            const sheetId = targets.get(guid);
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
export function writeXlsxCustomViewTargets(entries, workbook) {
    const targets = new Map(workbook.customWorkbookViews.map(view =>
        [view.guid.toUpperCase(), workbook.sheets[view.activeSheet].sheetId]));
    const document = readXlsxPartTree(entries, workbook.partPath);
    const root = document.children.find(node => node.kind === 'element');
    if (bindCustomViewTargets(root, targets)) writeXlsxPartTree(entries, workbook.partPath, document);
}
function adjustWorkbookViewsForInsert(context, position) {
    retainCustomViewTargets(context);
    for (const view of workbookViews(context)) {
        for (const attribute of ['activeTab', 'firstSheet']) {
            const value = viewIndex(view, attribute);
            if (value >= position)
                setViewIndex(view, attribute, value + 1);
        }
    }
}
function remapWorkbookViews(context, map) {
    retainCustomViewTargets(context);
    for (const view of workbookViews(context)) {
        for (const attribute of ['activeTab', 'firstSheet']) {
            setViewIndex(view, attribute, map(viewIndex(view, attribute)));
        }
    }
}
function remapActiveViewsAfterHide(context, hidden, replacement) {
    retainCustomViewTargets(context, hidden, replacement);
    for (const view of workbookViews(context)) {
        if (viewIndex(view, 'activeTab') === hidden)
            setViewIndex(view, 'activeTab', replacement);
        if (viewIndex(view, 'firstSheet') === hidden)
            setViewIndex(view, 'firstSheet', replacement);
    }
}
function adjustWorkbookViewsForDelete(context, deleted) {
    const remainingVisible = context.model.sheets.filter((sheet) => sheet.position !== deleted && sheet.state === 'visible');
    const replacementOriginal = remainingVisible[0]?.position ?? context.model.sheets.find(({ position }) => position !== deleted)?.position ?? 0;
    retainCustomViewTargets(context, deleted, replacementOriginal);
    const replacement = replacementOriginal > deleted ? replacementOriginal - 1 : replacementOriginal;
    for (const view of workbookViews(context)) {
        for (const attribute of ['activeTab', 'firstSheet']) {
            const value = viewIndex(view, attribute);
            setViewIndex(view, attribute, value === deleted ? replacement : value > deleted ? value - 1 : value);
        }
    }
}
function movedIndex(value, from, to) {
    if (value === from)
        return to;
    if (from < to && value > from && value <= to)
        return value - 1;
    if (to < from && value >= to && value < from)
        return value + 1;
    return value;
}
function writeWorkbook(entries, context) {
    writeXlsxPartTree(entries, context.partPath, context.document);
}
function relativeRelationshipTarget(sourcePart, targetPart) {
    const relative = path.posix.relative(path.posix.dirname(sourcePart), targetPart);
    if (!relative || relative.startsWith('/'))
        throw new Error(`Cannot create OPC relationship target from ${sourcePart} to ${targetPart}`);
    return relative;
}
function relationshipPartForSource(sourcePart) {
    return path.posix.join(path.posix.dirname(sourcePart), '_rels', `${path.posix.basename(sourcePart)}.rels`);
}
export function cloneXlsxPartGraph(entries, packageModel, sourceRoot, targetRoot, suffix) {
    const mapping = new Map([[sourceRoot, targetRoot]]);
    const changed = new Set();
    const overrides = {};
    const clone = (sourcePart) => {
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
            const upsert = relationshipSet.relationships.map((relationship) => {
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
    const allocateCloneTarget = (sourcePart) => {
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
export function deleteOwnedPartGraph(entries, packageModel, rootPart) {
    const reachable = new Set([rootPart]);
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
    const deleting = new Set([rootPart]);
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
function splitTargetSuffix(target) {
    const index = target.search(/[?#]/u);
    return index < 0 ? { partPath: target, suffix: '' } : { partPath: target.slice(0, index), suffix: target.slice(index) };
}
