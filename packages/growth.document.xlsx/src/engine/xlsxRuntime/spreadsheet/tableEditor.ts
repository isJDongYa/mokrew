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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import type { WorksheetTable } from './table.js';
import { isList } from './array.js';
import type {
  OoxmlArchiveEntries, OoxmlPackageModel, OoxmlPackageRelationship, OoxmlXmlDocument, OoxmlXmlElement,
  XlsxCellRangeReference, XlsxCellReference,
} from '@mokrew/document/opc/ooxml/index';
import type { parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { diffXlsxPartState, readXlsxPackageGraph, readXlsxPartTree, snapshotXlsxPartState, writeXlsxPartTree, xlsxPartDrafts } from '../opc/partTrees.js';
import { requireUnusedConnection } from './dataSourceBindings.js';
import { deleteOwnedPartGraph } from './workbookEditor.js';
import { localQueryNode,localQueryTitle,validateLocalQueryUpdate } from './localQuery.js';
import { applyXlsxDefinedNameEdit } from './definedNameEditor.js';
import { ensureLocalQueryTableStyle } from './styleEditor.js';
import { localQueryNamespace, localSourceKind, localTextProperties, validateLocalQuery } from './localQuery.js';
import { editTableAlternative } from './cacheTableExtensions.js';
import { identifyXlsxTable } from './objectIdentity.js';
import * as path from 'node:path';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { formatXlsxCellReference, parseXlsxCellRangeReference } from './cellReference.js';
import { rewriteFormulaHost } from './formulaHosts.js';
import { xlsxStoredFormulaText } from './formulaLanguage.js';
import { inspectXlsxPackage } from './package.js';
import { rewriteTableNames, rewriteWorkbookTables } from './tableReferenceEditor.js';
import { parseXlsxWorkbookModel, validateXlsxDefinedName } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { xlsxWorksheetChildOrder } from './worksheetSchema.js';

type TableContext = ReturnType<typeof tableContext>;
type TableStyle = Partial<Omit<NonNullable<WorksheetTable['style']>, 'name'>> & {name?:string | null};
type RowSettings = Pick<WorksheetTable,'headerRowCount'|'totalsRowCount'|'totalsRowShown'>;
type Column = WorksheetTable['columns'][number];
type ColumnEdit = Pick<Column,'name'|'totalsRowFunction'|'totalsRowLabel'|'totalsRowFormula'|'calculatedColumnFormula'>;
type Formula = NonNullable<Column['calculatedColumnFormula']>;
type LocalQuery = Parameters<typeof validateLocalQuery>[0] & {connectionId?:number};
type TableDocument = {kind:'document';children:[OoxmlXmlElement]};
type QueryBinding = {tablePart:string;tableTree:TableDocument;columns:readonly ColumnEdit[];queryName?:string};
type QueryRelease = {part:string;connectionId:number;spec:string;range:string;confirmed?:boolean};
type TableEdit = Partial<RowSettings> & Parameters<typeof editTableAlternative>[1] & {
    kind?: string; sheetId:string; tableId?:string; name?:string; range?:string;
    autoFilter?:boolean; columns?: readonly unknown[]; style?:TableStyle | null;
    localQuery?:LocalQuery; queryRelease?:QueryRelease;
};
const styleFlags = ['showFirstColumn', 'showLastColumn', 'showRowStripes', 'showColumnStripes'] as const;

const TABLE_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml';
const TOTALS_ROW_FUNCTIONS = new Set([
    'none', 'sum', 'min', 'max', 'average', 'count', 'countNums', 'stdDev', 'var', 'custom',
]);

// Local queries have a native relationship graph and cached data. No provider
// string, external relationship, automatic refresh or source path is emitted.
export function addLocalQuery(entries: Map<string, Uint8Array>, input: LocalQuery, binding?: QueryBinding) {
    validateLocalQuery(input);
    const before = snapshotXlsxPartState(entries);
    const {parts:{workbook},profile} = inspectXlsxPackage(entries);
    const ns = profile.spreadsheetml;
    const directory = path.posix.dirname(workbook);
    const graph = readXlsxPackageGraph(entries);
    const drafts = xlsxPartDrafts(entries);
    const relationships = (source: string) => graph.relationshipSets.find(set=>set.sourcePart===source)?.relationships ?? [];
    const role = (name: string) => profile.documentRelationships+'/'+name;
    const connect = (source: string, part: string, kind: string) => updateOoxmlRelationships(entries, source, {upsert:[{
        id:allocateRelationshipId(relationships(source)), type:role(kind), targetMode:'Internal',
        target:path.posix.relative(path.posix.dirname(source),part),
    }]}, drafts);
    const links = relationships(workbook).filter(rel=>rel.type===role('connections'));
    const link = links[0];
    if (links.length>1 || link && (link.targetMode!=='Internal' || !entries.has(link.resolvedTarget)))
        throw new Error('工作簿连接关系无效。');
    const connectionPart = link?.resolvedTarget ?? path.posix.join(directory,'connections.xml');
    if (!link && entries.has(connectionPart)) throw new Error('已有未绑定的连接部件，不能覆盖。');
    const document = (name: string, attributes:Record<string,string|number|boolean|undefined>={}): TableDocument => {
        const root=ooxmlElement(ooxmlName('',name,ns),[
            {name:ooxmlName('','xmlns',OOXML_NAMESPACE.xmlns),value:ns},
        ]);
        for (const [key,value] of Object.entries(attributes))
            setOoxmlAttribute(root,ooxmlName('',key,''),String(value));
        return {kind:'document',children:[root]};
    };
    const child = (parent: OoxmlXmlElement | undefined,key: string,attrs:Record<string,string|number|boolean|undefined>={}) => {
        if (!parent) throw new Error('Missing XLSX query parent');
        const node=ooxmlElement(ooxmlName(parent.name.prefix,key,ns),Object.entries(attrs).map(
            ([name,value])=>({name:ooxmlName('',name,''),value:String(value)})));
        parent.children.push(node);
        return node;
    };
    const recipe = (node: OoxmlXmlElement | undefined) => {
        const ext=child(child(node,'extLst'),'ext',{uri:localQueryNamespace});
        ext.children.push(ooxmlElement(ooxmlName('mq','source',localQueryNamespace),[
            {name:ooxmlName('xmlns','mq',OOXML_NAMESPACE.xmlns),value:localQueryNamespace},
            {name:ooxmlName('','title',''),value:title},
            {name:ooxmlName('','spec',''),value:input.spec},
        ]));
    };
    const tree=link?readXlsxPartTree(entries,connectionPart):document('connections');
    const root=childOoxmlElements(tree,ns,'connections')[0];
    if (!root) throw new Error('找不到工作簿连接。');
    const existing=childOoxmlElements(root,ns,'connection');
    const ids=new Set(existing.map(node=>Number(getOoxmlAttribute(node,'','id'))));
    const names=new Set(existing.map(node=>getOoxmlAttribute(node,'','name')?.toLowerCase()));
    let id=1, title=input.name, suffix=1;
    const prefix=binding?'查询 - ':'';
    if(input.connectionId!==undefined){
        const selected=existing.find(node=>Number(getOoxmlAttribute(node,'','id'))===input.connectionId);
        if(!binding||!selected||!localQueryNode(selected)||getOoxmlAttribute(localQueryNode(selected),'','spec')!==input.spec
            ||['1','true'].includes(getOoxmlAttribute(selected,'','deleted')??''))
            throw Error('找不到可复用的本地查询连接。');
        requireUnusedConnection(entries,graph,inspectXlsxPackage(entries),input.connectionId);
        id=input.connectionId;
        title=localQueryTitle(selected)??getOoxmlAttribute(selected,'','name')??input.name;
    }else{
        while (ids.has(id)) id++;
        while (names.has((prefix+title).toLowerCase())) title=input.name.slice(0,240)+' ('+(++suffix)+')';
        const text=!binding&&localSourceKind(input.spec)==='text';
        const connection=child(root,'connection',{id,name:prefix+title,...(text?{type:6}:{}),
            refreshedVersion:2,background:0,refreshOnLoad:0,saveData:1,keepAlive:0,savePassword:0});
        if(text)connection.children.push(localTextProperties(connection.name.prefix,ns,input.spec));
        recipe(connection);
        writeXlsxPartTree(entries,connectionPart,tree);
    }
    const overrides={[connectionPart]:'application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml'};
    if (!link)connect(workbook,connectionPart,'connections');
    if (binding) {
        const {tablePart,tableTree,columns}=binding;
        const table=tableTree.children[0];
        setOoxmlAttribute(table,ooxmlName('','tableType',''),'queryTable');
        setOoxmlAttribute(table,ooxmlName('','connectionId',''),String(id));
        const queryPart=(n: number)=>path.posix.join(directory,'queryTables','queryTable'+n+'.xml');
        let k=1;
        while (entries.has(queryPart(k))) k++;
        const part=queryPart(k);
        const query=document('queryTable',{name:binding.queryName,connectionId:id,backgroundRefresh:0,refreshOnLoad:0,
            disableRefresh:0,autoFormatId:16,applyNumberFormats:0,applyBorderFormats:0,applyFontFormats:1,
            applyPatternFormats:1,applyAlignmentFormats:0,applyWidthHeightFormats:0});
        const host=query.children[0];
        const fields=child(child(host,'queryTableRefresh',{preserveSortFilterLayout:0,nextId:columns.length+1}),'queryTableFields',{count:columns.length});
        const tableColumns=firstOoxmlElement(table,ns,'tableColumns');
        if (!tableColumns) throw new Error('Missing XLSX tableColumns');
        const nodes=childOoxmlElements(tableColumns,ns,'tableColumn');
        columns.forEach(({name},i)=>{
            setOoxmlAttribute(itemAt(nodes, i),ooxmlName('','uniqueName',''),String(i+1));
            setOoxmlAttribute(itemAt(nodes, i),ooxmlName('','queryTableFieldId',''),String(i+1));
            child(fields,'queryTableField',{id:i+1,tableColumnId:i+1,name});
        });
        recipe(host);
        writeXlsxPartTree(entries,tablePart,tableTree);
        writeXlsxPartTree(entries,part,query);
        connect(tablePart,part,'queryTable');
        overrides[part]='application/vnd.openxmlformats-officedocument.spreadsheetml.queryTable+xml';
    }
    updateOoxmlContentTypes(entries,{overrides},drafts);
    return diffXlsxPartState(before,entries);
}

export function applyXlsxAddTableEdit(entries: Map<string, Uint8Array>, edit: TableEdit) {
    const before = snapshotXlsxPartState(entries);
    const context = tableContext(entries, edit.sheetId);
    const allTables = workbookTables(entries, context.workbook);
    if (edit.localQuery!==undefined) {
        validateLocalQuery(edit.localQuery);
        if (edit.localQuery.onlyConnection) throw new Error('单独保存连接不能同时创建查询表。');
        if (edit.name===undefined) {
            const used = new Set([...context.workbook.definedNames.map(item=>item.name),
                ...allTables.flatMap((t)=>[t.name,t.displayName])].map(name=>name.toLowerCase()));
            let stem=edit.localQuery.name.trim().replace(/[^\p{L}\p{N}_.]+/gu,'_');
            if (!/[\p{L}\p{N}]/u.test(stem)) stem='LocalQuery';
            // A1/R1C1 references, numeric prefixes and bare R or C are not legal names.
            try { validateXlsxDefinedName(stem); }
            catch { stem='_'+stem; }
            const characters=Array.from(stem);
            const fromTable=localSourceKind(edit.localQuery.spec)==='range' &&
                allTables.some((table)=>table.name.toLowerCase()===stem.toLowerCase());
            let n=fromTable?2:1,name=characters.slice(0,255).join('');
            while (used.has(name.toLowerCase())) {
                const suffix=(fromTable?'':'_')+(++n);
                name=characters.slice(0,255-suffix.length).join('')+suffix;
            }
            edit={...edit,name};
        }
    }
    validateTableName(edit.name, context.workbook);
    const tableName=edit.name;
    if (edit.range === undefined) throw new Error('XLSX table range is required');
    const range = parseXlsxCellRangeReference(edit.range);
    const width = range.end.column - range.start.column + 1;
    if (!isList(edit.columns) || edit.columns.length !== width)
        throw new Error(`XLSX table columns must contain exactly ${width} names`);
    const columns = normalizeTableColumns(edit.columns);
    if (new Set(columns.map(({ name }) => name.toLocaleLowerCase('und'))).size !== columns.length)
        throw new Error('XLSX table column names must be unique');
    const rowSettings = tableRowSettings(edit, range, {
        headerRowCount: 1, totalsRowCount: 0, totalsRowShown: false,
    });
    validateTableFilterRows(edit.autoFilter !== false, rowSettings);
    if (edit.localQuery!==undefined && (rowSettings.headerRowCount!==1 || rowSettings.totalsRowCount ||
            range.start.row===range.end.row || columns.some(column=>column.calculatedColumnFormula||!column.name.trim())))
        throw new Error('查询表需要一行有效标题和至少一行明细。');
    if (allTables.some(({ name, displayName }) => name.toLocaleLowerCase('und') === tableName.toLocaleLowerCase('und')
        || displayName.toLocaleLowerCase('und') === tableName.toLocaleLowerCase('und')))
        throw new Error(`Duplicate XLSX table name: ${edit.name}`);
    if (allTables.some((table) => table.partPath && tableRangeOverlaps(table, context.sheet, range)))
        throw new Error(`XLSX table range overlaps another table: ${edit.range}`);
    const numericId = Math.max(0, ...allTables.map(({ numericId }) => numericId)) + 1;
    const tablePart = allocateTablePart(entries, context.inspection.parts.workbook);
    const relationshipId = allocateRelationshipId(context.relationships);
    let queryName: string | undefined;
    if(edit.localQuery!==undefined){
        const taken=new Set(context.workbook.definedNames.filter(n=>n.scope.kind==='workbook'||n.scope.sheetId===edit.sheetId)
            .map(n=>n.name.toLowerCase()));
        let index=1;
        do queryName='ExternalData_'+(index++); while(taken.has(queryName.toLowerCase()));
        if(!edit.style)edit={...edit,style:{...optionalField('name', ensureLocalQueryTableStyle(entries)),showRowStripes:true}};
    }
    const tableTree = tableDocument(context, { ...edit, name:tableName, columns, ...rowSettings }, range, numericId);
    editTableAlternative(tableTree.children[0],edit);
    identifyXlsxTable(entries, tableTree.children[0]);
    if (edit.localQuery!==undefined) addLocalQuery(entries,edit.localQuery,{tablePart,tableTree,columns,...optionalField('queryName', queryName)});
    else writeXlsxPartTree(entries, tablePart, tableTree);
    updateOoxmlContentTypes(entries, { overrides: { [tablePart]: TABLE_CONTENT_TYPE } }, xlsxPartDrafts(entries));
    updateOoxmlRelationships(entries, context.sheet.partPath, { upsert: [{
        id: relationshipId,
        type: `${context.inspection.profile.documentRelationships}/table`,
        target: path.posix.relative(path.posix.dirname(context.sheet.partPath), tablePart),
        targetMode: 'Internal',
    }] }, xlsxPartDrafts(entries));
    const document = readXlsxPartTree(entries, context.sheet.partPath);
    const root = requiredWorksheetRoot(document, context);
    const container = ensureWorksheetChild(root, context.inspection.profile.spreadsheetml, 'tableParts');
    const relationshipPrefix = ensureNamespace(root, 'r', context.inspection.profile.relationshipAttributes);
    container.children.push(ooxmlElement(ooxmlName(container.name.prefix, 'tablePart', context.inspection.profile.spreadsheetml), [
        { name: ooxmlName(relationshipPrefix, 'id', context.inspection.profile.relationshipAttributes), value: relationshipId },
    ]));
    setOoxmlAttribute(container, ooxmlName('', 'count', ''), String(childOoxmlElements(container, context.inspection.profile.spreadsheetml, 'tablePart').length));
    writeXlsxPartTree(entries, context.sheet.partPath, document);
    if(queryName){
        const name=context.sheet.name;
        const sheet=/^[\p{L}_][\p{L}\p{N}_.]*$/u.test(name)&&!/^[a-z]{1,3}\d+$/iu.test(name)
            ?name:"'"+name.replaceAll("'","''")+"'";
        const absolute=(ref: XlsxCellReference)=>formatXlsxCellReference(ref).replace(/^([A-Z]+)(\d+)$/u,'$$$1$$$2');
        applyXlsxDefinedNameEdit(entries,{kind:'upsertDefinedName',name:queryName,scopeSheetId:edit.sheetId,hidden:true,
            formula:sheet+'!'+absolute(range.start)+':'+absolute(range.end)});
    }
    parseXlsxWorksheetModel(entries, edit.sheetId);
    return Object.freeze(diffXlsxPartState(before, entries));
}

// A bound local query is the sole exception to the table relationship
// guard. Check ownership in both directions before dropping its two parts.
function releaseLocalQuery(entries: Map<string, Uint8Array>,context: TableContext,graph: OoxmlPackageModel,table: WorksheetTable,release: QueryRelease) {
    const {part,connectionId,spec}=release, {inspection,sheet,workbook}=context;
    const {spreadsheetml:ns,documentRelationships:role}=inspection.profile;
    const links=(source: string)=>graph.relationshipSets.find(item=>item.sourcePart===source)?.relationships??[];
    const incoming=(target: string)=>graph.relationshipSets.flatMap(set=>set.relationships.filter(r=>
        r.targetMode==='Internal'&&r.resolvedTarget.split(/[?#]/u)[0]===target));
    const outgoing=links(table.partPath);
    if(release.confirmed!==true||table.range!==release.range||table.connectionId!==connectionId
        ||outgoing.length!==1||itemAt(outgoing, 0).type!==role+'/queryTable'||itemAt(outgoing, 0).resolvedTarget!==part
        ||links(part).length||incoming(part).length!==1||incoming(table.partPath).length!==1
        ||table.columns.some((column)=>column.xmlColumn||column.calculatedColumnFormula))
        throw Error('查询输出有关联部件或已更改，无法移除。');
    const query=firstOoxmlElement(readXlsxPartTree(entries,part),ns,'queryTable');
    const connections=links(inspection.parts.workbook).filter(r=>r.type===role+'/connections'&&r.targetMode==='Internal');
    if(connections.length!==1)throw Error('查询连接关系已变更。');
    const path=itemAt(connections, 0).resolvedTarget;
    const tree=readXlsxPartTree(entries,path);
    const connectionRoot=firstOoxmlElement(tree,ns,'connections');
    if (!connectionRoot) throw new Error('Missing XLSX connectionRoot');
    const records=childOoxmlElements(connectionRoot,ns,'connection');
    const connection=records.find(c=>Number(getOoxmlAttribute(c,'','id'))===connectionId);
    const recipe=connection&&localQueryNode(connection);
    const current=recipe&&getOoxmlAttribute(recipe,'','spec');
    if(!localSourceKind(current)||!localSourceKind(spec)||!query||Number(getOoxmlAttribute(query,'','connectionId'))!==connectionId
        ||current!==getOoxmlAttribute(localQueryNode(query),'','spec'))
        throw Error('查询连接与结果表的来源不一致。');
    rewriteWorkbookTables(entries,workbook,sheet,table,parseXlsxCellRangeReference(table.range),()=>()=>{
        throw Error('其他公式仍引用此查询表。');
    });
    if(current!==spec){
        validateLocalQueryUpdate(current,spec);
        if (!recipe) throw new Error('Missing XLSX query recipe');
        setOoxmlAttribute(recipe,ooxmlName('','spec',''),spec);
        writeXlsxPartTree(entries,path,tree);
    }
}
// Named, local worksheet caches follow their source table through a rename.
// On conversion the grid is retained, so freeze the binding to the data
// and its headers. Neither operation should rewrite external cache sources.
function updateTablePivotSources(entries: Map<string, Uint8Array>, context: TableContext, table: WorksheetTable, name: string | undefined, release = false) {
    const { workbook, sheet, inspection:{profile} } = context;
    const ns = profile.spreadsheetml;
    for (const cache of workbook.pivotCaches) {
        const source = cache.source;
        if (source?.definedName?.toLowerCase() !== table.name.toLowerCase() ||
            source.reference || source.sheetName && source.sheetName !== sheet.name) continue;
        const document = readXlsxPartTree(entries,cache.partPath);
        const root = firstOoxmlElement(document,ns,'pivotCacheDefinition');
        if (!root) throw new Error('Missing XLSX pivot root');
        const owner = firstOoxmlElement(root,ns,'cacheSource');
        const node = owner && firstOoxmlElement(owner,ns,'worksheetSource');
        if (!node || getOoxmlAttribute(node,profile.documentRelationships,'id') !== undefined ||
            getOoxmlAttribute(owner,'','connectionId') !== undefined) continue;
        if (release || name === undefined && table.headerRowCount !== 1)
            throw new Error('此表仍是数据透视表的数据源，无法安全移除。');
        setOoxmlAttribute(node,ooxmlName('','name',''),name);
        if (name === undefined) {
            const range = parseXlsxCellRangeReference(table.range);
            setOoxmlAttribute(node,ooxmlName('','sheet',''),sheet.name);
            setOoxmlAttribute(node,ooxmlName('','ref',''),tableFilterReference(range,table));
        }
        writeXlsxPartTree(entries,cache.partPath,document);
    }
}
export function applyXlsxDeleteTableEdit(entries: Map<string, Uint8Array>, edit: TableEdit) {
    const before = snapshotXlsxPartState(entries);
    const context = tableContext(entries, edit.sheetId);
    const model = parseXlsxWorksheetModel(entries, edit.sheetId);
    const release=edit.queryRelease;
    const table = release!==undefined
        ?model.tables.find(t=>t.connectionId===release?.connectionId&&t.range===release?.range)
        :model.tables.find(({ id }) => id === edit.tableId);
    if (!table)
        throw new Error(`XLSX table was not found: ${edit.tableId}`);
    const graph=readXlsxPackageGraph(entries);
    const outgoing = graph.relationshipSets.find(item=>item.sourcePart===table.partPath);
    updateTablePivotSources(entries,context,table,undefined,release!==undefined);
    if(release!==undefined)releaseLocalQuery(entries,context,graph,table,release);
    else if (outgoing?.relationships.length || table.columns.some((column)=>column.xmlColumn))
        throw new Error('Cannot delete a table with XML bindings or dependent relationships');
    const document = readXlsxPartTree(entries, context.sheet.partPath);
    const root = requiredWorksheetRoot(document, context);
    const container = firstOoxmlElement(root, context.inspection.profile.spreadsheetml, 'tableParts');
    if (!container) throw new Error('Missing XLSX table parts');
    const element = childOoxmlElements(container, context.inspection.profile.spreadsheetml, 'tablePart')
        .find((candidate) => getOoxmlAttribute(candidate, context.inspection.profile.relationshipAttributes, 'id') === table.relationshipId);
    if (!element)
        throw new Error(`XLSX tablePart reference is missing: ${table.id}`);
    container.children.splice(container.children.indexOf(element), 1);
    const remaining = childOoxmlElements(container, context.inspection.profile.spreadsheetml, 'tablePart');
    if (remaining.length === 0)
        root.children.splice(root.children.indexOf(container), 1);
    else
        setOoxmlAttribute(container, ooxmlName('', 'count', ''), String(remaining.length));
    writeXlsxPartTree(entries, context.sheet.partPath, document);
    updateOoxmlRelationships(entries, context.sheet.partPath, { removeIds: [table.relationshipId] }, xlsxPartDrafts(entries));
    if(release!==undefined)deleteOwnedPartGraph(entries,graph,table.partPath);
    else entries.delete(table.partPath);
    updateOoxmlContentTypes(entries, { overrides: { [table.partPath]: null,...(release?{[release.part]:null}:{}) }, cleanupOrphans: true }, xlsxPartDrafts(entries));
    if(release!==undefined)requireUnusedConnection(entries,readXlsxPackageGraph(entries),inspectXlsxPackage(entries),release.connectionId);
    parseXlsxWorksheetModel(entries, edit.sheetId);
    return Object.freeze(diffXlsxPartState(before, entries));
}

export function applyXlsxUpdateTableEdit(entries: Map<string, Uint8Array>, edit: TableEdit, alignToGrid = false) {
    const before = snapshotXlsxPartState(entries);
    const context = tableContext(entries, edit.sheetId);
    const tables = workbookTables(entries, context.workbook);
    const table = tables.find(({ id }: { id: string }) => id === edit.tableId);
    if (!table || !table.id.startsWith(`${context.sheet.id}:table:`))
        throw new Error(`XLSX table was not found: ${edit.tableId}`);
    if ((['name', 'range', 'columns', 'headerRowCount', 'totalsRowCount', 'totalsRowShown', 'autoFilter', 'style'] as const)
        .every((field) => edit[field] === undefined)) {
        if (edit.altText===undefined && edit.altTextSummary===undefined)
            throw new TypeError('XLSX table update must contain at least one change');
        const document = readXlsxPartTree(entries, table.partPath);
        editTableAlternative(requiredTableRoot(document,context,table.partPath),edit);
        writeXlsxPartTree(entries,table.partPath,document);
        parseXlsxWorksheetModel(entries,edit.sheetId);
        return Object.freeze(diffXlsxPartState(before,entries));
    }

    const name = edit.name ?? table.name;
    if (edit.name!==undefined) validateTableName(name,context.workbook);
    const range = parseXlsxCellRangeReference(edit.range ?? table.range);
    const width = range.end.column - range.start.column + 1;
    // Structured resize keeps a retained column at its original grid coordinate.
    // Direct table updates can still relocate a logical table as a whole.
    const shift = alignToGrid ? range.start.column - parseXlsxCellRangeReference(table.range).start.column : 0;
    const retained = shift ? Array.from({length:width}, (_,i)=>table.columns[i+shift]) : table.columns;
    const columns = edit.columns === undefined
        ? table.columns.map((column) => ({ ...column }))
        : normalizeTableColumns(edit.columns, retained);
    if (!isList(columns) || columns.length !== width)
        throw new Error(`XLSX table columns must contain exactly ${width} names`);
    if (new Set(columns.map(({ name: column }) => column.toLocaleLowerCase('und'))).size !== columns.length)
        throw new Error('XLSX table column names must be unique');
    const rowSettings = tableRowSettings(edit, range, table);
    validateTableFilterRows(edit.autoFilter ?? table.autoFilter, rowSettings);
    if (tables.some((candidate) => candidate.id !== table.id
        && (candidate.name.toLocaleLowerCase('und') === name.toLocaleLowerCase('und')
            || candidate.displayName.toLocaleLowerCase('und') === name.toLocaleLowerCase('und'))))
        throw new Error(`Duplicate XLSX table name: ${name}`);
    if (tables.some((candidate) => candidate.id !== table.id
        && candidate.partPath && tableRangeOverlaps(candidate, context.sheet, range)))
        throw new Error(`XLSX table range overlaps another table: ${range.reference}`);
    validateTableStyleEdit(edit.style);
    if (edit.autoFilter !== undefined && typeof edit.autoFilter !== 'boolean')
        throw new TypeError('XLSX table autoFilter must be boolean');

    const removed=(index: number)=>index<shift || index>=shift+width;
    if (table.columns.some((column,i: number)=>removed(i) && (column.xmlColumn || column.queryTableFieldId!==undefined)))
        throw new Error('Cannot remove a bound XML or query table column by resizing the table');
    if (edit.autoFilter!==false && table.filter?.columns.some((item)=>removed(item.columnId)))
        throw new Error('Cannot remove an active filter column by resizing the table');
    if (shift && retained.some((old,i: number)=>old && old.name!==itemAt(columns, i).name))
        throw new Error('调整表格范围时不能同时更改保留列的名称。');
    if (name !== table.name) updateTablePivotSources(entries,context,table,name);
    const renamed = !shift && rewriteTableNames(entries,context.workbook,context.sheet,table,name,columns);
    const document = readXlsxPartTree(entries, table.partPath);
    const root = requiredTableRoot(document, context, table.partPath);
    if (edit.name!==undefined) {
        setOoxmlAttribute(root, ooxmlName('', 'name', ''), name);
        setOoxmlAttribute(root, ooxmlName('', 'displayName', ''), name);
    }
    setOoxmlAttribute(root, ooxmlName('', 'ref', ''), range.reference);
    updateTableRows(root, rowSettings);
    if (edit.columns !== undefined || renamed)
        updateTableColumns(root, context.inspection.profile.spreadsheetml, columns, shift);
    updateTableAutoFilter(root, context.inspection.profile.spreadsheetml, edit.autoFilter, tableFilterReference(range, rowSettings));
    updateTableStyle(root, context.inspection.profile.spreadsheetml, edit.style);
    editTableAlternative(root,edit);
    writeXlsxPartTree(entries, table.partPath, document);
    parseXlsxWorksheetModel(entries, edit.sheetId);
    return Object.freeze(diffXlsxPartState(before, entries));
}

function tableContext(entries: OoxmlArchiveEntries, sheetId: string) {
    if (!sheetId) throw new TypeError('XLSX table sheetId must not be empty');
    const inspection = inspectXlsxPackage(entries);
    const workbook = parseXlsxWorkbookModel(entries);
    const sheet = workbook.sheets.find(({ id }: { id: string }) => id === sheetId);
    if (!sheet || sheet.kind !== 'worksheet')
        throw new Error(`XLSX editable worksheet was not found: ${sheetId}`);
    const relationships = readXlsxPackageGraph(entries).relationshipSets
        .find(({ sourcePart }) => sourcePart === sheet.partPath)?.relationships ?? [];
    return { inspection, workbook, sheet, relationships };
}
function workbookTables(entries: OoxmlArchiveEntries, workbook: ReturnType<typeof parseXlsxWorkbookModel>) {
    return workbook.sheets.flatMap((sheet) => sheet.kind === 'worksheet'
        ? parseXlsxWorksheetModel(entries, sheet.id).tables : []);
}
function tableDocument(context: TableContext, edit: RowSettings & {columns:readonly ColumnEdit[];name:string;style?:TableStyle|null;autoFilter?:boolean}, range: XlsxCellRangeReference, numericId: number):TableDocument {
    const namespaceUri = context.inspection.profile.spreadsheetml;
    const root = ooxmlElement(ooxmlName('', 'table', namespaceUri), [
        { name: ooxmlName('', 'xmlns', OOXML_NAMESPACE.xmlns), value: namespaceUri },
        { name: ooxmlName('', 'id', ''), value: String(numericId) },
        { name: ooxmlName('', 'name', ''), value: edit.name },
        { name: ooxmlName('', 'displayName', ''), value: edit.name },
        { name: ooxmlName('', 'ref', ''), value: range.reference },
        { name: ooxmlName('', 'headerRowCount', ''), value: String(edit.headerRowCount) },
        { name: ooxmlName('', 'totalsRowCount', ''), value: String(edit.totalsRowCount) },
        { name: ooxmlName('', 'totalsRowShown', ''), value: edit.totalsRowShown ? '1' : '0' },
    ]);
    if (edit.autoFilter !== false)
        root.children.push(ooxmlElement(ooxmlName('', 'autoFilter', namespaceUri), [{ name: ooxmlName('', 'ref', ''), value: tableFilterReference(range, edit) }]));
    root.children.push(ooxmlElement(ooxmlName('', 'tableColumns', namespaceUri), [
        { name: ooxmlName('', 'count', ''), value: String(edit.columns.length) },
    ], edit.columns.map((column, index: number) => serializeTableColumn(namespaceUri, column, index + 1))));
    if (edit.style) {
        root.children.push(ooxmlElement(ooxmlName('', 'tableStyleInfo', namespaceUri), [
            ...(edit.style.name ? [{ name: ooxmlName('', 'name', ''), value: edit.style.name }] : []),
            { name: ooxmlName('', 'showFirstColumn', ''), value: edit.style.showFirstColumn ? '1' : '0' },
            { name: ooxmlName('', 'showLastColumn', ''), value: edit.style.showLastColumn ? '1' : '0' },
            { name: ooxmlName('', 'showRowStripes', ''), value: edit.style.showRowStripes ? '1' : '0' },
            { name: ooxmlName('', 'showColumnStripes', ''), value: edit.style.showColumnStripes ? '1' : '0' },
        ]));
    }
    return { kind: 'document', children: [root] };
}
function serializeTableColumn(namespaceUri: string, column: ColumnEdit, id: number) {
    const element = ooxmlElement(ooxmlName('', 'tableColumn', namespaceUri), [
        { name: ooxmlName('', 'id', ''), value: String(id) },
        { name: ooxmlName('', 'name', ''), value: column.name },
        { name: ooxmlName('', 'totalsRowFunction', ''), value: column.totalsRowFunction },
        ...(column.totalsRowLabel !== undefined
            ? [{ name: ooxmlName('', 'totalsRowLabel', ''), value: column.totalsRowLabel }] : []),
    ]);
    if (column.calculatedColumnFormula)
        element.children.push(tableFormulaElement('', namespaceUri, 'calculatedColumnFormula', column.calculatedColumnFormula));
    if (column.totalsRowFormula)
        element.children.push(tableFormulaElement('', namespaceUri, 'totalsRowFormula', column.totalsRowFormula));
    return element;
}
function tableRangeOverlaps(table: WorksheetTable, sheet: TableContext['sheet'], range: XlsxCellRangeReference) {
    if (!table.id.startsWith(`${sheet.id}:table:`)) return false;
    const existing = parseXlsxCellRangeReference(table.range);
    return range.start.row <= existing.end.row && range.end.row >= existing.start.row
        && range.start.column <= existing.end.column && range.end.column >= existing.start.column;
}
function requiredTableRoot(document: OoxmlXmlDocument, context: TableContext, partPath: string) {
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== context.inspection.profile.spreadsheetml || root.name.localName !== 'table')
        throw new Error(`XLSX table root is invalid: ${partPath}`);
    return root;
}
function updateTableColumns(root: OoxmlXmlElement, namespaceUri: string, columns: readonly ColumnEdit[], shift: number) {
    const container = firstOoxmlElement(root, namespaceUri, 'tableColumns');
    if (!container)
        throw new Error('XLSX tableColumns is missing');
    const existing = childOoxmlElements(container, namespaceUri, 'tableColumn');
    const usedIds = new Set(existing.map((element) => Number(getOoxmlAttribute(element, undefined, 'id')))
        .filter((value) => Number.isSafeInteger(value) && value > 0));
    if (shift) {
        const filter=firstOoxmlElement(root, namespaceUri, 'autoFilter');
        if (filter) for (const field of childOoxmlElements(filter, namespaceUri, 'filterColumn')) {
            const index=Number(getOoxmlAttribute(field,undefined,'colId'))-shift;
            if (!Number.isInteger(index)||index<0||index>=columns.length)throw new Error('无法保留列筛选条件。');
            setOoxmlAttribute(field,ooxmlName('','colId',''),String(index));
        }
        // Reuse entire source XML nodes, including extension data. An added
        // column gets an unused id even if another column was just removed.
        let nextId=Math.max(0,...usedIds)+1;
        const result=columns.map((column,i: number)=>{
            const prior=existing[i+shift];
            if(prior)return prior;
            const node=serializeTableColumn(namespaceUri,column,nextId++);
            node.name=ooxmlName(root.name.prefix,'tableColumn',namespaceUri);
            return node;
        });
        const insertion=container.children.indexOf(itemAt(existing, 0));
        const prior=new Set(existing);
        container.children=container.children.filter(child=>child.kind!=='element'||!prior.has(child));
        container.children.splice(insertion,0,...result);
        setOoxmlAttribute(container,ooxmlName('','count',''),String(columns.length));
        return;
    }
    for (let index = 0; index < Math.min(existing.length, columns.length); index += 1)
        updateTableColumn(existing[index], namespaceUri, itemAt(columns, index));
    for (let index = existing.length - 1; index >= columns.length; index -= 1)
        container.children.splice(container.children.indexOf(itemAt(existing, index)), 1);
    let nextId = Math.max(0, ...usedIds) + 1;
    for (let index = existing.length; index < columns.length; index += 1) {
        while (usedIds.has(nextId)) nextId += 1;
        const element = serializeTableColumn(namespaceUri, itemAt(columns, index), nextId);
        element.name = ooxmlName(root.name.prefix, 'tableColumn', namespaceUri);
        const lastColumn = childOoxmlElements(container, namespaceUri, 'tableColumn').at(-1);
        const insertion = lastColumn ? container.children.indexOf(lastColumn) + 1 : 0;
        container.children.splice(insertion, 0, element);
        usedIds.add(nextId);
        nextId += 1;
    }
    setOoxmlAttribute(container, ooxmlName('', 'count', ''), String(columns.length));
}
function updateTableColumn(element: OoxmlXmlElement | undefined, namespaceUri: string, column: ColumnEdit) {
    if (!element) throw new Error('Missing XLSX table column');
    setOoxmlAttribute(element, ooxmlName('', 'name', ''), column.name);
    setOoxmlAttribute(element, ooxmlName('', 'totalsRowFunction', ''), column.totalsRowFunction);
    setOoxmlAttribute(element, ooxmlName('', 'totalsRowLabel', ''), column.totalsRowLabel);
    updateTableFormula(element, namespaceUri, 'calculatedColumnFormula', column.calculatedColumnFormula);
    updateTableFormula(element, namespaceUri, 'totalsRowFormula', column.totalsRowFormula);
}
function updateTableFormula(column: OoxmlXmlElement, namespaceUri: string, localName: string, formula: Formula | undefined) {
    let element = firstOoxmlElement(column, namespaceUri, localName);
    if (!formula) {
        if (element) column.children.splice(column.children.indexOf(element), 1);
        return;
    }
    if (!element) {
        element = tableFormulaElement(column.name.prefix, namespaceUri, localName, formula);
        const order = localName === 'calculatedColumnFormula' ? 0 : 1;
        const insertion = column.children.findIndex((node) => node.kind === 'element'
            && tableColumnChildOrder(node.name.localName) > order);
        column.children.splice(insertion < 0 ? column.children.length : insertion, 0, element);
        return;
    }
    const array = getOoxmlAttribute(element, undefined, 'array');
    if ((array==='true' || array==='1') !== !!formula.array)
        setOoxmlAttribute(element, ooxmlName('', 'array', ''), formula.array ? '1' : '0');
    if (element.children.some(node=>node.kind==='text'||node.kind==='cdata'))
        rewriteFormulaHost(element,()=>formula.text);
    else element.children.push({kind:'text',value:formula.text});
}
function tableFormulaElement(prefix: string, namespaceUri: string, localName: string, formula: Formula) {
    return ooxmlElement(ooxmlName(prefix, localName, namespaceUri), [
        { name: ooxmlName('', 'array', ''), value: formula.array ? '1' : '0' },
    ], [{ kind: 'text', value: formula.text }]);
}
function tableColumnChildOrder(localName: string) {
    return ({ calculatedColumnFormula: 0, totalsRowFormula: 1, xmlColumnPr: 2, extLst: 3 })[localName]
        ?? Number.MAX_SAFE_INTEGER;
}
function tableFilterReference(range: XlsxCellRangeReference, settings: RowSettings) {
    if (!settings.totalsRowCount) return range.reference;
    return range.startCell + ':' + formatXlsxCellReference({
        row: range.end.row - settings.totalsRowCount, column: range.end.column,
    });
}
function updateTableAutoFilter(root: OoxmlXmlElement, namespaceUri: string, requested: boolean | undefined, range: string) {
    let element = firstOoxmlElement(root, namespaceUri, 'autoFilter');
    if (requested === false && element) {
        root.children.splice(root.children.indexOf(element), 1);
        return;
    }
    if (requested === true && !element) {
        element = ooxmlElement(ooxmlName(root.name.prefix, 'autoFilter', namespaceUri));
        const columns = firstOoxmlElement(root, namespaceUri, 'tableColumns');
        const first = firstOoxmlElement(root, namespaceUri, 'sortState') ?? columns;
        const insertion = first ? root.children.indexOf(first) : root.children.length;
        root.children.splice(insertion, 0, element);
    }
    if (element)
        setOoxmlAttribute(element, ooxmlName('', 'ref', ''), range);
}
function tableRowSettings(edit: Partial<RowSettings>, range: XlsxCellRangeReference, current: RowSettings) {
    const headerRowCount = edit.headerRowCount ?? current.headerRowCount;
    const totalsRowCount = edit.totalsRowCount
        ?? (edit.totalsRowShown === true && current.totalsRowCount === 0 ? 1 : current.totalsRowCount);
    const totalsRowShown = edit.totalsRowShown ?? (edit.totalsRowCount !== undefined
        ? edit.totalsRowCount > 0 : current.totalsRowShown);
    for (const [field, value] of Object.entries({ headerRowCount, totalsRowCount })) {
        if (!Number.isSafeInteger(value) || value < 0)
            throw new TypeError(`XLSX table ${field} must be a non-negative safe integer`);
    }
    if (typeof totalsRowShown !== 'boolean')
        throw new TypeError('XLSX table totalsRowShown must be boolean');
    const height = range.end.row - range.start.row + 1;
    if (headerRowCount + totalsRowCount > height)
        throw new RangeError(`XLSX table row count exceeds its ${height}-row range`);
    return { headerRowCount, totalsRowCount, totalsRowShown };
}
function updateTableRows(root: OoxmlXmlElement, settings: RowSettings) {
    setOoxmlAttribute(root, ooxmlName('', 'headerRowCount', ''), String(settings.headerRowCount));
    setOoxmlAttribute(root, ooxmlName('', 'totalsRowCount', ''), String(settings.totalsRowCount));
    setOoxmlAttribute(root, ooxmlName('', 'totalsRowShown', ''), settings.totalsRowShown ? '1' : '0');
}
function validateTableFilterRows(autoFilter: boolean, settings: RowSettings) {
    if (autoFilter && settings.headerRowCount === 0)
        throw new Error('XLSX table filter buttons require a header row');
}
function normalizeTableColumns(values: readonly unknown[], current: readonly (Column | undefined)[] = []) {
    return values.map((value, index: number) => normalizeTableColumn(value, current[index]));
}
function normalizeTableColumn(value: unknown, current: Column | undefined):ColumnEdit {
    const column = typeof value === 'string' ? { name: value } : value;
    if (!column || typeof column !== 'object' || isList(column))
        throw new TypeError('XLSX table column must be a name or column object');
    const name='name' in column ? column.name : undefined;
    validateColumnName(name);
    const totalsRowFunction = ('totalsRowFunction' in column ? column.totalsRowFunction : undefined) ?? current?.totalsRowFunction ?? 'none';
    if (typeof totalsRowFunction !== 'string' || !TOTALS_ROW_FUNCTIONS.has(totalsRowFunction))
        throw new TypeError(`XLSX table totalsRowFunction is invalid: ${totalsRowFunction}`);
    const totalsRowLabel = nullableColumnText(column, current, 'totalsRowLabel');
    const calculatedColumnFormula = normalizedTableFormula(column, current, 'calculatedColumnFormula');
    const totalsRowFormula = normalizedTableFormula(column, current, 'totalsRowFormula');
    if (totalsRowFormula && totalsRowFunction !== 'custom')
        throw new Error('XLSX table totals row formula requires totalsRowFunction custom');
    if (totalsRowFunction === 'custom' && !totalsRowFormula)
        throw new Error('XLSX table custom totalsRowFunction requires a totals row formula');
    return {
        name,
        totalsRowFunction,
        ...(totalsRowLabel !== undefined ? { totalsRowLabel } : {}),
        ...(calculatedColumnFormula ? { calculatedColumnFormula } : {}),
        ...(totalsRowFormula ? { totalsRowFormula } : {}),
    };
}
function nullableColumnText(column: object, current: Column | undefined, field: 'totalsRowLabel') {
    if (!(field in column))
        return current?.[field];
    const value = 'totalsRowLabel' in column ? column.totalsRowLabel : undefined;
    if (value === null)
        return undefined;
    if (typeof value !== 'string' || value.length > 32_767)
        throw new TypeError(`XLSX table column ${field} must be a string or null`);
    return value;
}
function normalizedTableFormula(column: object, current: Column | undefined, field: 'calculatedColumnFormula'|'totalsRowFormula') {
    if (!(field in column))
        return current?.[field] ? { ...current[field] } : undefined;
    const formula = field==='totalsRowFormula'
        ? 'totalsRowFormula' in column && column.totalsRowFormula
        : 'calculatedColumnFormula' in column && column.calculatedColumnFormula;
    const array = formula && typeof formula==='object' && 'array' in formula ? formula.array : undefined;
    if (formula === null)
        return undefined;
    if (!formula || typeof formula !== 'object' || isList(formula)
        || !('text' in formula) || typeof formula.text !== 'string'
        || (array !== undefined && typeof array !== 'boolean'))
        throw new TypeError(`XLSX table column ${field} must be a formula object or null`);
    const text = formula.text === current?.[field]?.text ? formula.text : xlsxStoredFormulaText(formula.text);
    return { text, array: array === true };
}
function validateTableStyleEdit(style: TableStyle | null | undefined) {
    if (style === undefined || style === null)
        return;
    if (!style || typeof style !== 'object' || isList(style))
        throw new TypeError('XLSX table style must be an object or null');
    if (style.name !== undefined && style.name !== null
        && (typeof style.name !== 'string' || !style.name || style.name.length > 255))
        throw new TypeError('XLSX table style name must contain 1 to 255 characters or be null');
    for (const field of styleFlags) {
        if (style[field] !== undefined && typeof style[field] !== 'boolean')
            throw new TypeError(`XLSX table style ${field} must be boolean`);
    }
}
function updateTableStyle(root: OoxmlXmlElement, namespaceUri: string, style: TableStyle | null | undefined) {
    if (style === undefined)
        return;
    let element = firstOoxmlElement(root, namespaceUri, 'tableStyleInfo');
    if (style === null) {
        if (element) root.children.splice(root.children.indexOf(element), 1);
        return;
    }
    if (!element) {
        element = ooxmlElement(ooxmlName(root.name.prefix, 'tableStyleInfo', namespaceUri));
        const extension = firstOoxmlElement(root, namespaceUri, 'extLst');
        const insertion = extension ? root.children.indexOf(extension) : root.children.length;
        root.children.splice(insertion, 0, element);
    }
    if (style.name !== undefined)
        setOoxmlAttribute(element, ooxmlName('', 'name', ''), style.name === null ? undefined : style.name);
    for (const field of styleFlags) {
        if (style[field] !== undefined)
            setOoxmlAttribute(element, ooxmlName('', field, ''), style[field] ? '1' : '0');
    }
}
function validateTableName(value: string | undefined, workbook: TableContext['workbook']):asserts value is string {
    if (typeof value!=='string') throw new TypeError('XLSX table name must be a string');
    validateXlsxDefinedName(value);
    if (workbook.definedNames.some((item)=>item.scope.kind==='workbook' && item.name.toLowerCase()===value.toLowerCase()))
        throw new Error('XLSX table name conflicts with a defined name: '+value);
}
function validateColumnName(value: unknown):asserts value is string {
    if (typeof value !== 'string' || !value || value.length > 255)
        throw new TypeError('XLSX table column name must contain 1 to 255 characters');
}
function allocateTablePart(entries: OoxmlArchiveEntries, workbookPart: string) {
    const directory = path.posix.join(path.posix.dirname(workbookPart), 'tables');
    let index = 1;
    while (entries.has(path.posix.join(directory, `table${index}.xml`))) index += 1;
    return path.posix.join(directory, `table${index}.xml`);
}
function allocateRelationshipId(relationships: readonly OoxmlPackageRelationship[]): string {
    const used = new Set(relationships.map(({ id }) => id));
    let index = 1;
    while (used.has(`rIdMokrewTable${index}`)) index += 1;
    return `rIdMokrewTable${index}`;
}
function requiredWorksheetRoot(document: ReturnType<typeof parseOoxmlXml>, context: TableContext): OoxmlXmlElement {
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== context.inspection.profile.spreadsheetml || root.name.localName !== 'worksheet')
        throw new Error(`XLSX worksheet root is invalid: ${context.sheet.partPath}`);
    return root;
}
function ensureWorksheetChild(root: OoxmlXmlElement, namespaceUri: string, localName: 'legacyDrawing' | 'tableParts'): OoxmlXmlElement {
    const existing = firstOoxmlElement(root, namespaceUri, localName);
    if (existing) return existing;
    const element = ooxmlElement(ooxmlName(root.name.prefix, localName, namespaceUri));
    const order = requireWorksheetChildOrder(localName);
    const insertion = root.children.findIndex((node) => node.kind === 'element' && node.name.namespaceUri === namespaceUri
        && (xlsxWorksheetChildOrder(node.name.localName) ?? Number.MAX_SAFE_INTEGER) > order);
    root.children.splice(insertion < 0 ? root.children.length : insertion, 0, element);
    return element;
}
function ensureNamespace(root: OoxmlXmlElement, preferred: string, namespaceUri: string): string {
    const existing = root.attributes.find(({ name, value }) => name.namespaceUri === OOXML_NAMESPACE.xmlns && value === namespaceUri);
    if (existing) return existing.name.localName;
    let prefix = preferred;
    let suffix = 2;
    while (root.attributes.some(({ name }) => name.namespaceUri === OOXML_NAMESPACE.xmlns && name.localName === prefix))
        prefix = `${preferred}${suffix++}`;
    root.attributes.push({ name: ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), value: namespaceUri });
    return prefix;
}
