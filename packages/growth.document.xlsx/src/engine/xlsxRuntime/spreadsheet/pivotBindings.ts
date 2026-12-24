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
import type { OoxmlContentTypesModel } from '@mokrew/document/opc/ooxml/index';
import { isDeepStrictEqual } from 'node:util';
import {validatePivotContent} from './pivotContentModel.js';
import { inspectXlsxPartTree } from '../opc/partTrees.js';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { sheetRange } from '@mokrew/document/sheet-layout';
import { validateVersionLinks } from './pivotVersionSettings.js';
import { validateFieldLinks } from './pivotFieldExtensions.js';
import { validateXlsxTimelineBindings } from './timelineBindings.js';
import { validateXlsxSlicerBindings } from './slicerBindings.js';
import { workbookPivotGroups, validateWorkbookPivotGroups } from './pivotWorkbookExtensions.js';
import { xlsxTimelineCacheDeclarations } from './pivotLinkedParts.js';
import type { XmlElement as Element } from './xmlMappedFields.js';

type Link = {id:string; type:string; targetMode:string; resolvedTarget:string};
type Graph = {contentTypes:OoxmlContentTypesModel; relationshipSets:readonly {sourcePart:string; relationships:readonly Link[]}[]};
type Inspection = {
    profile:{spreadsheetml:string; documentRelationships:string; relationshipAttributes:string};
    parts:{workbook:string; sheets:readonly {partPath:string; kind:string; name:string; relationshipId:string}[]};
};
type Cache = {
    dynamicSource?:import('./pivotDynamicSource.js').PivotDynamicSource;
    partPath:string; cacheId?:number; extensionCacheId?:number; timelineData?:boolean; relationshipId:string; recordCount?:number; saveData:boolean;
    fields:readonly {databaseField:boolean; sharedItems:readonly unknown[];
        group?:{parent?:number; base?:number; members:readonly number[]; items:readonly unknown[]}}[];
    records?:{partPath:string; rows:readonly (readonly unknown[])[]};
    source:{kind:string; connectionId?:number; sheetName?:string; definedName?:string; reference?:string; relationshipId?:string};
};
type Table = {
    partPath:string; name:string; cacheId:number; sourcePart:string; relationshipId:string; location?:{reference:string};
    fields:readonly {items:readonly {cacheIndex?:number}[]}[];
    rowAxis:{fields:readonly (number | undefined)[]}; columnAxis:{fields:readonly (number | undefined)[]};
    dataFields:readonly {field:number;legacyField?:number}[]; pageFields:readonly {field?:number; selected?:number}[];
};
type Workbook = {
    definedNames:readonly {name:string}[];
    advancedData:{pivotCacheDefinitions:readonly Cache[]; pivotTables:readonly Table[];
      pivotLinks?:{timelines:readonly {references:readonly {name:string}[]}[]}};
};
type Entries = ReadonlyMap<string,Uint8Array>;
const officeRole = /^(?:http:\/\/purl\.oclc\.org\/ooxml\/officeDocument|http:\/\/schemas\.openxmlformats\.org\/officeDocument\/2006)\/relationships\/(.+)$/u;
const roles = ['pivotTable','pivotCacheDefinition','pivotCacheRecords'];
const content = new Map(roles.map(role=>['application/vnd.openxmlformats-officedocument.spreadsheetml.'+role+'+xml',role]));
const kids = (node:Element,key:string) => childOoxmlElements(node,node.name.namespaceUri,key);
const attr = (node:Element,key:string,ns='') => getOoxmlAttribute(node,ns,key);
function root(entries:Entries,path:string):Element {
    const node=inspectXlsxPartTree(entries,path).children.find(item => item.kind === 'element');
    return node ?? invalid(path,'missing root');
}
function invalid(path:string,reason:string):never {
    throw new Error('XLSX pivot binding '+path+': '+reason);
}
function range(path:string,ref?:string) {
    const result=sheetRange(ref??'');
    if (!result || result.sheet || ref?.startsWith('=')) invalid(path,'invalid range '+ref);
}
function checkIndex(path:string,label:string,index:number | undefined,total:number) {
    if (index===undefined || !Number.isInteger(index) || index<0 || index>=total)
        invalid(path,label+' index '+index+' outside '+total+' entries');
}

// P1 §§12.3.11–13. Bind by relationship owner and ID, never by filenames or
// relationship array offsets. Several reports can have the same cache.
export function validateXlsxPivotBindings(entries:Entries, graph:Graph, inspection:Inspection, workbook:Workbook,
    boundTables:ReadonlyMap<string,{owner:string}>) {
    const {profile,parts}=inspection;
    const {pivotCacheDefinitions:caches,pivotTables:tables}=workbook.advancedData;
    const sheets=parts.sheets.filter(sheet=>sheet.kind==='worksheet');
    const byPath=new Map<string,string>();
    for (const path of entries.keys()) {
        const role=content.get(ooxmlContentTypeForPart(graph.contentTypes,path)??'');
        if (role) byPath.set(path,role);
    }
    const privateReports=new Set(tables.filter(t=>t.sourcePart===parts.workbook).map(t=>t.partPath));
    const links=new Map<string,Link[]>();
    for (const {sourcePart,relationships} of graph.relationshipSets) {
        const owner=byPath.get(sourcePart);
        for (const link of relationships) {
            if(link.targetMode==='Internal' && privateReports.has(link.resolvedTarget) &&
                (sourcePart!==parts.workbook || link.type!==profile.documentRelationships+'/pivotTable'))
                invalid(sourcePart,'non-worksheet PivotTable may only be referenced by the workbook');
            const role=officeRole.exec(link.type)?.[1];
            if (!role) continue;
            if (owner && !(owner==='pivotTable' && role==='pivotCacheDefinition') &&
                !(owner==='pivotCacheDefinition' && role==='pivotCacheRecords'))
                invalid(sourcePart,'unexpected outgoing relationship '+link.id);
            if (!roles.includes(role)) continue;
            if (link.type!==profile.documentRelationships+'/'+role || link.targetMode!=='Internal' ||
                !entries.has(link.resolvedTarget) || byPath.get(link.resolvedTarget)!==role)
                invalid(sourcePart,'bad '+role+' target, namespace or content type at '+link.id);
            if (role==='pivotTable' ? sourcePart!==parts.workbook && !sheets.some(sheet=>sheet.partPath===sourcePart) :
                role==='pivotCacheDefinition' ? sourcePart!==parts.workbook && owner!=='pivotTable' : owner!=='pivotCacheDefinition')
                invalid(sourcePart,'unexpected '+role+' owner at '+link.id);
            const list=links.get(sourcePart)??[];
            list.push(link);
            links.set(sourcePart,list);
        }
    }

    const main=root(entries,parts.workbook);
    const groups=kids(main,'pivotCaches');
    if (groups.length>1 || (groups.length && !kids(itemAt(groups, 0),'pivotCache').length))
        invalid(parts.workbook,'expected one nonempty pivotCaches group');
    const extended=workbookPivotGroups(main,profile,parts.workbook);
    const declarations=[...groups.flatMap(group=>kids(group,'pivotCache')),...extended.olap,...extended.external];
    const timeline=xlsxTimelineCacheDeclarations(main,profile.spreadsheetml);
    const ids=new Map<number,Cache>(), byRel=new Map(caches.map(cache=>[cache.relationshipId,cache]));
    const claimed=new Set<string>(), timelineOnly=new Set<string>();
    for (const node of [...declarations,...timeline]) {
        const rel=attr(node,'id',profile.relationshipAttributes);
        const cache=rel && byRel.get(rel);
        const id=Number(attr(node,'cacheId'));
        if (!cache || cache.cacheId!==id || ids.has(id) || claimed.has(cache.partPath))
            invalid(parts.workbook,'missing or duplicate cacheId '+id+' / '+rel);
        ids.set(id,cache);
        claimed.add(cache.partPath);
        if (timeline.includes(node)) timelineOnly.add(cache.partPath);
    }
    if (ids.size!==caches.length) invalid(parts.workbook,'unbound pivotCacheDefinition relationship');
    const workbookLinks=graph.relationshipSets.find(item=>item.sourcePart===parts.workbook)?.relationships??[];
    const features=validateWorkbookPivotGroups(entries,profile,parts.workbook,workbookLinks,extended,caches,tables,timelineOnly);
    const used=new Set<string>();
    const fieldCounts=new Map<string,number>();
    for (const table of tables) {
        const path=table.partPath;
        if (claimed.has(path)) invalid(path,'multiple worksheet relationships');
        claimed.add(path);
        const cache=ids.get(table.cacheId), references=links.get(path)??[];
        if (!cache || references.length!==1 || itemAt(references, 0).resolvedTarget!==cache.partPath)
            invalid(path,'cacheId '+table.cacheId+' and pivotCacheDefinition relationship disagree');
        used.add(cache.partPath);
        validateTable(table,cache);
        fieldCounts.set(path,cache.fields.length);
    }
    const names=new Set(workbook.definedNames.map(item=>item.name.toUpperCase()));
    if (caches.some(cache=>cache.source.definedName)) {
        for (const path of boundTables.keys()) {
            const table=root(entries,path);
            for (const key of ['displayName','name']) {
                const name=attr(table,key);
                if (name) names.add(name.toUpperCase());
            }
        }
    }
    const reportOwners=new Map<string,Cache>();
    for (const cache of caches) {
        if (cache.records && !timelineOnly.has(cache.partPath))
            reportOwners.set(cache.records.partPath,cache);
    }
    for (const cache of caches) {
        const path=cache.partPath, definition=root(entries,path);
        if (!used.has(path) && !timelineOnly.has(path) && (cache.extensionCacheId===undefined || !features.olapCaches.has(cache.extensionCacheId))) invalid(path,'cache has no pivot table');
        fieldCounts.set(path,cache.fields.length);
        const sources=kids(definition,'cacheSource');
        if (sources.length!==1 || kids(definition,'cacheFields').length!==1)
            invalid(path,'expected one cacheSource and one cacheFields group');
        for (const field of cache.fields) {
            if (!field.group) continue;
            const {base,parent,items,members}=field.group;
            if (base!==undefined) checkIndex(path,'group base',base,cache.fields.length);
            if (parent!==undefined) checkIndex(path,'group parent',parent,cache.fields.length);
            for (const member of members) checkIndex(path,'group item',member,items.length);
        }
        const source=cache.source;
        if (source.kind==='worksheet') {
            const input=kids(itemAt(sources, 0),'worksheetSource');
            const extended=cache.dynamicSource;
            const ownFormula=extended?.host==='cacheSource'&&extended.kind==='formula';
            if (input.length!==(ownFormula?0:1)) invalid(path,'expected one worksheetSource');
            const rid=source.relationshipId;
            const sheet=sheets.find(item=>rid ? item.relationshipId===rid : item.name.toUpperCase()===source.sheetName?.toUpperCase());
            if ((rid || source.sheetName) && (!sheet || (source.sheetName && source.sheetName.toUpperCase()!==sheet.name.toUpperCase())))
                invalid(path,'unknown source worksheet '+(source.sheetName??rid));
            if (source.definedName && !names.has(source.definedName.toUpperCase())) invalid(path,'unknown source name '+source.definedName);
            if (source.reference) range(path,source.reference);
            if(extended?.kind==='anchor'&&sheet?.kind!=='worksheet') invalid(path,'anchor requires a worksheet');
            if ((!extended||extended.kind==='empty')&&!source.definedName&&(!sheet||!source.reference)) invalid(path,'missing worksheet range or name');
        } else if (!['external','consolidation','scenario'].includes(source.kind)) invalid(path,'unknown cache source '+source.kind);
        const id=attr(definition,'id',profile.relationshipAttributes), targets=links.get(path)??[];
        if (targets.length>1 || id!==targets[0]?.id || cache.records?.partPath!==targets[0]?.resolvedTarget)
            invalid(path,'records relationship does not match r:id '+id);
        if (cache.records) {
            if(!timelineOnly.has(path)||!fieldCounts.has(cache.records.partPath))
                fieldCounts.set(cache.records.partPath,cache.fields.length);
            claimed.add(cache.records.partPath);
            validateRecords(cache,cache.records,timelineOnly.has(path) ? reportOwners.get(cache.records.partPath) : undefined);
        } else if (cache.saveData && cache.recordCount) invalid(path,'missing saved pivot records');
    }
    for (const path of byPath.keys()) if (!claimed.has(path)) invalid(path,'unreferenced pivot part');
    validateFieldLinks(caches,tables,path=>root(entries,path),features.olapConnections);
    validateVersionLinks(tables,caches,{
        timelines:workbook.advancedData.pivotLinks?.timelines??[],
        connections:()=>{
            const link=workbookLinks.find(r=>r.type===profile.documentRelationships+'/connections'&&r.targetMode==='Internal');
            return link&&root(entries,link.resolvedTarget);
        },
        tableNames:()=>{
            const names=new Set<string>();
            for(const path of boundTables.keys()){
                const node=root(entries,path);
                for(const k of ['displayName','name']){
                    const value=attr(node,k);
                    if(value)names.add(value.toUpperCase());
                }
            }
            return names;
        },
    });
    validateXlsxSlicerBindings(entries, graph, inspection, workbook.advancedData, boundTables,features);
    validateXlsxTimelineBindings(entries, graph, inspection, workbook.advancedData, timelineOnly);
    // Preserve the more specific binding diagnostics for shared cache records.
    for(const [path,count] of fieldCounts)validatePivotContent(root(entries,path),path,count);
}

function validateTable(table:Table,cache:Cache) {
    const path=table.partPath, total=cache.fields.length;
    range(path,table.location?.reference);
    if (table.fields.length && table.fields.length!==total) invalid(path,'pivotFields and cacheFields counts differ');
    for (const field of [...table.rowAxis.fields,...table.columnAxis.fields]) {
        if (field!==-2) checkIndex(path,'axis field',field,total);
    }
    for (const data of table.dataFields) {
        checkIndex(path,'data field',data.field,total);
        if(data.legacyField!==undefined)checkIndex(path,'fallback data field',data.legacyField,total);
    }
    for (const page of table.pageFields) checkIndex(path,'page field',page.field,total);
    for (const [index,field] of table.fields.entries()) {
        const source=itemAt(cache.fields, index);
        const size=source.group?.items.length || source.sharedItems.length;
        for (const item of field.items) if (item.cacheIndex!==undefined)
            checkIndex(path,'field '+index+' item',item.cacheIndex,size);
    }
}

function validateRecords(cache:Cache,records:NonNullable<Cache['records']>,report?:Cache) {
    const path=records.partPath, total=cache.fields.length;
    if (cache.recordCount!==undefined && cache.recordCount!==records.rows.length)
        invalid(path,'recordCount disagrees with stored records');
    if (!cache.saveData && records.rows.length) invalid(path,'records present with saveData=false');
    // Application-created calculated/group columns can be omitted at the end.
    // A timeline may share the report's wider records with empty trailing slots.
    const minimum=cache.fields.reduce((last,field,i)=>field.databaseField?i+1:last,0);
    for (const [index,row] of records.rows.entries()) {
        if (!row.length || row.length<minimum || (row.length>total &&
            (row.length!==report?.fields.length || row.slice(total).some(value=>value!==null))))
            invalid(path,'record '+(index+1)+' has '+row.length+' columns for '+total+' fields');
        if (report && row.length>total && !isDeepStrictEqual(row,report.records?.rows[index]))
            invalid(path,'timeline and report have different shared items at record '+(index+1));
    }
}
