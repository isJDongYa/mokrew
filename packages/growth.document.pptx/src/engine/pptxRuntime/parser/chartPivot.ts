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
import { readArchiveText, readOoxmlArchive } from '@mokrew/document/opc/opc/package';
import { parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, getOoxmlAttribute, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import type { ChartField } from '../ast/chartFields.js';

type Node={name:{namespaceUri:string;localName:string}};
type Link={id:string;type:string;resolvedTarget?:string;targetMode:string};
type Links={sourcePart:string;relationships:readonly Link[]};
const main=OOXML_NAMESPACE.spreadsheetml;
const rel=OOXML_NAMESPACE.relationshipAttributes;
const excel='http://schemas.microsoft.com/office/spreadsheetml/';
const x14=excel+'2009/9/main',x15=excel+'2010/11/main';
const children=(node:Node|undefined,key:string,ns:string=main):Node[]=>node?childOoxmlElements(node,ns,key):[];
const attr=(node:Node|undefined,key:string,ns=''):string|undefined=>getOoxmlAttribute(node,ns,key);
function extensions(owner:Node|undefined,uri:string,key:string,ns=x15) {
  return children(owner,'extLst').flatMap(list=>children(list,'ext'))
    .filter(e=>attr(e,'uri')?.toUpperCase()===uri).flatMap(e=>children(e,key,ns));
}

// MS-XLSX §2.3.3. A c15 pivot source binds through the workbook extension.
// A worksheet's PivotTable or a table with the same name is not a substitute.
// Cache connections are never opened; expose only the local ownership chain.
function resolvePivot(input:Uint8Array,reference:string) {
  const archive=readOoxmlArchive(input,{packIri:true});
  const pkg=parseOoxmlPackageModel(archive,{packIri:true});
  const sets=new Map((pkg.relationshipSets as readonly Links[]).map(set=>[set.sourcePart,set.relationships]));
  const links=(part:string,kind:string)=> (sets.get(part)??[]).filter(link=>link.type===rel+'/'+kind);
  function linked(origin:string,kind:string,id?:string) {
    if(origin!==''&&!id) return;
    const rows=links(origin,kind).filter(link=>!id||link.id===id);
    const link=rows[0];
    if(rows.length===1 && link?.targetMode==='Internal' && link.resolvedTarget && archive.has(link.resolvedTarget))
      return link.resolvedTarget;
  }
  function xml(path:string|undefined,key:string) {
    if(!path) return;
    const xml=parseOoxmlXml(readArchiveText(archive,path),path);
    return (childOoxmlElements(xml,main,key) as Node[])[0];
  }
  const workbook=linked('','officeDocument');
  const root=xml(workbook,'workbook');
  if(!workbook||!root) return;
  const refs=extensions(root,'{983426D0-5260-488C-9760-48F4B6AC55F4}','pivotTableReferences')
    .flatMap(list=>children(list,'pivotTableReference',x15));
  const caches=extensions(root,'{841E416B-1EF1-43B6-AB56-02D37102CBD5}','pivotCaches')
    .flatMap(list=>children(list,'pivotCache'));
  const name=reference.split('!').at(-1)?.trim();
  const matches=refs.flatMap(item=>{
    const part=linked(workbook,'pivotTable',attr(item,'id',rel));
    const table=xml(part,'pivotTableDefinition');
    if(!part||!table||!name||attr(table,'name')!==name) return [];
    if([...sets].some(([owner,links])=>owner!==workbook&&links.some(link=>link.resolvedTarget===part))) return [];
    const location=attr(children(table,'location')[0],'ref');
    if(!location || !/^A1(?::|$)/u.test(location)) return [];
    const cacheId=attr(table,'cacheId');
    const candidates=caches.filter(cache=>attr(cache,'cacheId')===cacheId);
    if(!cacheId||candidates.length!==1) return [];
    const cachePart=linked(workbook,'pivotCacheDefinition',attr(candidates[0],'id',rel));
    const cache=xml(cachePart,'pivotCacheDefinition');
    if(!cachePart||!cache||attr(children(cache,'cacheSource')[0],'type')!=='external'||
      !links(part,'pivotCacheDefinition').some(link=>link.resolvedTarget===cachePart)) return [];
    const meta=extensions(cache,'{725AE2AE-9491-48BE-B2B4-4EB974FC3084}','pivotCacheDefinition',x14)[0];
    const version=extensions(cache,'{ABF5C744-AB39-4B91-8756-CFA1BBC848D5}','pivotCacheIdVersion')[0];
    const values=extensions(table,'{44433962-1CF7-4059-B4EE-95C3D5FFCF73}','pivotTableData')[0];
    if(!meta||!version||!values||!attr(meta,'pivotCacheId')||attr(meta,'pivotCacheId')!==attr(values,'cacheId')) return [];
    const rowCount=Number(attr(values,'rowCount')),columnCount=Number(attr(values,'columnCount'));
    const rows=children(values,'pivotRow',x15);
    if(!Number.isSafeInteger(columnCount)||columnCount<1||rows.length!==rowCount||rowCount<1||
      Number(attr(children(table,'rowItems')[0],'count'))!==rowCount||
      Number(attr(children(table,'colItems')[0],'count'))!==columnCount||
      rows.some(row=>Number(attr(row,'count'))!==columnCount||children(row,'c',x15).length!==columnCount)) return [];
    return [Object.freeze({status:'resolved' as const,part,cachePart,cacheId,rowCount,columnCount})];
  });
  return matches.length===1?matches[0]:undefined;
}
export function bindChartPivotFields(fields:readonly ChartField[],input?:Uint8Array) {
  if(!fields.some(field=>field.name==='pivotSource')) return fields;
  return Object.freeze(fields.map(field=>{
    if(field.name!=='pivotSource') return field;
    let pivot: ReturnType<typeof resolvePivot> | undefined;
    if(input && field.reference) {
      try {pivot=resolvePivot(input,field.reference)} catch { /* Keep the original source and old-version cache. */ }
    }
    return Object.freeze({...field,pivot:pivot??Object.freeze({status:'unresolved' as const})});
  }));
}
