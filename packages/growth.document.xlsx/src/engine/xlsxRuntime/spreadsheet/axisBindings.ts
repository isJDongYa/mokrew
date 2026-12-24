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
import { rewritePivotInput, type PivotDynamicSource } from './pivotDynamicSource.js';
import { rewriteXlsxFormulaGridReferences } from './formulaReferences.js';
import { firstOoxmlElement, getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
import { MAX_XLSX_ROW, MAX_XLSX_COLUMN, parseXlsxCellRangeReference } from './cellReference.js';
import { transformXlsxGridCoordinate, transformXlsxCellRange } from './referenceTransform.js';

type AxisEdit = {axis:'row'|'column'; mutation:'insert'|'delete'|'move'; start:number; count:number; before?:number; overwrite?:boolean;
  orthogonal?:{first:number;last:number}};
type Binding = {id:string;partPath:string;cacheId?:number};
type Cache = Binding & {dynamicSource?:PivotDynamicSource;source?:{sheetName?:string;reference?:string;definedName?:string;relationshipId?:string}};
type Report = Binding & {sourcePart:string;cachePartPath?:string;location?:{reference?:string}};
type Catalog = {pivotTables:readonly Report[];pivotCacheDefinitions:readonly Cache[];
  pivotLinks?:{charts?:readonly unknown[];slicers?:readonly unknown[];timelines?:readonly unknown[]}};
type Sheet = {name:string;partPath:string;tables:readonly {name:string;range:string}[]};

// A bound object keeps the same dimensions and the original ordering of all
// its rows and columns. Comparing endpoints alone misses interior reorders.
export function translatedAxisRange(reference:string,edit:AxisEdit):string|undefined {
  const {start,end}=parseXlsxCellRangeReference(reference.replaceAll('$',''));
  const {axis,orthogonal:band}=edit;
  const cross=axis==='row'?'column':'row';
  if (band && (end[cross]<band.first || start[cross]>band.last)) return reference;
  const first=start[axis],last=end[axis];
  if (edit.overwrite && edit.before!==undefined && first<edit.before+edit.count && last>=edit.before &&
      !(first>=edit.start && last<edit.start+edit.count)) return;
  const at=transformXlsxGridCoordinate(first,edit);
  if (at===undefined) return;
  const delta=at-first;
  if (last+delta>(axis==='row'?MAX_XLSX_ROW:MAX_XLSX_COLUMN)) return;
  for (const cut of [edit.start,edit.start+edit.count,edit.before]) {
    if (cut!==undefined && first<cut && cut<=last && transformXlsxGridCoordinate(cut,edit)!==cut+delta) return;
  }
  if (!delta) return reference;
  if (band && (start[cross]<band.first || end[cross]>band.last)) return;
  return transformXlsxCellRange(reference,edit)?.reference;
}

// A source belongs to the cache, not to any individual report. Keep the
// stored rows as one snapshot until refresh. Resizing the output itself or
// splitting a field must still abort the whole structural command.
export function rewriteXlsxAxisPivots(entries:Map<string,Uint8Array>,data:Catalog,model:Sheet,edit:AxisEdit,ns:string) {
  const links=data.pivotLinks;
  const hasLinks=!!(links?.charts?.length || links?.slicers?.length || links?.timelines?.length);
  function relocate(owner:Binding,cache:Cache|undefined,range:string|undefined,source:boolean,named=false) {
    const reject=()=>Object.assign(new Error('无法安全移动数据透视表绑定 · '+owner.id),{
      code:'XLSX_BOUND_OBJECT',objectId:owner.id,partPath:owner.partPath,range});
    if (!range) throw reject();
    const wholeRows=source&&edit.axis==='row'&&!edit.orthogonal&&!edit.overwrite&&edit.mutation!=='move';
    const {start,end}=parseXlsxCellRangeReference(range.replaceAll('$',''));
    if(wholeRows&&edit.mutation==='delete'&&edit.start<=start.row&&edit.start+edit.count>start.row)throw reject();
    const resized=wholeRows&&edit.start>start.row&&edit.start<=end.row;
    const shifted=wholeRows?transformXlsxCellRange(range,edit)?.reference:translatedAxisRange(range,edit);
    if (shifted===range) return;
    if (!shifted || !cache) throw reject();
    if(wholeRows){
      const next=parseXlsxCellRangeReference(shifted);
      if(next.end.row>MAX_XLSX_ROW||next.end.row<=next.start.row)throw reject();
    }else if(hasLinks || data.pivotTables.filter(table=>table.cachePartPath
      ? table.cachePartPath===cache.partPath : table.cacheId===cache.cacheId).length!==1)throw reject();
    if (named&&!resized) return;
    const tree=readXlsxPartTree(entries,owner.partPath);
    const root=firstOoxmlElement(tree,ns,source?'pivotCacheDefinition':'pivotTableDefinition');
    const parent=source && root ? firstOoxmlElement(root,ns,'cacheSource') : root;
    const binding=parent && firstOoxmlElement(parent,ns,source?'worksheetSource':'location');
    if(!root||!binding)throw reject();
    const literal=getOoxmlAttribute(binding,undefined,'ref');
    if((!named||literal!==undefined)&&literal!==range)throw reject();
    // A worksheetSource with a relationship ID points outside this workbook.
    if (source && binding.attributes.some((attr:{name:{localName:string;namespaceUri:string}})=>
      attr.name.localName==='id' && attr.name.namespaceUri)) return;
    if(resized)setOoxmlAttribute(root,ooxmlName('','invalid',''),'1');
    if(literal!==undefined)setOoxmlAttribute(binding,ooxmlName('','ref',''),shifted);
    writeXlsxPartTree(entries,owner.partPath,tree);
  }
  for (const cache of data.pivotCacheDefinitions) {
    const src=cache.source;
    if(src?.relationshipId)continue;
    if(cache.dynamicSource)rewritePivotInput(entries,cache.partPath,cache.dynamicSource,formula=>
      rewriteXlsxFormulaGridReferences(formula,edit,{targetSheetName:model.name,
        transformUnqualified:src?.sheetName?.toLowerCase()===model.name.toLowerCase()}));
    const table=src?.definedName && model.tables.find(t=>t.name.toLowerCase()===src.definedName?.toLowerCase());
    if (table) relocate(cache,cache,table.range,true,true);
    else if (src?.sheetName?.toLowerCase()===model.name.toLowerCase()) relocate(cache,cache,src.reference,true);
  }
  for (const report of data.pivotTables) if (report.sourcePart===model.partPath) {
    const cache=data.pivotCacheDefinitions.find(c=>report.cachePartPath
      ? report.cachePartPath===c.partPath : report.cacheId===c.cacheId);
    relocate(report,cache,report.location?.reference,false);
  }
}
