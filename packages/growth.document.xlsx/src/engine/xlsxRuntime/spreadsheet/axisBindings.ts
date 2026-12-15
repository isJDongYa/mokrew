import { firstOoxmlElement, getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
import { MAX_XLSX_ROW, MAX_XLSX_COLUMN, parseXlsxCellRangeReference } from './cellReference.js';
import { transformXlsxGridCoordinate, transformXlsxCellRange } from './referenceTransform.js';

type AxisEdit = {axis:'row'|'column'; mutation:'insert'|'delete'|'move'; start:number; count:number; before?:number; overwrite?:boolean;
  orthogonal?:{first:number;last:number}};
type Binding = {id:string;partPath:string;cacheId?:number};
type Cache = Binding & {source?:{sheetName?:string;reference?:string;definedName?:string}};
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

// Only direct, single-consumer worksheet caches can move without rebuilding
// the report. A partial shift, shared cache or linked consumer is atomic.
export function rewriteXlsxAxisPivots(entries:Map<string,Uint8Array>,data:Catalog,model:Sheet,edit:AxisEdit,ns:string) {
  const links=data.pivotLinks;
  const hasLinks=!!(links?.charts?.length || links?.slicers?.length || links?.timelines?.length);
  function relocate(owner:Binding,cache:Cache|undefined,range:string|undefined,source:boolean,named=false) {
    const reject=()=>Object.assign(new Error('无法安全移动数据透视表绑定 · '+owner.id),{
      code:'XLSX_BOUND_OBJECT',objectId:owner.id,partPath:owner.partPath,range});
    if (!range) throw reject();
    const shifted=translatedAxisRange(range,edit);
    if (shifted===range) return;
    if (!shifted || !cache || hasLinks || data.pivotTables.filter(table=>table.cachePartPath
      ? table.cachePartPath===cache.partPath : table.cacheId===cache.cacheId).length!==1) throw reject();
    if (named) return; // The named table carries its own range.
    const tree=readXlsxPartTree(entries,owner.partPath);
    const root=firstOoxmlElement(tree,ns,source?'pivotCacheDefinition':'pivotTableDefinition');
    const parent=source && root ? firstOoxmlElement(root,ns,'cacheSource') : root;
    const binding=parent && firstOoxmlElement(parent,ns,source?'worksheetSource':'location');
    if (!binding || getOoxmlAttribute(binding,undefined,'ref')!==range) throw reject();
    // A worksheetSource with a relationship ID points outside this workbook.
    if (source && binding.attributes.some((attr:{name:{localName:string;namespaceUri:string}})=>
      attr.name.localName==='id' && attr.name.namespaceUri)) return;
    setOoxmlAttribute(binding,ooxmlName('','ref',''),shifted);
    writeXlsxPartTree(entries,owner.partPath,tree);
  }
  for (const cache of data.pivotCacheDefinitions) {
    const src=cache.source;
    const table=src?.definedName && model.tables.find(t=>t.name===src.definedName);
    if (table) relocate(cache,cache,table.range,true,true);
    else if (src?.sheetName?.toLowerCase()===model.name.toLowerCase()) relocate(cache,cache,src.reference,true);
  }
  for (const report of data.pivotTables) if (report.sourcePart===model.partPath) {
    const cache=data.pivotCacheDefinitions.find(c=>report.cachePartPath
      ? report.cachePartPath===c.partPath : report.cacheId===c.cacheId);
    relocate(report,cache,report.location?.reference,false);
  }
}
