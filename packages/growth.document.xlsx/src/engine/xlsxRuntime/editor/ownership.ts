import { SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { sheetRange } from '@mokrew/document/sheet-layout';
import type { XlsxPackageSource } from '../ast/packageSource.js';

import { xlsxOwnership } from '../ast/contract.js';

type Command = {kind:string;range?:string;direction?:string;sheetId?:string;beforeRow?:number;beforeColumn?:number;startRow?:number;startColumn?:number};
type PivotSource = {id:string;partPath:string;source?:{sheetName?:string;reference?:string;definedName?:string}};
type Pivot = {id:string;partPath:string;sourcePart?:string;location?:{reference?:string}};
type Model = {workbook?:{advancedData?:{pivotCacheDefinitions?:readonly PivotSource[];pivotTables?:readonly Pivot[]}};source:XlsxPackageSource;worksheets:ReadonlyMap<string,{partPath:string;name?:string;opaqueSource?:boolean;tables?:readonly {name?:string;range?:string}[]}>};
type Attribute = {name:{namespaceUri:string;localName:string};value:string};
type Binding = {namespace:string;host:string;range:string};
const bindings = new WeakMap<object,readonly Binding[]>();
function foreignBindings(tree:object) {
  let known=bindings.get(tree);
  if(known) return known;
  const result:Binding[]=[];
  visitOoxmlElements(tree,(node:{name:Attribute['name'];attributes:Attribute[]})=>{
    for(const attr of node.attributes){
      const namespace=attr.name.namespaceUri || node.name.namespaceUri;
      if(!namespace || (SUPPORTED_XLSX_NAMESPACES as ReadonlySet<string>).has(namespace) ||
          !/^(?:ref|range|cell|sqref|address|targetCell)$/iu.test(attr.name.localName)) continue;
      for(const range of attr.value.split(/\s+/u)) {
        if(range && range.length<=256)
          result.push({namespace,host:node.name.localName,range});
      }
    }
  });
  known=Object.freeze(result);
  bindings.set(tree,known);
  return known;
}

export function assertXlsxOwnership(ast:Model,command:Command) {
  const conflicts: string[] = [];
  const inspect = (object:object, prefix:string) => {
    for (const key of xlsxOwnership.readOnly) {
      if (!prefix && key==='sourceSha256' && ['workbook.importDelimitedSheet','workbook.refreshLinkedWorkbook','workbook.replaceLinkedWorkbook'].includes(command.kind)) continue;
      if (Object.hasOwn(object,key)) conflicts.push(prefix+key);
    }
  };
  inspect(command,'');
  for (const key of ['style','anchor','colors','drawing','content','formula','image','rule','protection','theme','media']) {
    const value = (command as Record<string,unknown>)[key];
    if (value && typeof value === 'object') inspect(value,key+'.');
  }
  const unsupported = command.kind === 'sheet.setTypedCell' ? ['value']
    : command.kind === 'sheet.setCell' ? ['content'] : command.kind === 'sheet.setRange' ? ['value','content','formula'] : [];
  for (const key of unsupported) if (Object.hasOwn(command,key)) conflicts.push(key);
  if(conflicts.length) throw Object.assign(new Error('Conflicting XLSX representations · '+conflicts.join(', ')),
    {code:'XLSX_OWNERSHIP_CONFLICT',fields:conflicts});
  if (!command.sheetId || !/^sheet\.(insert|delete|move)(Rows|Columns|Cells)$/u.test(command.kind)) return;
  const model=ast.worksheets.get(command.sheetId);
  if(!model) return;
  if(model.opaqueSource) throw Object.assign(new Error('Cannot modify unreadable XLSX grid'),{code:'XLSX_OPAQUE_SHEET',partPath:model.partPath});
  const startRow=command.beforeRow ?? command.startRow ?? 1;
  const startColumn=command.beforeColumn ?? command.startColumn ?? 1;
  const shifted=command.range&&/^sheet\.(?:insert|delete)Cells$/u.test(command.kind)?sheetRange(command.range):undefined;
  const independent=(area:NonNullable<ReturnType<typeof sheetRange>>)=>{
    if(command.kind.startsWith('sheet.move'))return false;
    if(shifted){
      if(command.direction==='right'||command.direction==='left')return area.end.column<shifted.start.column||
        area.end.row<shifted.start.row||area.start.row>shifted.end.row;
      if(command.direction==='up'||command.direction==='down')return area.end.row<shifted.start.row||
        area.end.column<shifted.start.column||area.start.column>shifted.end.column;
    }
    return area.end.row<startRow||area.end.column<startColumn;
  };
  const guard = (object:{id:string;partPath:string},binding?:string) => {
    const area=binding && sheetRange(binding.replaceAll('$',''));
    if (area && independent(area)) return;
    throw Object.assign(new Error('无法安全移动数据透视表绑定 · '+object.id),{code:'XLSX_BOUND_OBJECT',
      objectId:object.id,partPath:object.partPath,range:binding});
  };
  const data=ast.workbook?.advancedData;
  for(const cache of data?.pivotCacheDefinitions??[]){
    const source=cache.source;
    if(source?.sheetName && source.sheetName===model.name) guard(cache,source.reference);
    const table=source?.definedName && model.tables?.find(t=>t.name===source.definedName);
    if (table) guard(cache,table.range);
  }
  for(const pivot of data?.pivotTables??[]) if(pivot.sourcePart===model.partPath) guard(pivot,pivot.location?.reference);
  const part=ast.source.xmlParts.get(model.partPath);
  if(!part) return;
  for(const binding of foreignBindings(part.tree)) {
    const area=sheetRange(binding.range.replaceAll('$',''));
    if(area && independent(area))continue;
    throw Object.assign(new Error('Cannot relocate an unknown XLSX reference · '+binding.host+' · '+binding.range),
      {code:'XLSX_OPAQUE_REFERENCE',partPath:model.partPath,binding:{...binding}});
  }
}
