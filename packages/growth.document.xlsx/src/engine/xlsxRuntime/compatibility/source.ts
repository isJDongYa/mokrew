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
import { formatXlsxCellReference, parseXlsxCellRangeReference } from '../spreadsheet/cellReference.js';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import type { XmlElement as Element } from '../spreadsheet/xmlMappedFields.js';
import { cellImageNamespace } from './displayImages.js';
import { firstOoxmlElement, getOoxmlAttribute, childOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectXlsxPartTree } from '../opc/partTrees.js';

type Graph = {relationshipSets: readonly {sourcePart:string;
  relationships:readonly {type:string;targetMode:string;resolvedTarget:string}[]}[]};
const ns = 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties';
const relationship = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties';

// Limit compatibility projections to workbooks with matching extended properties. Never follow
// an external reference to infer the producer of a workbook.
function hasMappedXmlSource(entries: ReadonlyMap<string,Uint8Array>, graph: Graph): boolean {
  const part = graph.relationshipSets.find(set => !set.sourcePart)?.relationships
    .find(link => link.type === relationship && link.targetMode === 'Internal')?.resolvedTarget;
  if (!part || !entries.has(part)) return false;
  const properties = firstOoxmlElement(inspectXlsxPartTree(entries,part),ns,'Properties');
  if (!properties) return false;
  const value = firstOoxmlElement(properties,ns,'Application')?.children;
  return value?.length === 1 && value[0]?.kind === 'text' && /^WPS (?:表格|Spreadsheets)$/iu.test(value[0].value);
}

export function permitsLowercaseMapId(conformance:string,entries:ReadonlyMap<string,Uint8Array>,graph:Graph) {
  return conformance==='transitional' && hasMappedXmlSource(entries,graph);
}

// A surviving catalog without the dynamic-array section is only a clue.
// A real range change or local blocker is required at the affected cell.
export function lostDynamicSection(catalog:{types:readonly {name:string}[]}|undefined,application?:string) {
  return !!catalog && !catalog.types.some(type=>type.name==='XLDAPR') && /^WPS(?:\s|$)/iu.test(application ?? '');
}
export function restoreDynamicBinding(cell:{formula?:{kind:string};cellMetadataIndex?:number},
  blocked:boolean|undefined,changedRange:boolean,resultKind:string) {
  return cell.formula?.kind==='array' && cell.cellMetadataIndex===undefined &&
    (blocked || changedRange && resultKind!=='error');
}

// Exclude this one recognized flag only from the disposable schema input.
export function nonIgnorableFilter(filter?:Element) {
  const name='filterBottomFollowUsedRange';
  const value=getOoxmlAttribute(filter,cellImageNamespace,name);
  if (['0','1','true','false'].includes(value??'')) return {name,namespace:cellImageNamespace};
}

type Range = ReturnType<typeof parseXlsxCellRangeReference>;
type TableSort = {
  root: Element; range: Range; headerRowCount: number; totalsRowCount: number;
  columns: readonly {name:string}[];
};

// §18.3.1.91 requires the key to lie within the sort body. A marked
// table can instead store its single value key at the column heading.
// Project that column for reads only. Do not move the source attribute.
export function tableHeaderSortKey(table: TableSort, body: Range, key: Range) {
  const {root, range, headerRowCount, totalsRowCount, columns} = table;
  const main = OOXML_NAMESPACE.spreadsheetml;
  if (root.name.localName !== 'table' || root.name.namespaceUri !== main || headerRowCount !== 1 || totalsRowCount !== 0 ||
      key.startCell !== key.endCell || key.start.row !== range.start.row ||
      key.start.column < range.start.column || key.start.column > range.end.column ||
      body.start.row !== range.start.row + 1 || body.start.column !== range.start.column ||
      body.endCell !== range.endCell) return;
  const filters = childOoxmlElements(root,main,'autoFilter');
  const states = childOoxmlElements(root,main,'sortState');
  if (filters.length !== 1 || states.length !== 1 || !nonIgnorableFilter(filters[0]) ||
      getOoxmlAttribute(filters[0],'','ref') !== range.reference ||
      childOoxmlElements(itemAt(filters, 0),main,'sortState').length ||
      new Set(columns.map(c=>c.name.toLowerCase())).size !== columns.length) return;
  const state = itemAt(states, 0);
  const conditions = childOoxmlElements(state);
  const condition = conditions[0];
  if (state.attributes.some(({name})=>name.namespaceUri !== OOXML_NAMESPACE.xmlns &&
        (name.namespaceUri || !['ref','columnSort','caseSensitive','sortMethod'].includes(name.localName))) ||
      conditions.length !== 1 || !condition || condition.name.namespaceUri !== main ||
      condition.name.localName !== 'sortCondition' ||
      getOoxmlAttribute(condition,'','ref') !== key.reference ||
      condition.attributes.some(({name})=>name.namespaceUri !== OOXML_NAMESPACE.xmlns &&
        (name.namespaceUri || !['ref','descending','sortBy'].includes(name.localName))) ||
      (getOoxmlAttribute(condition,'','sortBy') ?? 'value') !== 'value') return;
  return parseXlsxCellRangeReference([body.start,body.end].map(({row})=>
    formatXlsxCellReference({row,column:key.start.column})).join(':'));
}

// Some files use an empty, connection-only FileBinding. The normal
// binding checks above still require an active connection and a known map.
// Supply that map's own schema to the legacy XSD validator on a copy only.
// Never invent a payload for an unbound map or change the authored part.
export function connectionOnlyMap(entries: ReadonlyMap<string,Uint8Array>, original: ReturnType<typeof inspectXlsxPartTree>, graph: Graph) {
  if(!hasMappedXmlSource(entries,graph))return original;
  const tree=structuredClone(original);
  const info=tree.children.find((item:{kind:string})=>item.kind==='element') as Element|undefined;
  if(!info || info.name.namespaceUri!==OOXML_NAMESPACE.spreadsheetml)return original;
  const attr=(el:Element,name:string)=>getOoxmlAttribute(el,'',name);
  let projected=false;
  for(const map of childOoxmlElements(info,info.name.namespaceUri,'Map') as Element[]){
    const binding=firstOoxmlElement(map,map.name.namespaceUri,'DataBinding');
    if(!binding || binding.children.length || attr(binding,'FileBinding')!=='true' ||
      attr(binding,'DataBindingLoadMode')!=='1'||!attr(binding,'ConnectionID')||binding.attributes.length!==3)continue;
    const schema=(childOoxmlElements(info,info.name.namespaceUri,'Schema') as Element[]).find(s=>attr(s,'ID')===attr(map,'SchemaID'));
    const payload=schema?.children.find(node=>node.kind==='element' && node.name.namespaceUri==='http://www.w3.org/2001/XMLSchema' && node.name.localName==='schema');
    if(payload){binding.children.push(structuredClone(payload));projected=true}
  }
  return projected ? tree : original;
}

// This fallback is only considered for an explicit spill consumer. A fixed
// matrix or an arbitrary array expression must retain its original semantics.
const spillFunctions=new Set(['FORMATNUMBER','VALUETOTEXT','MUNIT','RANDARRAY','MAKEARRAY','XLOOKUP','MODE.MULT','GROUPBY','PIVOTBY','TRIMRANGE','REPTARRAY','REGEXP','REGEXEXTRACT','SHEETSNAME']);
export function hasSpillExpression(kind:string,ast:{kind:string;member?:unknown;name:string}|undefined,
  dynamicFunctions:ReadonlySet<string>) {
  return kind==='array' && ast?.kind==='call' &&
    (ast.member || dynamicFunctions.has(ast.name) || spillFunctions.has(ast.name));
}
