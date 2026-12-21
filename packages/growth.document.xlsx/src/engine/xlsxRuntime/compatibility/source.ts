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
    const binding=firstOoxmlElement(map,map.name.namespaceUri,'DataBinding') as Element|undefined;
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
