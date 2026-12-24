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
import { xlsxInlineText } from './richText.js';
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import type { OoxmlXmlDocument } from '@mokrew/document/opc/ooxml/index';
import { readXlsxPackageGraph, inspectXlsxPartTree } from '../opc/partTrees.js';
import { decodeOoxmlXmlSource, parseOoxmlXml, serializeOoxmlXml, getOoxmlAttribute, childOoxmlElements,
  ooxmlElement, ooxmlName, setOoxmlAttribute, cloneOoxmlNode } from '@mokrew/document/opc/ooxml/xmlAst';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { OOXML_NAMESPACE, SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { sheetAddress, sheetColumn, sheetRange } from '@mokrew/document/sheet-layout';
import { inspectXlsxPackage } from './package.js';

type Entries = ReadonlyMap<string, Uint8Array>;
type XmlName = { qualifiedName: string; prefix: string; localName: string; namespaceUri: string };
type XmlText = Exclude<import('@mokrew/document/opc/ooxml/index').OoxmlXmlNode,{kind:'element'}>;
export type XmlElement = {kind: 'element'; name: XmlName; attributes: {name:XmlName;value:string}[]; children: (XmlElement | XmlText)[]};
type XmlLink = {type:string;targetMode:string;resolvedTarget:string};
type PathPart = { name: XmlName; attribute?: true; filter?: { name: XmlName; value: string } };
type Binding = { name: string; part: string; sheet: string; sheetId: string; type: string; xpath: string;
  first: string; last: string; target:'single-cell'|'table-column'; repeat?: number; error?: string; path?: PathPart[] };
type XmlMap = { id: string; name: string; part: string; schemaId: string; rootName: string; namespace: string;
  bindings: Binding[]; error?: string; schema?: XmlElement; namespaces: Map<string,string> };
type Value = string | number | boolean | null;
type LocalCell = { reference: string; content?: import('./calculationTypes.js').CellContent; formula?: unknown };
type Workbook = { worksheets: ReadonlyMap<string,{name: string; partPath: string; cells: readonly LocalCell[]}>;
  sharedStrings: readonly { text?: string }[] };
const xsdNamespace = 'http://www.w3.org/2001/XMLSchema';
const maxMappedCells = 1000;
const localNamePattern = '[\\p{L}_][\\p{L}\\p{N}_.\\p{M}-]*';
const qNamePattern = '(?:'+localNamePattern+':)?'+localNamePattern;
const qName = new RegExp('^'+qNamePattern+'$','u');
const where = new RegExp('\\[\\s*@\\s*('+qNamePattern+')\\s*=\\s*([\'"])(.*?)\\2\\s*\\]$','u');

const attr = (node: XmlElement | undefined, name: string) => getOoxmlAttribute(node,'',name);
const children = (node: XmlElement | undefined, ns?: string, local?: string): XmlElement[] =>
  node ? childOoxmlElements(node,ns,local) : [];
const first = (node: XmlElement | undefined, ns: string, local: string) => children(node,ns,local)[0];
const documentRoot = (source: ReturnType<typeof parseOoxmlXml>): XmlElement | undefined =>
  source.children.find(node => node.kind === 'element');

function openEditableXml(encoded: unknown) {
  if (typeof encoded !== 'string' || !/^[A-Za-z0-9+/]*={0,2}$/u.test(encoded) || encoded.length > 7_000_000)
    throw new Error('Invalid XML data file');
  const input = decodeOoxmlXmlSource(Buffer.from(encoded,'base64'));
  const document = parseOoxmlXml(input,'XML data',{maxDepth:64,maxElements:50_000});
  if (document.children.some((node: {kind: string}) => node.kind === 'doctype'))
    throw new Error('XML data must not contain a document type declaration');
  const root = documentRoot(document);
  if (!root) throw new Error('The XML data has no root element');
  return root;
}

function mapNamespaces(mapInfo: XmlElement): Map<string,string> {
  const declarations = new Map<string,string>([['xml','http://www.w3.org/XML/1998/namespace']]);
  for (const item of mapInfo.attributes) {
    if (item.name.prefix === 'xmlns') declarations.set(item.name.localName,item.value);
  }
  const selection = attr(mapInfo,'SelectionNamespaces') ?? '';
  for (const match of selection.matchAll(/xmlns:([^\s=]+)\s*=\s*(['"])(.*?)\2/gu)) declarations.set(itemAt(match,1),itemAt(match,3));
  return declarations;
}

function pathName(raw: string, namespaces: Map<string,string>) {
  if (!qName.test(raw)) throw new Error('Invalid XML mapping name: ' + raw);
  const at = raw.indexOf(':');
  if (at < 0) return ooxmlName('',raw,'');
  const prefix = raw.slice(0,at);
  const namespace = namespaces.get(prefix);
  if (!namespace || prefix === 'xmlns') throw new Error('XML mapping prefix is unresolved: ' + prefix);
  return ooxmlName(prefix,raw.slice(at+1),namespace);
}

function parsePath(xpath: string, namespaces: Map<string,string>): PathPart[] {
  const match = where.exec(xpath);
  const bare = match ? xpath.slice(0,match.index) : xpath;
  const keys = bare.startsWith('/') ? bare.slice(1).split('/') : [];
  if (!keys.length || keys.length > 32 || itemAt(keys, 0).startsWith('@')) throw new Error('The XML binding must use an absolute path');
  return keys.map((key,index) => {
    const last = index === keys.length-1;
    if (key.startsWith('@')) {
      if (!last || match) throw new Error('Only the final XML binding step may be an attribute');
      return { name:pathName(key.slice(1),namespaces), attribute:true };
    }
    const name = pathName(key,namespaces);
    return last && match ? { name,filter:{name:pathName(itemAt(match,1),namespaces),value:itemAt(match,3)} } : { name };
  });
}

function checkMappedAttribute(map: XmlMap, model: XmlElement | undefined, name: PathPart['name']) {
  const extension = first(first(model,xsdNamespace,'simpleContent'),xsdNamespace,'extension');
  const owner = extension ?? model;
  const declared = children(owner,xsdNamespace,'attribute');
  const field = declared.find(item=>(attr(item,'name')??attr(item,'ref')?.split(':').at(-1))===name.localName);
  if (!field) {
    if (declared.length && !first(owner,xsdNamespace,'anyAttribute') && !first(owner,xsdNamespace,'attributeGroup'))
      throw new Error('Undeclared XML mapping attribute: '+name.localName);
    return;
  }
  if (attr(field,'ref')) return;
  const qualified = (attr(field,'form') ?? attr(map.schema,'attributeFormDefault'))==='qualified';
  if (name.namespaceUri!==(qualified?map.namespace:''))
    throw new Error('Incorrect XML mapping attribute namespace: '+name.qualifiedName);
}

function repeatStep(map: XmlMap, path: PathPart[]) {
  const roots = children(map.schema,xsdNamespace,'element');
  let definition = roots.find(node => attr(node,'name') === itemAt(path, 0).name.localName);
  const complex = (node: XmlElement | undefined) => {
    const type = attr(node,'type')?.split(':').at(-1);
    return first(node,xsdNamespace,'complexType') ??
      children(map.schema,xsdNamespace,'complexType').find(item => attr(item,'name') === type);
  };
  let repeating: number | undefined;
  for (let index=1; index<path.length; index++) {
    const key = itemAt(path, index);
    const model = complex(definition);
    if (key.attribute) {
      checkMappedAttribute(map,model,key.name);
      break;
    }
    const fields = ['sequence','all','choice'].flatMap(kind=>children(first(model,xsdNamespace,kind),xsdNamespace,'element'));
    definition = fields.find(item => (attr(item,'name') ?? attr(item,'ref')?.split(':').at(-1)) === key.name.localName);
    // Only bind direct local declarations. Imported schemas and wildcard models
    // cannot be expanded here and must not trigger any external lookup.
    if (fields.length && !first(first(model,xsdNamespace,'sequence'),xsdNamespace,'any')) {
      if (!definition) throw new Error('Undeclared XML mapping field: '+key.name.localName);
      if (!attr(definition,'ref')) {
        const qualified = (attr(definition,'form') ?? attr(map.schema,'elementFormDefault'))==='qualified';
        if (key.name.namespaceUri!==(qualified?map.namespace:''))
          throw new Error('Incorrect XML mapping field namespace: '+key.name.qualifiedName);
      }
    }
    if (key.filter) checkMappedAttribute(map,complex(definition),key.filter.name);
    const limit = attr(definition,'maxOccurs') ?? '1';
    if (limit !== 'unbounded' && Number(limit) < 2) continue;
    if (repeating!==undefined) throw new Error('Nested repeating groups require separate XML mappings');
    repeating = index;
  }
  return repeating;
}

function readMaps(contents: XmlElement | undefined, part: string) {
  if (contents?.name.localName!=='MapInfo') throw new Error('Invalid XML mapping part: '+part);
  const ns = contents.name.namespaceUri;
  const namespaces = mapNamespaces(contents);
  const maps = new Map<string,XmlMap>();
  const schemas = new Map<string,XmlElement>();
  for (const schema of children(contents,ns,'Schema')) {
    const key = attr(schema,'ID');
    if (!key || schemas.has(key)) throw new Error('Missing or duplicate XML Schema ID: '+key+' in '+part);
    schemas.set(key,schema);
  }
  for (const item of children(contents,ns,'Map')) {
    const id=attr(item,'ID'), rootName=attr(item,'RootElement'), schemaId=attr(item,'SchemaID');
    if (!id || !schemaId || !rootName || !/^\d+$/u.test(id)) throw new Error('Incomplete XML map in '+part);
    const key = String(Number(id));
    if (maps.has(key)) throw new Error('Duplicate XML mapping ID: '+id+' in '+part);
    const schema = schemas.get(schemaId);
    if (!schema) throw new Error('Unresolved XML SchemaID '+schemaId+' in '+part);
    const embedded = first(schema,xsdNamespace,'schema');
    const namespace = attr(schema,'Namespace')??attr(embedded,'targetNamespace')??'';
    if (embedded && namespace!==(attr(embedded,'targetNamespace')??''))
      throw new Error('XML mapping schema namespace mismatch: '+schemaId+' in '+part);
    const roots = children(embedded,xsdNamespace,'element');
    if (roots.length && !roots.some(root=>attr(root,'name')===rootName.split(':').at(-1)))
      throw new Error('Unresolved XML RootElement '+rootName+' in '+part);
    const append = ['true','1'].includes(attr(item,'Append')??'0');
    maps.set(key,{ id,rootName,part,schemaId,namespace,
      name:attr(item,'Name')??rootName,...optionalField('schema', embedded),namespaces,bindings:[],
      ...(append?{error:'This map appends data, which requires expanding the authored table range'}:{}) });
  }
  return maps;
}

function resolveMapField(map: XmlMap, xpath: string) {
  const path = parsePath(xpath,map.namespaces);
  if (itemAt(path, 0).name.localName !== map.rootName.split(':').at(-1) || itemAt(path, 0).name.namespaceUri !== map.namespace)
    throw new Error('Binding root does not match the XML map');
  return {path,repeat:repeatStep(map,path)};
}

// P1 §18.18.93 restricts ST_XmlDataType to XML Schema 1.0 simple
// type names even though sml.xsd only specifies a string. The same
// constraint applies to both single-cell and repeating-column bindings.
const mappedTypes = new Set([
  'anySimpleType','string','boolean','decimal','float','double','duration','dateTime','time','date',
  'gYearMonth','gYear','gMonthDay','gDay','gMonth','hexBinary','base64Binary','anyURI','QName','NOTATION',
  'normalizedString','token','language','NMTOKEN','NMTOKENS','Name','NCName','ID','IDREF','IDREFS',
  'ENTITY','ENTITIES','integer','nonPositiveInteger','negativeInteger','long','int','short','byte',
  'nonNegativeInteger','unsignedLong','unsignedInt','unsignedShort','unsignedByte','positiveInteger',
]);
function checkMappedType(value: string | undefined) {
  if (!value || !mappedTypes.has(value)) throw new Error('Invalid XLSX xmlDataType: ' + value);
}

export function xmlMapBindingValidator(contents: XmlElement | undefined, location: string) {
  const maps = contents ? readMaps(contents,location) : new Map<string,XmlMap>();
  return (descriptor: XmlElement, part: string, table: boolean) => {
    const id = attr(descriptor,'mapId');
    const map = maps.get(String(Number(id)));
    if (!map) throw new Error('Unresolved XML mapId '+id+' in '+part);
    const xpath = attr(descriptor,'xpath');
    if (!xpath) throw new Error('Missing XML binding XPath in '+part);
    try {
      checkMappedType(attr(descriptor,'xmlDataType'));
      const {repeat} = resolveMapField(map,xpath);
      if (!table && repeat!==undefined) throw new Error('Repeated XML field in singleXmlCell');
    } catch (error) {
      throw new Error(part+' '+xpath+': '+(error instanceof Error?error.message:String(error)));
    }
  };
}

type MapInspection = {parts:{workbook:string};profile:{spreadsheetml:string;documentRelationships:string}};
type MapGraph = ReturnType<typeof readXlsxPackageGraph>;
type MapSheet = {id:string;name:string;partPath:string};
export function inspectXmlMapBindings(entries:Entries,model:MapGraph,inspection:MapInspection,sheets:readonly MapSheet[]) {
  const links=model.relationshipSets.find(set=>set.sourcePart===inspection.parts.workbook)?.relationships;
  if(!links?.some((link:XmlLink)=>link.type===inspection.profile.documentRelationships+'/xmlMaps'))return;
  try {
    const maps=discover(entries,sheets.map(sheet=>[sheet.id,sheet] as const),model,inspection);
    return maps.flatMap(map=>{
      const header={mapId:map.id,schemaId:map.schemaId,rootName:map.rootName,namespace:map.namespace,mapPart:map.part};
      return [
        {...header,kind:'xml-map',name:map.name,embeddedSchema:!!map.schema,bindings:map.bindings.length,readOnly:true},
        ...map.bindings.map(({path,repeat,sheet,...row})=>({...header,kind:'xml-binding',...row,readOnly:true,
          cellAccess:'per-cell'})),
      ];
    });
  } catch {
    // Invalid relationships stay available to package diagnostics. Do not
    // create an editable mapping from a partially discovered set of fields.
    return [{kind:'xml-map',readOnly:true,unresolved:true}];
  }
}
function discover(entries:Entries,sheets:Iterable<readonly [string,{name:string;partPath:string}], void, void>,
  model:MapGraph=readXlsxPackageGraph(entries),{parts,profile}:MapInspection=inspectXlsxPackage(entries,model)):XmlMap[] {
  const ns = profile.spreadsheetml;
  const links = (owner: string, role: string): string[] =>
    ((model.relationshipSets.find(set=>set.sourcePart===owner)?.relationships ?? []))
      .filter(link=>link.type===profile.documentRelationships+'/'+role&&link.targetMode==='Internal'&&entries.has(link.resolvedTarget))
      .map(link=>link.resolvedTarget);
  const read = (part: string) => documentRoot(processMarkupCompatibility(
    inspectXlsxPartTree(entries,part),SUPPORTED_XLSX_NAMESPACES));
  const [part,duplicate] = links(parts.workbook,'xmlMaps');
  if (duplicate) throw new Error('Multiple XML mapping parts');
  const maps = part ? readMaps(read(part),part) : new Map<string,XmlMap>();
  const register = (descriptor: XmlElement | undefined, binding: Omit<Binding,'xpath'|'type'|'target'>, table: boolean) => {
    if (!descriptor) return;
    const map = maps.get(String(Number(attr(descriptor,'mapId'))));
    const xpath = attr(descriptor,'xpath');
    if (!map || !xpath) throw new Error('Unresolved XML binding in '+binding.part);
    const type = attr(descriptor,'xmlDataType') ?? 'string';
    const target=table?'table-column':'single-cell';
    try {
      checkMappedType(attr(descriptor,'xmlDataType'));
      const {path,repeat} = resolveMapField(map,xpath);
      if (table ? repeat===undefined : repeat!==undefined)
        throw new Error(table ? 'No repeating XML ancestor declared in the embedded schema' : 'A repeated XML field cannot target a single cell');
      map.bindings.push({...binding,xpath,type,path,...optionalField('repeat', repeat),target});
    } catch (error) { map.bindings.push({...binding,xpath,type,target,error:error instanceof Error?error.message:String(error)}) }
  };
  for (const [sheetId,sheet] of sheets) {
    const location = {sheet:sheet.name,sheetId};
    for (const part of links(sheet.partPath,'tableSingleCells')) {
      for (const cell of children(read(part),ns,'singleXmlCell')) {
        const address = attr(cell,'r');
        const properties = first(cell,ns,'xmlCellPr');
        if (address && sheetAddress(address)) register(first(properties,ns,'xmlPr'),{
          ...location,part,first:address,last:address,name:attr(properties,'uniqueName')??address,
        },false);
      }
    }
    for (const part of links(sheet.partPath,'table')) {
      const table = read(part);
      const range = sheetRange(attr(table,'ref')??'');
      if (!range) continue;
      const firstRow = range.start.row+Number(attr(table,'headerRowCount')??'1');
      const lastRow = range.end.row-Number(attr(table,'totalsRowCount')??'0');
      if (!Number.isSafeInteger(firstRow)||!Number.isSafeInteger(lastRow)||firstRow>lastRow) continue;
      for (const [index,column] of children(first(table,ns,'tableColumns'),ns,'tableColumn').entries()) {
        const name = sheetColumn(range.start.column+index);
        register(first(column,ns,'xmlColumnPr'),{
          ...location,part,first:name+firstRow,last:name+lastRow,name:attr(column,'name')??name,
        },true);
      }
    }
  }
  return [...maps.values()];
}

function matchElements(parent: XmlElement, step: PathPart) {
  return children(parent,step.name.namespaceUri,step.name.localName)
    .filter(item=>!step.filter || getOoxmlAttribute(item,step.filter.name.namespaceUri,step.filter.name.localName)===step.filter.value);
}

function atMostOne(items: XmlElement[], xpath: string) {
  if (items.length>1) throw new Error('XML field has more than one value: '+xpath);
  return items[0];
}

function parentFor(root: XmlElement, path: PathPart[], until: number, xpath: string) {
  let node: XmlElement | undefined = root;
  for (let index=1; node && index<until; index++) node = atMostOne(matchElements(node,itemAt(path, index)),xpath);
  return node;
}

function valueAt(parent: XmlElement, path: PathPart[], xpath: string) {
  let element: XmlElement | undefined = parent;
  for (const step of path) {
    if (!element) return undefined;
    if (step.attribute) return getOoxmlAttribute(element,step.name.namespaceUri,step.name.localName);
    element = atMostOne(matchElements(element,step),xpath);
  }
  if (!element) return undefined;
  if (children(element).length) throw new Error('The mapped XML field is not simple content: '+xpath);
  return element.children.filter((node): node is XmlText=>node.kind==='text'||node.kind==='cdata')
    .map(node=>node.value).join('');
}

const integerWords = new Set(['integer','long','int','short','byte','nonPositiveInteger','negativeInteger',
  'nonNegativeInteger','positiveInteger','unsignedLong','unsignedInt','unsignedShort','unsignedByte']);
const integers = new Map<string,readonly [number,number]>([
  ['int',[-2_147_483_648,2_147_483_647]],['short',[-32_768,32_767]],['byte',[-128,127]],
  ['unsignedInt',[0,4_294_967_295]],['unsignedShort',[0,65_535]],['unsignedByte',[0,255]],
  ['nonPositiveInteger',[Number.MIN_SAFE_INTEGER,0]],['negativeInteger',[Number.MIN_SAFE_INTEGER,-1]],
  ['nonNegativeInteger',[0,Number.MAX_SAFE_INTEGER]],['positiveInteger',[1,Number.MAX_SAFE_INTEGER]],
  ['unsignedLong',[0,Number.MAX_SAFE_INTEGER]],
]);

function typedValue(raw: string | undefined,type: string,xpath: string): Value {
  if (raw===undefined) return null;
  if (raw.length>32_767) throw new Error('The mapped XML value exceeds the worksheet text limit: '+xpath);
  if (type==='boolean' && /^(true|false|0|1)$/u.test(raw.trim())) return /^(true|1)$/u.test(raw.trim());
  if (type==='boolean') throw new Error('Invalid XML boolean value at '+xpath);
  if (integerWords.has(type)) {
    const value = Number(raw);
    const [min,max] = integers.get(type) ?? [Number.MIN_SAFE_INTEGER,Number.MAX_SAFE_INTEGER];
    if (/^[+-]?\d+$/u.test(raw.trim()) && Number.isSafeInteger(value) && min<=value && value<=max) return value;
    throw new Error('Invalid or out-of-range XML integer at '+xpath);
  }
  if (['decimal','double','float'].includes(type)) {
    const value = Number(raw);
    const numeric = type==='decimal' ? /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)$/u : /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/u;
    if (numeric.test(raw.trim()) && Number.isFinite(value)) return value;
    throw new Error('Invalid XML numeric value at '+xpath);
  }
  return raw;
}

function fieldTableCells(binding: Binding) {
  const start=sheetAddress(binding.first);
  const end=sheetAddress(binding.last);
  if (!start || !end) throw new Error('Invalid XLSX XML binding range');
  if (end.row-start.row+1>maxMappedCells) throw new Error('The XML mapping exceeds the '+maxMappedCells+'-cell per action limit');
  return Array.from({length:end.row-start.row+1},(_,index)=>sheetColumn(start.column)+(start.row+index));
}

function prepareImport(map: XmlMap, encoded: unknown) {
  const root = openEditableXml(encoded);
  if (root.name.localName!==map.rootName.split(':').at(-1) || root.name.namespaceUri!==map.namespace)
    throw new Error('The XML root does not match the selected map');
  const changes: {kind:string;sheet:string;cell:string;value:Value}[] = [];
  const visited = new Set<string>();
  for (const binding of map.bindings) {
    const path = binding.path;
    if (!path?.length) throw new Error('Missing XLSX XML path');
    let values: (string|undefined)[] = [];
    if (binding.repeat===undefined) values = [valueAt(root,path.slice(1),binding.xpath)];
    else {
      const offset=binding.repeat;
      const parent = parentFor(root,path,binding.repeat,binding.xpath);
      if (parent) values = matchElements(parent,itemAt(path, offset)).map(element=>valueAt(element,path.slice(offset+1),binding.xpath));
    }
    const cells = fieldTableCells(binding);
    if (values.length>cells.length) throw new Error('The XML data does not fit the authored table range: '+binding.first+':'+binding.last);
    for (const [index,cell] of cells.entries()) {
      if (changes.length>=maxMappedCells) throw new Error('The XML mapping exceeds the '+maxMappedCells+'-cell per action limit');
      const key = binding.sheetId+':'+cell;
      if (visited.has(key)) throw new Error('The selected map binds a worksheet cell more than once: '+cell);
      visited.add(key);
      changes.push({kind:'sheet.setCell',sheet:binding.sheetId,cell,value:typedValue(values[index],binding.type,binding.xpath)});
    }
  }
  return { commands: changes, matched: changes.filter(item=>item.value!==null).length };
}

function lexicalValue(cell: LocalCell | undefined, workbook: Workbook, binding: Binding) {
  const content = cell?.content;
  if (!content) {
    if (cell?.formula) throw new Error('The mapped formula does not have a cached result: '+cell.reference);
    return undefined;
  }
  if (content.kind==='error') throw new Error('The mapped cell contains an error: '+cell.reference);
  if (content.kind==='sharedString' && content.index!==undefined) return workbook.sharedStrings[content.index]?.text;
  if (content.kind==='inlineString') return xlsxInlineText(content.value);
  if (content.kind==='date') return content.iso;
  const raw = 'value' in content ? content.value : undefined;
  if (typeof raw!=='boolean'&&typeof raw!=='number'&&typeof raw!=='string') return undefined;
  return String(typedValue(String(raw),binding.type,binding.xpath));
}

function makeExport(map: XmlMap, workbook: Workbook) {
  const origin = map.bindings[0]?.path?.[0]?.name;
  if (!origin) throw new Error('Missing XLSX XML map origin');
  const root = ooxmlElement(origin);
  const doc: OoxmlXmlDocument = { kind:'document', declaration:{version:'1.0',encoding:'UTF-8'}, children:[root] };
  const declare = (name: XmlName) => {
    if (name.prefix && name.prefix!=='xml') setOoxmlAttribute(root,ooxmlName('xmlns',name.prefix,OOXML_NAMESPACE.xmlns),name.namespaceUri);
  };
  declare(origin);
  const repeatNodes = new WeakMap<XmlElement,Map<string,XmlElement>>();
  const schemaOrder = new Map<string,number>();
  function declareOrder(element: XmlElement | undefined) {
    if (!element) return;
    if (element.name.localName==='element') {
      const name = attr(element,'name');
      if (name && !schemaOrder.has(name)) schemaOrder.set(name,schemaOrder.size);
    }
    for (const child of children(element,xsdNamespace)) declareOrder(child);
  }
  declareOrder(map.schema);
  function branch(parent: XmlElement, step: PathPart, row: number | undefined) {
    let known: XmlElement | undefined;
    if (row!==undefined) {
      const key = step.name.qualifiedName+':'+row;
      const items = repeatNodes.get(parent) ?? new Map<string,XmlElement>();
      repeatNodes.set(parent,items);
      known = items.get(key);
      if (known) return known;
      known = ooxmlElement(step.name);
      items.set(key,known);
    } else {
      known = matchElements(parent,step)[0];
      if (known) return known;
      known = ooxmlElement(step.name);
    }
    declare(step.name);
    if (step.filter) {
      declare(step.filter.name);
      setOoxmlAttribute(known,step.filter.name,step.filter.value);
    }
    parent.children.push(known);
    return known;
  }
  const written = new WeakMap<XmlElement,Set<string>>();
  let touched = 0;
  for (const binding of map.bindings) {
    const path = binding.path;
    if (!path?.length) throw new Error('Missing XLSX XML path');
    const worksheet = workbook.worksheets.get(binding.sheetId);
    for (const [row,cell] of fieldTableCells(binding).entries()) {
      if (++touched>maxMappedCells) throw new Error('The XML mapping exceeds the '+maxMappedCells+'-cell per action limit');
      const value = lexicalValue(worksheet?.cells.find(item=>item.reference===cell),workbook,binding);
      if (value===undefined) continue;
      let node = root;
      for (const [index,step] of path.slice(1).entries()) {
        if (step.attribute) {
          const previous = getOoxmlAttribute(node,step.name.namespaceUri,step.name.localName);
          if (previous!==undefined && previous!==value) throw new Error('Conflicting mapped XML attribute: '+binding.xpath);
          declare(step.name);
          setOoxmlAttribute(node,step.name,value);
        } else node = branch(node,step,binding.repeat===index+1?row:undefined);
      }
      if (!path.at(-1)?.attribute) {
        if (children(node).length) throw new Error('Mapped XML element must contain simple content: '+binding.xpath);
        const locations = written.get(node) ?? new Set<string>();
        if (locations.size) throw new Error('Mapped XML path reaches the same element twice: '+binding.xpath);
        locations.add(cell);
        written.set(node,locations);
        node.children.push({kind:'text',value});
      }
    }
  }
  function reorder(node: XmlElement) {
    const rank = (item: XmlElement) => schemaOrder.get(item.name.localName) ?? Number.MAX_SAFE_INTEGER;
    if (children(node).length) node.children.sort((a,b) => a.kind==='element'&&b.kind==='element' ? rank(a)-rank(b) : 0);
    for (const next of children(node)) reorder(next);
  }
  reorder(root);
  const xml = serializeOoxmlXml(doc);
  openEditableXml(Buffer.from(xml,'utf8').toString('base64'));
  return { xml, name:map.name.replace(/[\\/:*?"<>|\u0000-\u001F]/gu,'-')+'.xml' };
}

function standaloneSchema(map: XmlMap) {
  if (!map.schema) throw new Error('Missing XLSX XML map schema');
  const schema = cloneOoxmlNode(map.schema);
  const external = new Set(['include','import','redefine','override']);
  const inspect = (node: XmlElement): void => {
    if (node.name.namespaceUri===xsdNamespace && external.has(node.name.localName))
      throw new Error('This XML map depends on an external schema');
    for (const child of children(node)) inspect(child);
  };
  inspect(schema);
  for (const [prefix,uri] of map.namespaces) {
    if (prefix==='xml' || getOoxmlAttribute(schema,OOXML_NAMESPACE.xmlns,prefix)!==undefined) continue;
    setOoxmlAttribute(schema,ooxmlName('xmlns',prefix,OOXML_NAMESPACE.xmlns),uri);
  }
  return serializeOoxmlXml({kind:'document',children:[schema]});
}

export async function readXlsxXmlMap(entries: Entries, workbook: Workbook, request: Record<string,unknown>) {
  const maps = discover(entries,workbook.worksheets);
  if (request.action===undefined) return { maps:maps.map(({schema,namespaces,bindings,...map})=>({
    ...map, available: Boolean(schema && !map.error && bindings.length && !bindings.some(item=>item.error)),
    bindings: bindings.map(({path,repeat,target,...binding})=>binding),
  })) };
  const selected = maps.find(map=>map.id===request.mapId);
  if (!selected?.schema || selected.error || !selected.bindings.length || selected.bindings.some(item=>item.error))
    throw new Error('The selected XML map has no usable embedded schema or complete worksheet bindings');
  const schema = standaloneSchema(selected);
  const { validateEmbeddedXmlSchema } = await import('@mokrew/document/opc/ooxml/schemaValidation');
  if (request.action==='import') {
    const planned = prepareImport(selected,request.base64);
    if(typeof request.base64!=='string') throw new TypeError('Expected base64 XML data');
    validateEmbeddedXmlSchema(schema,decodeOoxmlXmlSource(Buffer.from(request.base64,'base64')));
    return planned;
  }
  if (request.action==='export') {
    const data = makeExport(selected,workbook);
    validateEmbeddedXmlSchema(schema,data.xml);
    return data;
  }
  throw new Error('Invalid XML mapping action');
}
