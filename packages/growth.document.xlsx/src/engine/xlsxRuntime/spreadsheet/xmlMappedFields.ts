import { readXlsxPackageGraph } from '../opc/partTrees.js';
import { decodeOoxmlXmlSource, parseOoxmlXml, serializeOoxmlXml, getOoxmlAttribute, childOoxmlElements,
  ooxmlElement, ooxmlName, setOoxmlAttribute, cloneOoxmlNode } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { OOXML_NAMESPACE, SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { sheetAddress, sheetColumn, sheetRange } from '@mokrew/document/sheet-layout';
import { inspectXlsxPackage } from './package.js';

type Entries = ReadonlyMap<string, Uint8Array>;
type XmlName = { qualifiedName: string; prefix: string; localName: string; namespaceUri: string };
type XmlText = {kind: 'text' | 'cdata'; value: string};
type XmlElement = {kind: 'element'; name: XmlName; attributes: {name:XmlName;value:string}[]; children: (XmlElement | XmlText)[]};
type XmlLink = {type:string;targetMode:string;resolvedTarget:string};
type PathPart = { name: XmlName; attribute?: true; filter?: { name: XmlName; value: string } };
type Binding = { name: string; part: string; sheet: string; sheetId: string; type: string; xpath: string;
  first: string; last: string; repeat?: number; error?: string; path?: PathPart[] };
type XmlMap = { id: string; name: string; part: string; schemaId: string; rootName: string; namespace: string;
  bindings: Binding[]; error?: string; schema?: XmlElement; namespaces: Map<string,string> };
type Value = string | number | boolean | null;
type LocalCell = { reference: string; content?: { kind: string; value?: unknown; index?: number; iso?: string }; formula?: unknown };
type Workbook = { worksheets: ReadonlyMap<string,{name: string; partPath: string; cells: readonly LocalCell[]}>;
  sharedStrings: readonly { text?: string }[] };
const xsdNamespace = 'http://www.w3.org/2001/XMLSchema';
const maxMappedCells = 1000;
const localNamePattern = '[\\p{L}_][\\p{L}\\p{N}_.\\p{M}-]*';
const qNamePattern = '(?:'+localNamePattern+':)?'+localNamePattern;
const qName = new RegExp('^'+qNamePattern+'$','u');
const where = new RegExp('\\[\\s*@\\s*('+qNamePattern+')\\s*=\\s*([\'"])(.*?)\\2\\s*\\]$','u');

const attr = (node: XmlElement | undefined, name: string) => getOoxmlAttribute(node,'',name) as string | undefined;
const children = (node: XmlElement | undefined, ns?: string, local?: string): XmlElement[] =>
  node ? childOoxmlElements(node,ns,local) : [];
const first = (node: XmlElement | undefined, ns: string, local: string) => children(node,ns,local)[0];
const is = (left: XmlName, right: XmlName) => left.namespaceUri === right.namespaceUri && left.localName === right.localName;
const documentRoot = (source: ReturnType<typeof parseOoxmlXml>): XmlElement | undefined =>
  source.children.find((node: XmlElement) => node.kind === 'element');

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
  for (const match of selection.matchAll(/xmlns:([^\s=]+)\s*=\s*(['"])(.*?)\2/gu)) declarations.set(match[1]!,match[3]!);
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
  if (!keys.length || keys.length > 32 || keys[0]!.startsWith('@')) throw new Error('The XML binding must use an absolute path');
  return keys.map((key,index) => {
    const last = index === keys.length-1;
    if (key.startsWith('@')) {
      if (!last || match) throw new Error('Only the final XML binding step may be an attribute');
      return { name:pathName(key.slice(1),namespaces), attribute:true };
    }
    const name = pathName(key,namespaces);
    return last && match ? { name,filter:{name:pathName(match[1]!,namespaces),value:match[3]!} } : { name };
  });
}

function repeatStep(map: XmlMap, path: PathPart[]) {
  const roots = children(map.schema,xsdNamespace,'element');
  let definition = roots.find(node => attr(node,'name') === path[0]!.name.localName);
  const complex = (node: XmlElement | undefined) => {
    const type = attr(node,'type')?.split(':').at(-1);
    return first(node,xsdNamespace,'complexType') ??
      children(map.schema,xsdNamespace,'complexType').find(item => attr(item,'name') === type);
  };
  let repeating: number | undefined;
  for (let index=1; index<path.length; index++) {
    const key = path[index]!;
    if (key.attribute) break;
    const model = complex(definition);
    const fields = ['sequence','all','choice'].flatMap(kind=>children(first(model,xsdNamespace,kind),xsdNamespace,'element'));
    definition = fields.find(item => (attr(item,'name') ?? attr(item,'ref')?.split(':').at(-1)) === key.name.localName);
    const limit = attr(definition,'maxOccurs') ?? '1';
    if (limit !== 'unbounded' && Number(limit) < 2) continue;
    if (repeating!==undefined) throw new Error('Nested repeating groups require separate XML mappings');
    repeating = index;
  }
  return repeating;
}

function discover(entries: Entries, workbook: Workbook): XmlMap[] {
  const model = readXlsxPackageGraph(entries);
  const {parts,profile} = inspectXlsxPackage(entries,model);
  const ns = profile.spreadsheetml as string;
  const links = (owner: string, role: string): string[] =>
    ((model.relationshipSets.find(set=>set.sourcePart===owner)?.relationships ?? []) as XmlLink[])
      .filter(link=>link.type===profile.documentRelationships+'/'+role&&link.targetMode==='Internal'&&entries.has(link.resolvedTarget))
      .map(link=>link.resolvedTarget);
  const read = (part: string) => documentRoot(processMarkupCompatibility(
    parseOoxmlXml(decodeOoxmlXmlSource(entries.get(part)!),part),SUPPORTED_XLSX_NAMESPACES));
  const maps = new Map<string,XmlMap>();
  for (const part of links(parts.workbook,'xmlMaps')) {
    const contents = read(part);
    if (contents?.name.localName !== 'MapInfo' || contents.name.namespaceUri !== ns) continue;
    const namespaces = mapNamespaces(contents);
    for (const item of children(contents,ns,'Map')) {
      const id=attr(item,'ID'), rootName=attr(item,'RootElement'), schemaId=attr(item,'SchemaID');
      if (!id || !schemaId || !rootName) continue;
      if (maps.has(id)) throw new Error('Duplicate XML mapping ID: '+id);
      const schema = children(contents,ns,'Schema').find(item=>attr(item,'ID')===schemaId);
      const embedded = first(schema,xsdNamespace,'schema');
      const append = ['true','1'].includes(attr(item,'Append')??'0');
      maps.set(id,{ id,rootName,part,schemaId,namespace:attr(schema,'Namespace')??attr(embedded,'targetNamespace')??'',
        name:attr(item,'Name')??rootName,schema:embedded,namespaces,bindings:[],
        ...(append?{error:'This map appends data, which requires expanding the authored table range'}:{}) });
    }
  }
  const register = (descriptor: XmlElement | undefined, binding: Omit<Binding,'xpath'|'type'>, table: boolean) => {
    const id = attr(descriptor,'mapId');
    const map = id && maps.get(id);
    const xpath = attr(descriptor,'xpath');
    if (!map || !xpath) return;
    const type = attr(descriptor,'xmlDataType') ?? 'string';
    try {
      const path = parsePath(xpath,map.namespaces);
      if (path[0]!.name.localName !== map.rootName.split(':').at(-1) || path[0]!.name.namespaceUri !== map.namespace)
        throw new Error('Binding root does not match the XML map');
      const repeat = repeatStep(map,path);
      if (table ? repeat===undefined : repeat!==undefined)
        throw new Error(table ? 'No repeating XML ancestor declared in the embedded schema' : 'A repeated XML field cannot target a single cell');
      map.bindings.push({...binding,xpath,type,path,repeat});
    } catch (error) { map.bindings.push({...binding,xpath,type,error:error instanceof Error?error.message:String(error)}) }
  };
  for (const [sheetId,sheet] of workbook.worksheets) {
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
  for (let index=1; node && index<until; index++) node = atMostOne(matchElements(node,path[index]!),xpath);
  return node;
}

function valueAt(parent: XmlElement, path: PathPart[], xpath: string) {
  let element: XmlElement | undefined = parent;
  for (const step of path) {
    if (!element) return undefined;
    if (step.attribute) return getOoxmlAttribute(element,step.name.namespaceUri,step.name.localName) as string | undefined;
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
  const start=sheetAddress(binding.first)!;
  const end=sheetAddress(binding.last)!;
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
    const path = binding.path!;
    let values: (string|undefined)[] = [];
    if (binding.repeat===undefined) values = [valueAt(root,path.slice(1),binding.xpath)];
    else {
      const parent = parentFor(root,path,binding.repeat,binding.xpath);
      if (parent) values = matchElements(parent,path[binding.repeat]!).map(element=>valueAt(element,path.slice(binding.repeat!+1),binding.xpath));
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
  if (content.kind==='error') throw new Error('The mapped cell contains an error: '+cell!.reference);
  if (content.kind==='sharedString') return workbook.sharedStrings[content.index!]?.text;
  if (content.kind==='inlineString') return (content.value as {text:string}).text;
  if (content.kind==='date') return content.iso;
  const raw = content.value;
  if (typeof raw!=='boolean'&&typeof raw!=='number'&&typeof raw!=='string') return undefined;
  return String(typedValue(String(raw),binding.type,binding.xpath));
}

function makeExport(map: XmlMap, workbook: Workbook) {
  const origin = map.bindings[0]!.path![0]!.name;
  const root = ooxmlElement(origin) as XmlElement;
  const doc = { kind:'document', declaration:{version:'1.0',encoding:'UTF-8'}, children:[root] };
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
      known = ooxmlElement(step.name) as XmlElement;
      items.set(key,known);
    } else {
      known = matchElements(parent,step)[0];
      if (known) return known;
      known = ooxmlElement(step.name) as XmlElement;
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
    const path = binding.path!;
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
      if (!path.at(-1)!.attribute) {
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
  const schema = cloneOoxmlNode(map.schema) as XmlElement;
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
  const maps = discover(entries,workbook);
  if (request.action===undefined) return { maps:maps.map(({schema,namespaces,bindings,...map})=>({
    ...map, available: Boolean(schema && !map.error && bindings.length && !bindings.some(item=>item.error)),
    bindings: bindings.map(({path,repeat,...binding})=>binding),
  })) };
  const selected = maps.find(map=>map.id===request.mapId);
  if (!selected?.schema || selected.error || !selected.bindings.length || selected.bindings.some(item=>item.error))
    throw new Error('The selected XML map has no usable embedded schema or complete worksheet bindings');
  const schema = standaloneSchema(selected);
  const { validateEmbeddedXmlSchema } = await import('@mokrew/document/opc/ooxml/schemaValidation');
  if (request.action==='import') {
    const planned = prepareImport(selected,request.base64);
    validateEmbeddedXmlSchema(schema,decodeOoxmlXmlSource(Buffer.from(request.base64 as string,'base64')));
    return planned;
  }
  if (request.action==='export') {
    const data = makeExport(selected,workbook);
    validateEmbeddedXmlSchema(schema,data.xml);
    return data;
  }
  throw new Error('Invalid XML mapping action');
}
