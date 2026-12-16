import { inspectXlsxPartTree } from '../opc/partTrees.js';
import { usesLegacyWorkbookConventions } from './workbookProducer.js';
import { serializeXlsxXmlTree } from '../opc/xmlPartBytes.js';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { OOXML_NAMESPACE, SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { validateOoxmlSchema } from '@mokrew/document/opc/ooxml/schemaValidation';
import { readXlsxFormulaSpace } from './formula.js';
import { sheetAddress, sheetRange } from '@mokrew/document/sheet-layout';
import { xmlMapBindingValidator, type XmlElement as Element } from './xmlMappedFields.js';

type Entries = ReadonlyMap<string, Uint8Array>;
type Inspection = {
  profile: { documentRelationships: string; spreadsheetml: string; conformance: 'strict' | 'transitional' };
  parts: { workbook: string; sheets: readonly { kind: string; partPath: string }[] };
};
type Graph = { contentTypes: unknown; relationshipSets: readonly { sourcePart: string;
  relationships: readonly {type: string; id: string; targetMode: string; resolvedTarget: string}[] }[] };
type Workbook = {
  connections: readonly {connectionId: number; name: string; deleted: boolean}[];
  externalReferences: readonly {relationshipId: string}[];
};
type Binding = { owner: string; path: string; role: string; element: Element; id: string };
const mime = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';
const roots = new Map([
  ['sheetMetadata','metadata'], ['volatileDependencies','volTypes'], ['connections','connections'], ['xmlMaps','MapInfo'], ['externalLink','externalLink'],
  ['queryTable','queryTable'], ['tableSingleCells','singleXmlCells'],
]);
const officeRole = /^(?:http:\/\/purl\.oclc\.org\/ooxml\/officeDocument|http:\/\/schemas\.openxmlformats\.org\/officeDocument\/2006)\/relationships\/(.+)$/u;
const attr = (node: Element | undefined, name: string): string | undefined => getOoxmlAttribute(node,'',name);
const children = (node: Element | undefined, name: string): Element[] =>
  node ? childOoxmlElements(node,node.name.namespaceUri,name) : [];
const child = (node: Element | undefined, name: string) => children(node,name)[0];

function unique<T>(seen: Set<T>, key: T, label: string, path: string) {
  if (seen.has(key)) throw new Error('Duplicate XLSX '+label+' '+key+' in '+path);
  seen.add(key);
}

// P1 §12.3.4, .6, .9, .10, .14, .19, .22. Resolve through the selected AST branch and
// actual relationship owners. Names such as xl/connections.xml are not fixed.
function bindings(entries: Entries, graph: Graph, {profile,parts}: Inspection): Binding[] {
  const sheets = new Set(parts.sheets.filter(sheet=>sheet.kind==='worksheet').map(sheet=>sheet.partPath));
  const owned = new Set<string>();
  const result: Binding[] = [];
  const tables = new Set<string>();
  for (const {sourcePart,relationships} of graph.relationshipSets) {
    const seen = new Set<string>();
    for (const link of relationships) {
      const role = officeRole.exec(link.type)?.[1];
      if (!role || (!roots.has(role) && role!=='table' && role!=='pivotCacheDefinition')) continue;
      const path = link.resolvedTarget;
      if (link.type!==profile.documentRelationships+'/'+role || link.targetMode!=='Internal' || !entries.has(path))
        throw new Error('XLSX '+role+' requires an internal target in the workbook conformance class: '+sourcePart+'#'+link.id);
      if (role==='table' || role==='tableSingleCells') {
        if (!sheets.has(sourcePart)) throw new Error('XLSX '+role+' owner must be a worksheet: '+sourcePart);
        if (role==='table') tables.add(path);
      } else if (role!=='queryTable' && role!=='pivotCacheDefinition' && sourcePart!==parts.workbook) {
        throw new Error('XLSX '+role+' owner must be the workbook: '+sourcePart);
      }
      // Multiple PivotTable parts may point at one cache definition.
      if (role==='pivotCacheDefinition' && sourcePart!==parts.workbook) continue;
      if (roots.has(role) || role==='table') {
        unique(owned,path,'data source target',sourcePart);
        if (role!=='externalLink' && role!=='table') unique(seen,role,'relationship',sourcePart);
        const expected = role==='xmlMaps' ? 'application/xml' : mime+role+'+xml';
        if (ooxmlContentTypeForPart(graph.contentTypes,path)!==expected)
          throw new Error('XLSX '+role+' content type must be '+expected+': '+path);
      }
      const tree = processMarkupCompatibility(inspectXlsxPartTree(entries,path),SUPPORTED_XLSX_NAMESPACES);
      const element = tree.children.find((node: {kind:string})=>node.kind==='element') as Element | undefined;
      if (element?.name.namespaceUri!==profile.spreadsheetml || element.name.localName!==(roots.get(role)??role))
        throw new Error('Invalid XLSX '+role+' root: '+path);
      result.push({owner:sourcePart,path,role,element,id:link.id});
    }
  }

  const external = new Set<string>();
  for (const {role,path,owner} of result) {
    if (role==='externalLink') external.add(path);
    if (role==='queryTable' && !tables.has(owner)) throw new Error('XLSX queryTable owner must be a table: '+owner);
  }
  for (const {sourcePart,relationships} of graph.relationshipSets) {
    if (!owned.has(sourcePart)) continue;
    for (const link of relationships) {
      if (!officeRole.test(link.type)) continue;
      if (tables.has(sourcePart) && link.type===profile.documentRelationships+'/queryTable') continue;
      if (external.has(sourcePart) && link.type===profile.documentRelationships+'/externalLinkPath') continue;
      throw new Error('Unexpected outgoing XLSX relationship: '+sourcePart+'#'+link.id);
    }
  }
  return result;
}

const dataTypes = new Set([...roots.keys(),'table'].filter(role=>role!=='xmlMaps').map(role=>mime+role+'+xml'));
function checkDataSourceOwnership(type: string, path: string, owned: ReadonlySet<string>) {
  if (dataTypes.has(type) && !owned.has(path)) throw new Error('XLSX unreferenced data source part: '+path);
}

function connectionUses(parts: Binding[]) {
  const users = new Map<number,Set<string>>();
  for (const {element,role,path} of parts) {
    const register = (node: Element | undefined, key='connectionId', required=false) => {
      const raw = attr(node,key);
      if (!required && raw===undefined) return;
      if (!raw || !/^\d+$/u.test(raw) || Number(raw)>0xFFFFFFFF)
        throw new Error('Invalid XLSX '+key+' in '+path);
      const id = Number(raw);
      // Zero denotes no connection for detached tables and worksheet-based caches.
      if (!required && id===0) return;
      if (!users.has(id)) users.set(id,new Set());
      users.get(id)!.add(path);
    };
    if (role==='queryTable') register(element,'connectionId',true);
    if (role==='table') register(element);
    if (role==='pivotCacheDefinition') {
      const source = child(element,'cacheSource');
      register(source,'connectionId',attr(source,'type')==='external');
    }
    if (role==='tableSingleCells') {
      for (const cell of children(element,'singleXmlCell')) register(cell,'connectionId',true);
    }
    if (role==='xmlMaps') {
      const bindings = new Set<string>(), files = new Set<string>();
      for (const map of children(element,'Map')) {
        const binding = child(map,'DataBinding');
        if (!binding) continue;
        // P1 §18.16.1 narrows the unsignedInt in the XSD and requires
        // uniqueness separately for the data source name and file name.
        const mode = Number(attr(binding,'DataBindingLoadMode'));
        if (!Number.isInteger(mode) || mode < 0 || mode > 4) throw new Error('Invalid XLSX DataBindingLoadMode in '+path);
        const name = attr(binding,'DataBindingName'), file = attr(binding,'FileBindingName');
        if (name!==undefined) unique(bindings,name,'DataBindingName',path);
        if (file!==undefined) unique(files,file,'FileBindingName',path);
        register(binding,'ConnectionID',['1','true'].includes(attr(binding,'FileBinding')??''));
      }
    }
  }
  return users;
}

export function requireUnusedConnection(entries: Entries, graph: Graph, inspection: Inspection, id: number) {
  const used = connectionUses(bindings(entries,graph,inspection)).get(id);
  if (used) throw new Error('XLSX connection '+id+' is still referenced by '+[...used].join(', '));
}

// P1 §18.13.6–13. These collections have optional counts. Compare an
// explicit count with the entries of the selected MCE branch only.
function validateConnectionRecords({path,element}: Binding) {
  for (const connection of children(element,'connection')) {
    const parameters = child(connection,'parameters');
    const tables = child(child(connection,'webPr'),'tables');
    const fields = child(child(connection,'textPr'),'textFields');
    for (const collection of [parameters,tables,fields]) {
      if (!collection) continue;
      const count = attr(collection,'count');
      if (count!==undefined && Number(count)!==childOoxmlElements(collection,element.name.namespaceUri,undefined).length)
        throw new Error('Invalid XLSX '+collection.name.localName+' count in '+path);
    }
    for (const parameter of children(parameters,'parameter')) {
      const kind = attr(parameter,'parameterType') ?? 'prompt';
      const values = ['integer','double','boolean','string'].filter(key=>attr(parameter,key)!==undefined);
      if ((kind==='value' ? values.length!==1 : values.length!==0) ||
          (kind==='cell' ? !attr(parameter,'cell') : attr(parameter,'cell')!==undefined) ||
          (kind!=='prompt' && attr(parameter,'prompt')!==undefined))
        throw new Error('Invalid XLSX parameter payload for '+kind+' in '+path);
    }
  }
}

function validateQuery({path,element}: Binding, table: Element) {
  const owner = Number(attr(table,'connectionId') ?? 0);
  if (owner && owner!==Number(attr(element,'connectionId')))
    throw new Error('XLSX queryTable and table have different connectionId values: '+path);
  const columns = children(child(table,'tableColumns'),'tableColumn');
  const range = sheetRange(attr(table,'ref') ?? '');
  if (!range || range.sheet || range.end.column-range.start.column+1!==columns.length)
    throw new Error('Invalid XLSX query result range: '+path);
  const fields = child(child(element,'queryTableRefresh'),'queryTableFields');
  const names = new Set<string>(), ids = new Set<number>(), linked = new Set<number>();
  const columnById = new Map(columns.map(column=>[Number(attr(column,'id')),column]));
  if (columnById.size!==columns.length) throw new Error('Duplicate XLSX query result column id in '+path);
  const pairs = new Map<number,number>();
  for (const field of children(fields,'queryTableField')) {
    const id = Number(attr(field,'id')), name = attr(field,'name');
    unique(ids,id,'query field id',path);
    if (name!==undefined) unique(names,name,'query field name',path);
    const key = Number(attr(field,'tableColumnId') ?? 0);
    if (key===0) continue;
    unique(linked,key,'query field tableColumnId',path);
    pairs.set(id,key);
    const column = columnById.get(key);
    if (!column || Number(attr(column,'queryTableFieldId')??id)!==id)
      throw new Error('XLSX query field '+id+' cannot resolve tableColumnId '+key+': '+path);
  }
  const referenced = new Set<number>();
  for (const column of columns) {
    const id = Number(attr(column,'queryTableFieldId') ?? 0);
    if (!id) continue;
    unique(referenced,id,'queryTableFieldId',path);
    if (!ids.has(id) || (pairs.has(id) && pairs.get(id)!==Number(attr(column,'id')))) throw new Error('Unresolved XLSX queryTableFieldId '+id+': '+path);
  }
}

// Only recognized CT_TableFormula nodes in the selected SpreadsheetML branch.
function tableFormulas(table: Element): Element[] {
  return children(child(table,'tableColumns'),'tableColumn').flatMap(column=>
    [...children(column,'calculatedColumnFormula'), ...children(column,'totalsRowFormula')]);
}

// The legacy XSD lacks the 2026 CT_TableFormula xml:space attribute. Validate
// it separately and omit only that attribute from a disposable schema copy.
// An external editor sometimes omits mc:Ignorable on its boolean autoFilter flag.
// Some files use an empty, connection-only FileBinding. The normal
// binding checks above still require an active connection and a known map.
// Supply that map's own schema to the legacy XSD validator on a copy only.
// Never invent a payload for an unbound map or change the authored part.
function connectionOnlyMap(entries: Entries, path:string, graph: Graph) {
  if(!usesLegacyWorkbookConventions(entries,graph))return entries.get(path)!;
  const tree=structuredClone(inspectXlsxPartTree(entries,path));
  const info=tree.children.find((item:{kind:string})=>item.kind==='element') as Element|undefined;
  if(!info || info.name.namespaceUri!==OOXML_NAMESPACE.spreadsheetml)return entries.get(path)!;
  let projected=false;
  for(const map of children(info,'Map')){
    const binding=child(map,'DataBinding');
    if(!binding || binding.children.length || attr(binding,'FileBinding')!=='true' ||
      attr(binding,'DataBindingLoadMode')!=='1'||!attr(binding,'ConnectionID')||binding.attributes.length!==3)continue;
    const schema=children(info,'Schema').find(s=>attr(s,'ID')===attr(map,'SchemaID'));
    const payload=schema?.children.find(node=>node.kind==='element' && node.name.namespaceUri==='http://www.w3.org/2001/XMLSchema' && node.name.localName==='schema');
    if(payload){binding.children.push(structuredClone(payload));projected=true}
  }
  return projected?serializeXlsxXmlTree(tree):entries.get(path)!;
}
function schemaInput(entries: Entries, {role,path,element}: Binding, graph:Graph): Uint8Array {
  if(role==='xmlMaps')return connectionOnlyMap(entries,path,graph);
  if (role!=='table') return entries.get(path)!;
  const ns = 'http://www.wps.cn/officeDocument/2017/etCustomData';
  const name = 'filterBottomFollowUsedRange';
  const flag = getOoxmlAttribute(child(element,'autoFilter'),ns,name);
  const projectFilter = ['0','1','true','false'].includes(flag??'');
  if (!projectFilter && !tableFormulas(element).some(f=>readXlsxFormulaSpace(f)!==undefined)) return entries.get(path)!;
  const tree = structuredClone(inspectXlsxPartTree(entries,path));
  const root = tree.children.find((node: {kind:string})=>node.kind==='element') as Element | undefined;
  if (!root) return entries.get(path)!;
  const filter = child(root,'autoFilter');
  if (projectFilter && filter) filter.attributes = filter.attributes.filter(a=>a.name.namespaceUri!==ns || a.name.localName!==name);
  for (const f of tableFormulas(root)) {
    if (readXlsxFormulaSpace(f)!==undefined)
      f.attributes = f.attributes.filter(a=>a.name.namespaceUri!==OOXML_NAMESPACE.xml || a.name.localName!=='space');
  }
  return serializeXlsxXmlTree(tree);
}

export function validateXlsxDataSources(entries: Entries, graph: Graph, inspection: Inspection, workbook: Workbook,
  boundTables: ReadonlyMap<string,{owner:string; id:string}>) {
  const parts = bindings(entries,graph,inspection);
  const paths = new Set(parts.map(part=>part.path));
  for (const path of entries.keys()) {
    if (path!=='[Content_Types].xml') checkDataSourceOwnership(ooxmlContentTypeForPart(graph.contentTypes,path),path,paths);
  }
  if (!parts.length) return;
  const external = new Set(workbook.externalReferences.map(item=>item.relationshipId));
  if (external.size!==workbook.externalReferences.length) throw new Error('Duplicate XLSX externalReference id');
  const active = new Set<number>(), names = new Set<string>();
  const connections = parts.find(p=>p.role==='connections')?.path ?? '';
  for (const connection of workbook.connections) {
    if (connection.deleted) continue;
    active.add(connection.connectionId);
    unique(names,connection.name,'active connection name',connections+'#'+connection.connectionId);
  }
  for (const [id,paths] of connectionUses(parts)) {
    if (!active.has(id)) throw new Error('Unresolved XLSX connectionId '+id+' in '+[...paths].join(', '));
  }
  const tableIds = new Set<number>(), displays = new Set<string>();
  const byPath = new Map(parts.map(p=>[p.path,p.element]));
  const info = parts.find(p=>p.role==='xmlMaps');
  const maps = xmlMapBindingValidator(info?.element,info?.path??'');
  const validate = [];
  const input = new Map<string,Uint8Array>();
  for (const part of parts) {
    const {role,path,owner,element} = part;
    if (role==='externalLink' && !external.has(part.id)) throw new Error('Unbound XLSX externalLink: '+path);
    if (role==='connections') validateConnectionRecords(part);
    if (role==='queryTable') validateQuery(part,byPath.get(owner)!);
    if (role==='table') {
      const binding = boundTables.get(path);
      if (!binding || binding.id!==part.id || binding.owner!==owner)
        throw new Error('XLSX table is not declared by its worksheet: '+path);
      unique(tableIds,Number(attr(element,'id')),'table id',path);
      const displayName = attr(element,'displayName');
      if (!displayName) throw new Error('Missing XLSX table displayName in '+path);
      unique(displays,displayName.toLowerCase(),'table displayName',path);
      const labels = new Set<string>();
      for (const column of children(child(element,'tableColumns'),'tableColumn')) {
        unique(labels,(attr(column,'name')??'').toLowerCase(),'table column name',path);
        const binding = child(column,'xmlColumnPr');
        if (binding) maps(binding,path,true);
      }
    }
    if (role==='tableSingleCells') {
      const cells = new Set<string>(), ids = new Set<number>();
      for (const cell of children(element,'singleXmlCell')) {
        unique(ids,Number(attr(cell,'id')),'singleXmlCell id',path);
        const address = sheetAddress(attr(cell,'r')??'');
        if (!address) throw new Error('Invalid XLSX singleXmlCell reference in '+path);
        unique(cells,address.row+','+address.column,'singleXmlCell target',path);
        const field = child(child(cell,'xmlCellPr'),'xmlPr');
        if (!field) throw new Error('Missing XLSX xmlPr in '+path);
        maps(field,path,false);
      }
    }
    if (roots.has(role) || role==='table') {
      input.set(path,schemaInput(entries,part,graph));
      validate.push({path,contentType:ooxmlContentTypeForPart(graph.contentTypes,path)});
    }
  }
  if (!validate.length) return;
  const {issues} = validateOoxmlSchema(input,validate,inspection.profile.conformance);
  if (issues.length) throw new Error(issues[0]!.part+': '+issues[0]!.detail);
}
