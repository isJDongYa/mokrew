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
import { optionalField, omitUndefined } from '@mokrew/contracts/field-values';
import { localQueryTitle, readLocalQuery } from './localQuery.js';
import type { WorkbookDataSourceRecord, WorkbookPackagePart, WorkbookPackageRelationship } from '@mokrew/contracts/spreadsheet-package';
import { childOoxmlElements, decodeOoxmlXmlSource, getOoxmlAttribute, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { parseXlsxFormula, serializeXlsxFormula, visitXlsxFormula } from '@mokrew/document/xlsx/formula-language';
import { missingWorkbookPath } from './externalLinkExtensions.js';
import { parseXlsxScenarios } from './worksheetReview.js';

type Entries = ReadonlyMap<string, Uint8Array>;
type Relationship = WorkbookPackageRelationship;
type Profile = { spreadsheetml: string; relationshipAttributes: string; documentRelationships: string };
type Layout = { workbook: string; sheets: readonly { partPath: string; name: string }[] };
import type { OoxmlXmlNode as XmlNode, OoxmlXmlElement as XmlElement } from '@mokrew/document/opc/ooxml/index';

const schemaNamespace = 'http://www.w3.org/2001/XMLSchema';
const mashupNamespace = 'http://schemas.microsoft.com/DataMashup';
const modelContent = 'application/vnd.openxmlformats-officedocument.model+data';
const isElement = (node: XmlNode): node is XmlElement => node.kind === 'element';
const attr = (node: XmlElement | undefined, name: string, namespace = ''): string | undefined =>
  getOoxmlAttribute(node, namespace, name);
const raw = (node: XmlElement | undefined): string | undefined => node?.children
  .filter(child => child.kind === 'text' || child.kind === 'cdata').map(child => child.value ?? '').join('');
const flag = (node: XmlElement, name: string, fallback = false) => {
  const value = attr(node,name);
  return value === undefined ? fallback : value === 'true' || value === '1';
};
const optionalNumber = (source: string | undefined) => source && /^\d+$/u.test(source) && Number.isSafeInteger(Number(source)) ? Number(source) : undefined;

function externalBookName(target: string | undefined, fallback: string) {
  if (!target) return fallback;
  const leaf = target.split(/[?#]/u,1)[0]?.split(/[/\\]/u).filter(Boolean).at(-1);
  if (!leaf) return target;
  try { return decodeURIComponent(leaf) } catch { return leaf }
}

export function inspectWorkbookDataSources(entries: Entries, relationships: readonly Relationship[], parts: readonly WorkbookPackagePart[], layout: Layout,
  profile: Profile, signal?: AbortSignal): WorkbookDataSourceRecord[] {
  const ns = profile.spreadsheetml;
  const role = (value: string) => profile.documentRelationships + '/' + value;
  const rootCache = new Map<string,XmlElement | undefined>();
  const rows: WorkbookDataSourceRecord[] = [];
  const bySource = new Map<string,Relationship[]>();
  for (const relationship of relationships) {
    const group = bySource.get(relationship.source) ?? [];
    if (!bySource.has(relationship.source)) bySource.set(relationship.source,group);
    group.push(relationship);
  }
  const internal = (rel: Relationship) => rel.mode === 'Internal' && !rel.issue;
  const workbookLinks = bySource.get(layout.workbook) ?? [];
  const sheetByPart = new Map(layout.sheets.map(sheet => [sheet.partPath,sheet.name]));
  const modelParts = new Map(parts.filter(part => part.contentType?.toLowerCase() === modelContent).map(part => [part.path,part]));
  const powerQueryConnections = new Set<string>();
  const foundTables = new Map(relationships.flatMap(rel => {
    const sheet = sheetByPart.get(rel.source);
    return sheet && rel.type === role('table') && internal(rel) ? [[rel.resolved,sheet] as const] : [];
  }));
  function root(part: string): XmlElement | undefined {
    if (!rootCache.has(part)) {
      signal?.throwIfAborted();
      const bytes = entries.get(part);
      const document = bytes && parseOoxmlXml(decodeOoxmlXmlSource(bytes),part);
      const contents = document ? processMarkupCompatibility(document,SUPPORTED_XLSX_NAMESPACES) : undefined;
      const candidate = contents?.children.find(isElement);
      rootCache.set(part,candidate?.name.namespaceUri === ns ? candidate : undefined);
    }
    return rootCache.get(part);
  }
  const kids = (node: XmlElement | undefined, name: string): XmlElement[] => node ? childOoxmlElements(node,ns,name) : [];
  const child = (node: XmlElement | undefined, name: string) => kids(node,name)[0];
  const binding = (node: XmlElement, part: string, title: string, sheet: string | undefined, reference: string | undefined) => {
    const xpath = attr(node,'xpath');
    if (xpath !== undefined) rows.push({ kind:'xml-binding',part,...omitUndefined({title,sheet,reference,value:xpath,
      dataType:attr(node,'xmlDataType'),connection:attr(node,'mapId') })});
  };

  function mapInfo(part: string) {
    const bytes = entries.get(part);
    if (!bytes) return;
    const source = decodeOoxmlXmlSource(bytes);
    const locations = new WeakMap<XmlElement,{ start: number; end: number }>();
    const native = parseOoxmlXml(source,part,{ locations });
    const contents = native.children.find(node => isElement(node) && node.name.namespaceUri === ns && node.name.localName === 'MapInfo');
    if (!contents || !isElement(contents)) return;
    for (const map of kids(contents,'Map')) {
      rows.push({ kind:'xml-map',part,title:attr(map,'Name') ?? part,...optionalField('reference', attr(map,'RootElement')),
        ...optionalField('connection', attr(map,'ID')), detail:[attr(map,'SchemaID'),attr(contents,'SelectionNamespaces')].filter((value): value is string => value !== undefined) });
    }
    for (const schema of kids(contents,'Schema')) {
      const element = childOoxmlElements(schema,schemaNamespace,'schema')[0];
      const location = element && locations.get(element);
      const xml = location ? source.slice(location.start,location.end) : undefined;
      rows.push({ kind:'xml-schema',part,title:attr(schema,'ID') ?? part,...optionalField('target', attr(schema,'SchemaRef')),
        ...optionalField('value', attr(schema,'Namespace')), ...(xml === undefined ? {} : { xml: xml.slice(0,32_768), bytes: Buffer.byteLength(xml,'utf8') }) });
    }
  }

  function worksheetAnalysis() {
    for (const sheet of layout.sheets) {
      const part = sheet.partPath;
      const contents = root(part);
      if (!contents || contents.name.localName !== 'worksheet') continue;
      const subtotal = (destination: string | undefined, formula: string) => {
        if (!/\bSUBTOTAL\s*\(/iu.test(formula)) return;
        let expression: ReturnType<typeof parseXlsxFormula>;
        try { expression = parseXlsxFormula(formula) } catch { return }
        visitXlsxFormula(expression,item => {
          if (item.kind !== 'call' || item.name !== 'SUBTOTAL' || !item.arguments?.length) return;
          const [method,...input] = item.arguments;
          if (!method) return;
          rows.push({ kind:'subtotal',part,title:'SUBTOTAL',sheet:sheet.name,...optionalField('reference', destination),
            dataType:serializeXlsxFormula(method),detail:input.map(argument => serializeXlsxFormula(argument)) });
        });
      };
      for (const row of kids(child(contents,'sheetData'),'row')) {
        signal?.throwIfAborted();
        for (const cell of kids(row,'c')) subtotal(attr(cell,'r'),raw(child(cell,'f')) ?? '');
      }
      const consolidation = child(contents,'dataConsolidate');
      if (consolidation) {
        const links = bySource.get(part) ?? [];
        const detail = kids(child(consolidation,'dataRefs'),'dataRef').map(ref => {
          const relId = attr(ref,'id',profile.relationshipAttributes);
          const link = links.find(relation => relation.id === relId);
          return [attr(ref,'name'),attr(ref,'sheet'),attr(ref,'ref'),link?.target].filter(Boolean).join(' · ');
        });
        rows.push({ kind:'consolidation',part,title:attr(consolidation,'function') ?? 'sum',sheet:sheet.name,detail });
      }
      const scenarios = parseXlsxScenarios(child(contents,'scenarios'),ns,part)

;
      for (const scenario of scenarios?.items ?? []) {
        rows.push({ kind:'scenario',part,title:scenario.name,sheet:sheet.name,...optionalField('reference', scenarios?.summaryRanges.join(' ')),
          detail:scenario.inputs.filter(item => !item.deleted && !item.undone).map(item => item.reference + ' · ' + item.value) });
      }
      for (const link of bySource.get(part) ?? []) {
        if (!internal(link) || link.type !== role('tableSingleCells')) continue;
        for (const cell of kids(root(link.resolved),'singleXmlCell')) {
          const field = child(child(cell,'xmlCellPr'),'xmlPr');
          if (field) binding(field,link.resolved,attr(child(cell,'xmlCellPr'),'uniqueName') ?? attr(cell,'r') ?? link.id,sheet.name,attr(cell,'r'));
        }
      }
    }

    for (const [part,sheet] of foundTables) {
      const table = root(part);
      for (const column of kids(child(table,'tableColumns'),'tableColumn')) {
        const mapped = child(column,'xmlColumnPr');
        if (mapped) binding(mapped,part,attr(column,'name') ?? part,sheet,attr(table,'ref'));
      }
    }
  }

  // Formula indices follow workbook declaration order, not relationship order.
  const referenceIds = kids(child(root(layout.workbook),'externalReferences'),'externalReference')
    .map(entry=>attr(entry,'id',profile.relationshipAttributes));
  function bookLink(link: Relationship, owner: XmlElement) {
    const part = link.resolved;
    const resourceLinks = bySource.get(part) ?? [];
    const target = (node: XmlElement) => resourceLinks.find(relationship =>
      relationship.type === profile.documentRelationships+'/externalLinkPath' &&
      relationship.id === attr(node,'id',profile.relationshipAttributes) && relationship.mode === 'External')?.target;
    const book = child(owner,'externalBook');
    const dde = child(owner,'ddeLink');
    const ole = child(owner,'oleLink');
    if (book) {
      const destination = target(book);
      const missing = resourceLinks.find(rel=>rel.id===attr(book,'id',profile.relationshipAttributes) &&
        rel.mode==='External' && rel.type===missingWorkbookPath);
      const title = externalBookName(destination ?? missing?.target,link.id);
      const index = referenceIds.indexOf(link.id);
      const names = kids(child(book,'sheetNames'),'sheetName').map(sheet => attr(sheet,'val') ?? '');
      const namesAndRanges = kids(child(book,'definedNames'),'definedName').map(item =>
        [attr(item,'name'), attr(item,'refersTo'), names[optionalNumber(attr(item,'sheetId')) ?? -1]].filter(Boolean).join(' · '));
      const sheets = kids(child(book,'sheetDataSet'),'sheetData');
      const available = sheets.some(sheet => kids(sheet,'row').some(row => kids(row,'cell').some(cell => child(cell,'v'))));
      rows.push({ kind:'external-book',part,title,...optionalField('target', destination),
        ...(index<0?{}:{externalReferenceId:'workbook:external-reference:'+index}),
        ...(missing?{pathMissing:true}:{}),detail:[...names,...namesAndRanges],
        cacheState:available ? 'saved' : 'unavailable' });
      for (const sheet of sheets) {
        const id = attr(sheet,'sheetId');
        const sheetName = names[optionalNumber(id) ?? -1] ?? id;
        for (const row of kids(sheet,'row')) {
          for (const cell of kids(row,'cell')) {
            signal?.throwIfAborted();
            rows.push({ kind:'external-cell',part,...omitUndefined({title,sheet:sheetName,reference:attr(cell,'r'),
              dataType:attr(cell,'t') ?? 'n',value:raw(child(cell,'v')) })});
          }
        }
      }
    }
    if (dde) {
      const service = attr(dde,'ddeService'), topic = attr(dde,'ddeTopic');
      for (const item of kids(child(dde,'ddeItems'),'ddeItem')) {
        const title = attr(item,'name') ?? '0';
        const values = child(item,'values');
        const rowCount = values ? optionalNumber(attr(values,'rows') ?? '1') : undefined;
        const columns = values ? optionalNumber(attr(values,'cols') ?? '1') : undefined;
        rows.push({ kind:'dde',part,title,detail:[...(service ? [service] : []),...(topic ? [topic] : [])],
          ...optionalField('rows', rowCount),...optionalField('columns', columns),cacheState:kids(values,'value').some(item => child(item,'val')) ? 'saved' : 'unavailable' });
        for (const [index,itemValue] of kids(values,'value').entries()) {
          signal?.throwIfAborted();
          const reference = columns ? (Math.floor(index / columns) + 1) + ',' + (index % columns + 1) : String(index + 1);
          rows.push({ kind:'dde-value',part,title,reference,dataType:attr(itemValue,'t') ?? 'n',...optionalField('value', raw(child(itemValue,'val'))) });
        }
      }
    }
    if (ole) {
      const title = attr(ole,'progId') ?? link.id;
      rows.push({ kind:'ole-link',part,title,...optionalField('target', target(ole)),cacheState:'unavailable',detail:kids(child(ole,'oleItems'),'oleItem').map(item => attr(item,'name') ?? '') });
    }
  }

  for (const link of workbookLinks) {
    if (!internal(link)) continue;
    const part = link.resolved;
    const model = modelParts.get(part);
    if (model) {
      rows.push({ kind:'data-model',part,title:part,...optionalField('dataType', model.contentType),bytes:model.bytes });
      continue;
    }
    if (link.type === role('xmlMaps')) {
      mapInfo(part);
      continue;
    }
    if (link.type === role('customXml')) {
      const bytes = entries.get(part);
      const source = bytes && decodeOoxmlXmlSource(bytes);
      if (bytes && source?.includes(mashupNamespace)) {
        const native = parseOoxmlXml(source,part);
        const element = native.children.find(isElement);
        if (element?.name.namespaceUri === mashupNamespace && element.name.localName === 'DataMashup') {
          rows.push({ kind:'power-query',part,title:'DataMashup',...optionalField('reference', attr(element,'sqmid')),bytes:bytes.length });
        }
      }
      continue;
    }
    if (![role('connections'),role('externalLink')].includes(link.type)) continue;
    const contents = root(part);
    if (!contents) continue;
    if (link.type === role('connections') && contents.name.localName === 'connections') {
      for (const source of kids(contents,'connection')) {
        const connection = attr(source,'id');
        const provider = attr(child(source,'dbPr'),'connection');
        // A foreign workbook may contain an absolute file name. Expose the
        // last component for identification only, never an authorized path.
        const textFile=attr(source,'type')==='6'?attr(child(source,'textPr'),'sourceFile'):undefined;
        const file=textFile?.split(/[?#]/u)[0]?.split(/[/\\]/u).pop();
        const textSourceName=file&&/^[^\u0000-\u001f:]{1,251}\.(csv|txt|tsv)$/iu.test(file)?file:undefined;
        if (connection && /(?:^|;)\s*Provider\s*=\s*Microsoft\.Mashup\.OleDb\.1(?=;|$)/iu.test(provider ?? '')) powerQueryConnections.add(connection);
        rows.push({ kind:'connection',part,...readLocalQuery(source),title:localQueryTitle(source) ?? attr(source,'name') ?? link.id,...optionalField('connection', attr(source,'id')),...optionalField('dataType', attr(source,'type')),
          ...(textSourceName?{textSourceName}:{}),
          ...optionalField('description', attr(source,'description')),
          ...optionalField('credentials', attr(source,'credentials')),...optionalField('signOn', attr(source,'singleSignOnId')),
          refresh:{ onLoad:flag(source,'refreshOnLoad'),background:flag(source,'background'),disabled:flag(source,'deleted') },
          detail:[attr(source,'description'),attr(source,'sourceFile'),attr(source,'odcFile')].filter((value): value is string => value !== undefined) });
      }
    }
    if (link.type === role('externalLink') && contents.name.localName === 'externalLink') bookLink(link,contents);
  }

  for (const link of relationships) {
    if (!internal(link) || link.type !== role('queryTable')) continue;
    const sheet = foundTables.get(link.source);
    if (!sheet) continue;
    const parent = root(link.source);
    const table = root(link.resolved);
    if (!table || table.name.localName !== 'queryTable' || parent?.name.localName !== 'table') continue;
    const tableFields = kids(child(child(table,'queryTableRefresh'),'queryTableFields'),'queryTableField');
    const connection = attr(table,'connectionId');
    rows.push({ kind:'query',part:link.resolved,...readLocalQuery(table),title:localQueryTitle(table) ?? attr(table,'name') ?? link.id,sheet,...optionalField('reference', attr(parent,'ref')),
      ...optionalField('dataType', connection && powerQueryConnections.has(connection) ? 'Power Query' : undefined),
      ...optionalField('connection', connection),refresh:{ onLoad:flag(table,'refreshOnLoad'),background:flag(table,'backgroundRefresh',true),
        disabled:flag(table,'disableRefresh') },
      detail:tableFields.map(item => [attr(item,'name'),attr(item,'tableColumnId') ?? attr(item,'id')].filter(Boolean).join(' · ')),
    });
  }
  worksheetAnalysis();
  return rows;
}
