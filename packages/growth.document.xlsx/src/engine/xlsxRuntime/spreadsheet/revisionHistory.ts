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
import type { OoxmlArchiveEntries } from '@mokrew/document/opc/ooxml/index';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { inspectXlsxPartTree, readXlsxPackageGraph } from '../opc/partTrees.js';
import { ooxmlContentTypeForPart, parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { sheetAddress, sheetRange } from '@mokrew/document/sheet-layout';
import { validPropertyDate } from '@mokrew/document/opc/ooxml/properties';
import { parseXlsxRichString } from './richText.js';
import { parseDifferentialFormat } from './styles.js';
import { freezeXlsxTree } from '../ast/workbookAst.js';

type SchemaProfile = { spreadsheetml: string; relationshipAttributes: string; documentRelationships: string };
type Inspection = { profile: SchemaProfile; parts: { workbook: string } };
type PackageModel = ReturnType<typeof parseOoxmlPackageModel>;
type Relationship = PackageModel['relationshipSets'][number]['relationships'][number];
type RevisionPart = { kind: 'headers' | 'log' | 'users'; path?: string; recordId?: string; reason: string };
type XmlNode = {
  kind: string; value?: string; name?: { namespaceUri?: string; localName: string };
};
type XmlElement = {
  kind: 'element'; name: { namespaceUri?: string; localName: string };
  attributes: { name: { namespaceUri?: string; localName: string }; value: string }[];
  children: XmlNode[];
};
export type XlsxRevisionCell = {
  reference?: string; type: string; value?: string; formula?: string;
  inlineText?: ReturnType<typeof parseXlsxRichString>;
  styleIndex?: number; cellMetadataIndex?: number; valueMetadataIndex?: number; phonetic?: boolean;
};
export type XlsxRevisionRecord = {
  id: string;
  kind: string;
  revisionId?: number;
  historicalSheetId?: number;
  sourceSheetId?: number;
  reference?: string;
  sourceReference?: string;
  before?: XlsxRevisionCell;
  after?: XlsxRevisionCell;
  beforeFormat?: ReturnType<typeof parseDifferentialFormat>;
  afterFormat?: ReturnType<typeof parseDifferentialFormat>;
  definition?: Readonly<{ formula?: string; oldFormula?: string }>;
  attributes: Readonly<Record<string, string>>;
  undo: readonly Readonly<Record<string, string>>[];
  changes: readonly XlsxRevisionRecord[];
};
type RevisionBatch = {
  id: string; author: string; dateTime: string; maxSheetId: number;
  minRevisionId?: number; maxRevisionId?: number; relationshipId: string; logPart?: string;
  sheetIds: readonly number[]; reviewedIds: readonly number[]; records: readonly XlsxRevisionRecord[];
};
export type XlsxWorkbookRevisionHistory = {
  headers?: { partPath: string; guid: string; lastGuid?: string; version: number; revisionId: number;
    shared: boolean; diskRevisions: boolean; history: boolean; trackRevisions: boolean; exclusive: boolean;
    keepChangeHistory: boolean; protected: boolean; preserveHistory: number };
  batches: readonly RevisionBatch[];
  usersPart?: string;
  users: readonly { id: number; guid: string; name: string; dateTime: string }[];
  issues: readonly RevisionPart[];
};
const contentType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';
const revisionPartType = {
  headers: { relationship: 'revisionHeaders', content: 'revisionHeaders+xml', root: 'headers' },
  log: { relationship: 'revisionLog', content: 'revisionLog+xml', root: 'revisions' },
  users: { relationship: 'usernames', content: 'userNames+xml', root: 'users' },
} as const;
const knownRecords = new Set(['raf', 'rcc', 'rcft', 'rcmt', 'rcv', 'rdn', 'rfmt', 'ris', 'rm', 'rqt', 'rrc', 'rsnm']);

function attributes(element: XmlElement): Readonly<Record<string, string>> {
  return Object.freeze(Object.fromEntries(element.attributes.filter(attribute => !attribute.name.namespaceUri)
    .map(attribute => [attribute.name.localName, attribute.value])));
}
function uint(value?: string): number | undefined {
  if (!value || !/^\+?\d+$/u.test(value)) return undefined;
  const number = Number(value);
  return number <= 0xFFFFFFFF ? number : undefined;
}
function int(value?: string): number | undefined {
  if (!value || !/^[+-]?\d+$/u.test(value)) return undefined;
  const number = Number(value);
  return number >= -0x80000000 && number <= 0x7FFFFFFF ? number : undefined;
}
function flag(value: string | undefined, fallback: boolean): boolean {
  return value === undefined ? fallback : value === '1' || value === 'true';
}
function child(element: XmlElement, namespace: string, name: string): XmlElement | undefined {
  return firstOoxmlElement(element, namespace, name);
}
function children(element: XmlElement, namespace: string, name?: string): XmlElement[] {
  return childOoxmlElements(element, namespace, name);
}
function text(element?: XmlElement): string | undefined {
  return element?.children.filter(node => node.kind === 'text' || node.kind === 'cdata').map(node => node.value ?? '').join('');
}
function revisionCell(cell: XmlElement | undefined, namespace: string, id: string): XlsxRevisionCell | undefined {
  if (!cell) return;
  const attr = attributes(cell);
  const inline = child(cell, namespace, 'is');
  const inlineText = inline && parseXlsxRichString(inline as OoxmlXmlElement, namespace, id);
  return Object.freeze({
    reference: attr.r, type: attr.t ?? 'n', formula: text(child(cell, namespace, 'f')),
    value: inlineText?.text ?? text(child(cell, namespace, 'v')),
    ...(inlineText && { inlineText }),
    ...(attr.s!==undefined && { styleIndex:uint(attr.s) }),
    ...(attr.cm!==undefined && { cellMetadataIndex:uint(attr.cm) }),
    ...(attr.vm!==undefined && { valueMetadataIndex:uint(attr.vm) }),
    ...(attr.ph!==undefined && { phonetic:flag(attr.ph,false) }),
  });
}

// P1 §18.11. Preserve source order. The move and row/column records
// use a repeating choice, while the other records use sequences.
const sequences: Record<string, readonly string[]> = {
  header:['sheetIdMap','reviewedList','extLst'], userInfo:['extLst'],
  rcc:['oc','nc','odxf','ndxf','extLst'], oc:['f','v','is','extLst'], nc:['f','v','is','extLst'],
  rfmt:['dxf','extLst'], rdn:['formula','oldFormula','extLst'], rsnm:['extLst'],
};
function validChildren(element: XmlElement, namespace: string) {
  const kind=element.name.localName;
  const elements=children(element,namespace);
  if (kind==='rrc' || kind==='rm') return elements.every(node=>['rcc','rfmt','undo'].includes(node.name.localName));
  const order=sequences[kind]??[];
  let previous=-1;
  for (const node of elements) {
    const index=order.indexOf(node.name.localName);
    if (index<=previous) return false;
    previous=index;
  }
  return true;
}
function logs(root: XmlElement, namespace: string, batch: string, path: string, issues: RevisionPart[]): XlsxRevisionRecord[] {
  function revision(element: XmlElement, id: string): XlsxRevisionRecord {
    const kind = element.name.localName;
    const attr = attributes(element);
    const issue = (reason: string) => issues.push({ kind:'log', path, recordId:id, reason });
    if (!validChildren(element,namespace)) issue('invalidRevisionChildren');
    for (const item of children(element,namespace)) {
      const key=item.name.localName;
      if (['undo','oc','nc'].includes(key) && !validChildren(item,namespace)) issue('invalidRevisionChildren');
      if (key==='oc' || key==='nc') {
        const { t,s,cm,vm,ph }=attributes(item);
        const inline=child(item,namespace,'is');
        if (![s,cm,vm].every(value=>optional(value,uint)) || !flagValid(ph)
          || (t==='inlineStr')!==Boolean(inline)
          || inline && (child(item,namespace,'v') || child(item,namespace,'f'))) issue('invalidRevisionCell');
      }
    }
    // Historic dxf fragments and name definitions belong to the revision,
    // independent of the workbook's current styles and formula bindings.
    function format(name: string) {
      const node=child(element,namespace,name);
      if (!node) return;
      try { return freezeXlsxTree(parseDifferentialFormat(node as OoxmlXmlElement,namespace)) }
      catch { issue('invalidRevisionFormat') }
    }
    const beforeFormat=kind==='rcc' && format('odxf');
    const afterFormat=kind==='rcc'?format('ndxf'):kind==='rfmt' && format('dxf');
    const definition=kind==='rdn' && Object.freeze({
      formula:text(child(element,namespace,'formula')), oldFormula:text(child(element,namespace,'oldFormula')),
    });
    const before = revisionCell(child(element, namespace, 'oc'), namespace, id + ':before');
    const after = revisionCell(child(element, namespace, 'nc'), namespace, id + ':after');
    return Object.freeze({
      id, kind, revisionId: uint(attr.rId), historicalSheetId: uint(attr.sId ?? attr.sheetId ?? attr.localSheetId),
      sourceSheetId: kind === 'rm' ? uint(attr.sourceSheetId) || uint(attr.sheetId) : undefined,
      reference: after?.reference ?? before?.reference ?? attr.ref ?? attr.cell ?? attr.sqref ?? attr.destination,
      sourceReference: attr.source, before, after, attributes: attr,
      ...(definition && { definition }), ...(beforeFormat && { beforeFormat }), ...(afterFormat && { afterFormat }),
      undo: Object.freeze(children(element, namespace, 'undo').map(attributes)),
      changes: Object.freeze(children(element, namespace).filter(item => knownRecords.has(item.name.localName))
        .map((item, index) => revision(item, id + ':' + index))),
    });
  }
  return children(root, namespace).filter(item => knownRecords.has(item.name.localName))
    .map((item, index) => revision(item, batch + ':' + index));
}

const flagNames: Record<string, readonly string[]> = {
  rcc:['odxf','xfDxf','s','dxf','quotePrefix','oldQuotePrefix','ph','oldPh','endOfListFormulaUpdate'],
  rdn:['customView','function','oldFunction','hidden','oldHidden'],
  rfmt:['xfDxf','s'], rrc:['eol','edge'], rcmt:['alwaysShow','old','hiddenRow','hiddenColumn'],
  raf:['applyNumberFormats','applyBorderFormats','applyFontFormats','applyPatternFormats','applyAlignmentFormats','applyWidthHeightFormats'],
};
const numberNames: Record<string, readonly string[]> = {
  rcc:['numFmtId'], rdn:['functionGroupId','oldFunctionGroupId','shortcutKey','oldShortcutKey'],
  rfmt:['start','length'], rcmt:['oldLength','newLength'], raf:['autoFormatId'],
};
const numbered = new Set(['rrc','rm','rsnm','ris','rcc','rdn','rcft']);
const boolFields = ['shared','diskRevisions','history','trackRevisions','exclusive','keepChangeHistory','protected'];
const guid = (value?:string) => !!value && /^\{[\da-f]{8}-(?:[\da-f]{4}-){3}[\da-f]{12}\}$/iu.test(value);
const optional = (value:string|undefined, parse:typeof uint) => value===undefined || parse(value)!==undefined;
const dateTime = (value?:string) => !!value && validPropertyDate(value.trim(), 'filetime');
const flagValid = (value?:string) => value===undefined || ['0','1','true','false'].includes(value);
const cell = (ref?:string) => !!ref && !!sheetAddress(ref);
function range(ref?:string) {
  if (!ref || ref.startsWith('=')) return false;
  const parsed = sheetRange(ref);
  return !!parsed && parsed.sheet===undefined;
}
const matched = (count:string|undefined, size:number) => count===undefined || uint(count)===size;

function checkLog(batch:RevisionBatch, issues:RevisionPart[], seen:Set<number>) {
  const sheets = new Set(batch.sheetIds);
  let previous:number|undefined;
  function validate(record:XlsxRevisionRecord) {
    const { kind, attributes:a, revisionId, historicalSheetId, sourceSheetId } = record;
    const issue = (reason:string) => issues.push({kind:'log',path:batch.logPart,recordId:record.id,reason});
    // A revision conflict can point back into another batch and the same
    // conflict can occur twice, in XML order (P1 §18.11.1.16).
    if (numbered.has(kind) && revisionId===undefined) issue('missingRevisionId');
    if (revisionId!==undefined && kind!=='rcft') {
      if (seen.has(revisionId)) issue('duplicateRevisionId');
      else if (previous!==undefined && revisionId<previous) issue('revisionOutOfOrder');
      if (batch.minRevisionId!==undefined && revisionId<batch.minRevisionId
        || batch.maxRevisionId!==undefined && revisionId>batch.maxRevisionId) issue('revisionOutsideHeader');
      previous=revisionId;
      seen.add(revisionId);
    }
    if (!flagValid(a.ua) || !flagValid(a.ra) || flagNames[kind]?.some(key=>!flagValid(a[key]))) issue('invalidRevisionFlag');
    if (numberNames[kind]?.some(key=>!optional(a[key],uint) || (kind==='rdn' && Number(a[key])>255))) issue('invalidRevisionNumber');
    // Insertions can introduce ids absent from the session's original map.
    if (kind==='ris') {
      if (historicalSheetId===undefined || historicalSheetId>=batch.maxSheetId
        || uint(a.sheetPosition)===undefined || a.name===undefined) issue('invalidSheetInsertion');
      else sheets.add(historicalSheetId);
    } else if (kind!=='rcv') {
      const needsSheet = kind!=='rdn' && kind!=='rcft' || a.sheetId!==undefined || a.localSheetId!==undefined;
      if (needsSheet && (historicalSheetId===undefined || !sheets.has(historicalSheetId))) issue('unmappedSheet');
    }
    if (kind==='rm' && (!optional(a.sourceSheetId,uint) || sourceSheetId===undefined || !sheets.has(sourceSheetId)))
      issue('unmappedSourceSheet');
    if (kind==='rrc' && !['insertRow','deleteRow','insertCol','deleteCol'].includes(a.action??'')
      || (kind==='rcv' || kind==='rcmt') && !['add','delete'].includes(a.action??(kind==='rcmt'?'add':'')))
      issue('invalidRevisionAction');
    if (kind==='rcc' && (!record.after || !cell(record.reference)
      || record.before?.reference!==undefined && !cell(record.before.reference))
      || kind==='rm' && (!range(a.source) || !range(a.destination))
      || ['raf','rqt','rrc'].includes(kind) && !range(a.ref)
      || kind==='rfmt' && !a.sqref?.trim().split(/\s+/u).every(range)
      || kind==='rcmt' && !cell(a.cell)) issue('invalidRevisionReference');
    if ((kind==='rcmt' || kind==='rcv') && !guid(a.guid)
      || kind==='rqt' && uint(a.fieldId)===undefined
      || kind==='rsnm' && (a.oldName===undefined || a.newName===undefined)
      || kind==='rdn' && a.name===undefined) issue('invalidRevisionRecord');
    for (const undo of record.undo) {
      const sid=uint(undo.sId);
      // §18.18.63 calls ST_RefA a cell. The only use, undo@dr, also
      // denotes a deleted range in §18.11.1.25. Preserve its exact spelling.
      if ((kind==='rrc' && ['insertRow','insertCol'].includes(a.action??''))
        || ['ref3D','array','v','nf','cs'].some(key=>!flagValid(undo[key]))
        || uint(undo.index)===undefined || !['ref','refError','area','areaError','computedArea'].includes(undo.exp??'')
        || !range(undo.dr) || undo.r!==undefined && !cell(undo.r)
        || undo.sId!==undefined && (sid===undefined || !sheets.has(sid))
        || undo.dn!==undefined && (undo.r!==undefined || undo.sId!==undefined)) issue('invalidUndo');
    }
    for (const item of record.changes) validate(item);
  }
  for (const record of batch.records) validate(record);
}

export function parseXlsxWorkbookRevisionHistory(entries: OoxmlArchiveEntries, inspection: Inspection): XlsxWorkbookRevisionHistory | undefined {
  const { profile, parts: { workbook } } = inspection;
  const { spreadsheetml: namespace } = profile;
  const model = readXlsxPackageGraph(entries);
  const relationshipBase = profile.documentRelationships;
  const issues: RevisionPart[] = [];
  const outgoing = new Map<string,readonly Relationship[]>(model.relationshipSets.map(set => [set.sourcePart,set.relationships] as const));
  function relationships(from: string, kind: keyof typeof revisionPartType): Relationship[] {
    return outgoing.get(from)
      ?.filter((item: Relationship) => item.type === relationshipBase + '/' + revisionPartType[kind].relationship) ?? [];
  }
  function part(relation: Relationship, kind: keyof typeof revisionPartType): { path: string; root: XmlElement } | undefined {
    const path = relation.resolvedTarget;
    try {
      const definition = revisionPartType[kind];
      if (!path || relation.targetMode !== 'Internal' || !entries.has(path)) throw new Error('unavailableInternalPart');
      if (ooxmlContentTypeForPart(model.contentTypes, path) !== contentType + definition.content) throw new Error('wrongContentType');
      const root = inspectXlsxPartTree(entries, path).children.find((node: XmlNode) => node.kind === 'element') as XmlElement | undefined;
      if (root?.name.namespaceUri !== namespace || root?.name.localName !== definition.root) throw new Error('wrongRoot');
      const forbidden = outgoing.get(path)?.some((item:Relationship) =>
        (item.type.startsWith(relationshipBase+'/') || item.type.startsWith('http://schemas.openxmlformats.org/package/2006/relationships/'))
        && !(kind==='headers' && item.type===relationshipBase+'/revisionLog'));
      if (forbidden) issues.push({kind,path,reason:'forbiddenRelationship'});
      return { path, root };
    } catch (error) {
      issues.push({ kind, path, reason: error instanceof Error ? error.message : String(error) });
    }
  }
  function unique(kind: 'headers' | 'users') {
    const candidates = relationships(workbook, kind);
    if (candidates.length > 1) issues.push({ kind, reason: 'tooManyRelationships' });
    return candidates[0] ? part(candidates[0], kind) : undefined;
  }
  const headerPart = unique('headers');
  const usersPart = unique('users');
  if (!headerPart && !usersPart && !issues.length) return;
  const userIds = new Set<number>();
  const infos = usersPart ? children(usersPart.root,namespace,'userInfo') : [];
  if (usersPart && (infos.length>256 || !matched(attributes(usersPart.root).count,infos.length)
    || infos.length!==children(usersPart.root,namespace).length))
    issues.push({kind:'users',path:usersPart.path,reason:'invalidUserCount'});
  const users = usersPart ? infos.flatMap(element => {
    const attr = attributes(element);
    const id = int(attr.id);
    if (id === undefined || !attr.guid || !guid(attr.guid) || attr.name === undefined || !attr.dateTime || !dateTime(attr.dateTime)) {
      issues.push({ kind: 'users', path: usersPart.path, reason: 'invalidUser' });
      return [];
    }
    if (!validChildren(element,namespace)) issues.push({kind:'users',path:usersPart.path,reason:'invalidUserChildren'});
    if (userIds.has(id)) issues.push({kind:'users',path:usersPart.path,reason:'duplicateUserId'});
    userIds.add(id);
    return [Object.freeze({ id, guid: attr.guid, name: attr.name, dateTime: attr.dateTime })];
  }) : [];
  const knownLogs = headerPart ? new Map(relationships(headerPart.path, 'log').map(item => [item.id, item])) : undefined;
  const links = new Set<string>(), paths = new Set<string>(), identities = new Set<string>();
  const revisions = new Set<number>();
  let previousMaximum:number|undefined;
  const batches: RevisionBatch[] = headerPart ? children(headerPart.root, namespace, 'header').flatMap((element, index) => {
    const attr = attributes(element);
    const id = attr.guid;
    const relationshipId = getOoxmlAttribute(element, profile.relationshipAttributes, 'id');
    const maxSheetId = uint(attr.maxSheetId);
    if (!id || !attr.dateTime || attr.userName === undefined || maxSheetId === undefined || !relationshipId) {
      issues.push({ kind: 'headers', path: headerPart.path, reason: 'invalidHeader' });
      return [];
    }
    const issue = (reason:string) => issues.push({kind:'headers',path:headerPart.path,recordId:id,reason});
    if (!validChildren(element,namespace)) issue('invalidHeaderChildren');
    if (!guid(id) || !dateTime(attr.dateTime) || identities.has(id.toUpperCase())) issue('invalidHeaderIdentity');
    identities.add(id.toUpperCase());
    const low = uint(attr.minRId), high = uint(attr.maxRId);
    if (!optional(attr.minRId,uint) || !optional(attr.maxRId,uint)
      || low!==undefined && high!==undefined && low>high
      || low!==undefined && previousMaximum!==undefined && low<=previousMaximum)
      issue('invalidRevisionInterval');
    previousMaximum = high;
    const relation = knownLogs?.get(relationshipId);
    if (links.has(relationshipId) || relation && paths.has(relation.resolvedTarget)) {
      issue('duplicateLogTarget');
      return [];
    }
    links.add(relationshipId);
    if (relation) paths.add(relation.resolvedTarget);
    const log = relation ? part(relation, 'log') : undefined;
    if (!relation) issues.push({ kind: 'log', path: headerPart.path, reason: 'missingLogRelationship' });
    const sheetMap = child(element, namespace, 'sheetIdMap');
    const sheetIds = sheetMap ? children(sheetMap, namespace, 'sheetId').flatMap(sheet => uint(attributes(sheet).val) ?? []) : [];
    if (!sheetIds.length || new Set(sheetIds).size !== sheetIds.length || sheetIds.some(sid=>sid>=maxSheetId)
      || sheetMap && (!matched(attributes(sheetMap).count,sheetIds.length) || children(sheetMap,namespace).length!==sheetIds.length)
      || children(element,namespace,'sheetIdMap').length!==1) {
      issues.push({ kind: 'headers', path: headerPart.path, reason: 'invalidSheetMap' });
    }
    const reviewed = child(element, namespace, 'reviewedList');
    const reviewedIds = reviewed ? children(reviewed, namespace, 'reviewed').flatMap(item => uint(attributes(item).rId) ?? []) : [];
    if (reviewed && (!reviewedIds.length || !matched(attributes(reviewed).count,reviewedIds.length)
      || children(reviewed,namespace).length!==reviewedIds.length || new Set(reviewedIds).size!==reviewedIds.length))
      issue('invalidReviewedList');
    let records: XlsxRevisionRecord[] = [];
    if (log) try { records = logs(log.root, namespace, id + ':' + index, log.path, issues) }
    catch (error) { issues.push({ kind: 'log', path: log.path, reason: error instanceof Error ? error.message : String(error) }) }
    if (log && records.length!==children(log.root,namespace).length)
      issues.push({kind:'log',path:log.path,reason:'unsupportedRevision'});
    const batch = Object.freeze({ id, author: attr.userName, dateTime: attr.dateTime, maxSheetId,
      minRevisionId: uint(attr.minRId), maxRevisionId: uint(attr.maxRId),
      relationshipId, logPart: log?.path, sheetIds: Object.freeze(sheetIds),
      reviewedIds: Object.freeze(reviewedIds), records: Object.freeze(records) });
    if (log) checkLog(batch,issues,revisions);
    return [batch];
  }) : [];
  const attr = headerPart && attributes(headerPart.root);
  if (headerPart && attr) {
    const issue = (reason:string) => issues.push({kind:'headers',path:headerPart.path,reason});
    if (!guid(attr.guid) || attr.guid?.toUpperCase()!==batches.at(-1)?.id.toUpperCase()
      || attr.lastGuid!==undefined && !guid(attr.lastGuid)) issue('invalidLatestHeader');
    if (!optional(attr.version,int) || !optional(attr.revisionId,uint) || !optional(attr.preserveHistory,uint)
      || boolFields.some(field=>!flagValid(attr[field]))) issue('invalidHeaderValue');
    if (knownLogs && [...knownLogs.keys()].some(id=>!links.has(id))) issue('unusedLogRelationship');
    if (batches.every(batch=>batch.logPart) && batches.some(batch=>batch.reviewedIds.some(id=>!revisions.has(id))))
      issue('unknownReviewedRevision');
  }
  const headers = attr && headerPart && Object.freeze({
    partPath: headerPart.path, guid: attr.guid ?? '', lastGuid: attr.lastGuid,
    version: int(attr.version) ?? 1, revisionId: uint(attr.revisionId) ?? 0,
    shared: flag(attr.shared, true), diskRevisions: flag(attr.diskRevisions, false),
    history: flag(attr.history, true), trackRevisions: flag(attr.trackRevisions, true),
    exclusive: flag(attr.exclusive, false), keepChangeHistory: flag(attr.keepChangeHistory, true),
    protected: flag(attr.protected, false), preserveHistory: uint(attr.preserveHistory) ?? 30,
  });
  return Object.freeze({ headers, batches: Object.freeze(batches),
    usersPart: usersPart?.path, users: Object.freeze(users), issues: Object.freeze(issues.map(issue => Object.freeze(issue))) });
}
