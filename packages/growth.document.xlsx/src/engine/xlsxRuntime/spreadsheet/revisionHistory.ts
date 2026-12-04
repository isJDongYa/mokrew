import { readArchiveText } from '@mokrew/document/opc/opc/package';
import { ooxmlContentTypeForPart, parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseXlsxRichString } from './richText.js';

type SchemaProfile = { spreadsheetml: string; relationshipAttributes: string; documentRelationships: string };
type Inspection = { profile: SchemaProfile; parts: { workbook: string } };
type PackageModel = ReturnType<typeof parseOoxmlPackageModel>;
type Relationship = PackageModel['relationshipSets'][number]['relationships'][number];
type RevisionPart = { kind: 'headers' | 'log' | 'users'; path?: string; reason: string };
type XmlNode = {
  kind: string; value?: string; name?: { namespaceUri?: string; localName: string };
};
type XmlElement = {
  kind: 'element'; name: { namespaceUri?: string; localName: string };
  attributes: { name: { namespaceUri?: string; localName: string }; value: string }[];
  children: XmlNode[];
};
export type XlsxRevisionCell = { reference?: string; type: string; value?: string; formula?: string };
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
  return firstOoxmlElement(element, namespace, name) as XmlElement | undefined;
}
function children(element: XmlElement, namespace: string, name?: string): XmlElement[] {
  return childOoxmlElements(element, namespace, name) as XmlElement[];
}
function text(element?: XmlElement): string | undefined {
  return element?.children.filter(node => node.kind === 'text' || node.kind === 'cdata').map(node => node.value ?? '').join('');
}
function revisionCell(cell: XmlElement | undefined, namespace: string, id: string): XlsxRevisionCell | undefined {
  if (!cell) return;
  const attr = attributes(cell);
  const inline = child(cell, namespace, 'is');
  return Object.freeze({
    reference: attr.r, type: attr.t ?? 'n', formula: text(child(cell, namespace, 'f')),
    value: inline ? parseXlsxRichString(inline, namespace, id).text : text(child(cell, namespace, 'v')),
  });
}

function logs(root: XmlElement, namespace: string, batch: string): XlsxRevisionRecord[] {
  function revision(element: XmlElement, id: string): XlsxRevisionRecord {
    const kind = element.name.localName;
    const attr = attributes(element);
    const before = revisionCell(child(element, namespace, 'oc'), namespace, id + ':before');
    const after = revisionCell(child(element, namespace, 'nc'), namespace, id + ':after');
    return Object.freeze({
      id, kind, revisionId: uint(attr.rId), historicalSheetId: uint(attr.sId ?? attr.sheetId ?? attr.localSheetId),
      sourceSheetId: kind === 'rm' ? uint(attr.sourceSheetId) || uint(attr.sheetId) : undefined,
      reference: after?.reference ?? before?.reference ?? attr.ref ?? attr.cell ?? attr.sqref ?? attr.destination,
      sourceReference: attr.source, before, after, attributes: attr,
      undo: Object.freeze(children(element, namespace, 'undo').map(attributes)),
      changes: Object.freeze(children(element, namespace).filter(item => knownRecords.has(item.name.localName))
        .map((item, index) => revision(item, id + ':' + index))),
    });
  }
  return children(root, namespace).filter(item => knownRecords.has(item.name.localName))
    .map((item, index) => revision(item, batch + ':' + index));
}

export function parseXlsxWorkbookRevisionHistory(entries: Map<string, Uint8Array>, inspection: Inspection): XlsxWorkbookRevisionHistory | undefined {
  const { profile, parts: { workbook } } = inspection;
  const { spreadsheetml: namespace } = profile;
  const model = parseOoxmlPackageModel(entries);
  const relationshipBase = profile.documentRelationships;
  const issues: RevisionPart[] = [];
  function relationships(from: string, kind: keyof typeof revisionPartType): Relationship[] {
    return model.relationshipSets.find(set => set.sourcePart === from)?.relationships
      .filter((item: Relationship) => item.type === relationshipBase + '/' + revisionPartType[kind].relationship) ?? [];
  }
  function part(relation: Relationship, kind: keyof typeof revisionPartType): { path: string; root: XmlElement } | undefined {
    const path = relation.resolvedTarget;
    try {
      const definition = revisionPartType[kind];
      if (!path || relation.targetMode !== 'Internal' || !entries.has(path)) throw new Error('unavailableInternalPart');
      if (ooxmlContentTypeForPart(model.contentTypes, path) !== contentType + definition.content) throw new Error('wrongContentType');
      const root = parseOoxmlXml(readArchiveText(entries, path), path).children.find((node: XmlNode) => node.kind === 'element') as XmlElement | undefined;
      if (root?.name.namespaceUri !== namespace || root?.name.localName !== definition.root) throw new Error('wrongRoot');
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
  const users = usersPart ? children(usersPart.root, namespace, 'userInfo').flatMap(element => {
    const attr = attributes(element);
    const id = int(attr.id);
    if (id === undefined || !attr.guid || attr.name === undefined || !attr.dateTime) {
      issues.push({ kind: 'users', path: usersPart.path, reason: 'invalidUser' });
      return [];
    }
    return [Object.freeze({ id, guid: attr.guid, name: attr.name, dateTime: attr.dateTime })];
  }) : [];
  const knownLogs = headerPart ? new Map(relationships(headerPart.path, 'log').map(item => [item.id, item])) : undefined;
  const batches: RevisionBatch[] = headerPart ? children(headerPart.root, namespace, 'header').flatMap((element, index) => {
    const attr = attributes(element);
    const id = attr.guid;
    const relationshipId = getOoxmlAttribute(element, profile.relationshipAttributes, 'id');
    const maxSheetId = uint(attr.maxSheetId);
    if (!id || !attr.dateTime || attr.userName === undefined || maxSheetId === undefined || !relationshipId) {
      issues.push({ kind: 'headers', path: headerPart.path, reason: 'invalidHeader' });
      return [];
    }
    const relation = knownLogs?.get(relationshipId);
    const log = relation ? part(relation, 'log') : undefined;
    if (!relation) issues.push({ kind: 'log', path: headerPart.path, reason: 'missingLogRelationship' });
    const sheetMap = child(element, namespace, 'sheetIdMap');
    const sheetIds = sheetMap ? children(sheetMap, namespace, 'sheetId').flatMap(sheet => uint(attributes(sheet).val) ?? []) : [];
    if (!sheetIds.length || new Set(sheetIds).size !== sheetIds.length
      || sheetMap && uint(attributes(sheetMap).count) !== undefined && uint(attributes(sheetMap).count) !== sheetIds.length) {
      issues.push({ kind: 'headers', path: headerPart.path, reason: 'invalidSheetMap' });
    }
    const reviewed = child(element, namespace, 'reviewedList');
    const reviewedIds = reviewed ? children(reviewed, namespace, 'reviewed').flatMap(item => uint(attributes(item).rId) ?? []) : [];
    let records: XlsxRevisionRecord[] = [];
    if (log) try { records = logs(log.root, namespace, id + ':' + index) }
    catch (error) { issues.push({ kind: 'log', path: log.path, reason: error instanceof Error ? error.message : String(error) }) }
    return [Object.freeze({ id, author: attr.userName, dateTime: attr.dateTime, maxSheetId,
      minRevisionId: uint(attr.minRId), maxRevisionId: uint(attr.maxRId),
      relationshipId, logPart: log?.path, sheetIds: Object.freeze(sheetIds),
      reviewedIds: Object.freeze(reviewedIds), records: Object.freeze(records) })];
  }) : [];
  const attr = headerPart && attributes(headerPart.root);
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
