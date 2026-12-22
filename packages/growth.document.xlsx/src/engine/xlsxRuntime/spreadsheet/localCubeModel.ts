import type { OoxmlContentTypesModel } from '@mokrew/document/opc/ooxml/index';
import { readArchiveText } from '@mokrew/document/opc/opc/package';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, getOoxmlAttribute, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { formatXlsxCellReference, parseXlsxCellRangeReference } from './cellReference.js';

export const cubeNamespace = 'urn:mokrew:spreadsheet:local-cube:1';
// Require the whole profile to match. A provider marker alone never opts in.
const profiles = [
  { namespace: cubeNamespace, contentType: 'application/vnd.mokrew.xlsx-cube+xml', marker: 'Provider=Mokrew.InWorkbookCube;' },
  { namespace: 'https://echo.ink/spreadsheet/local-cube/1', contentType: 'application/vnd.echoink.xlsx-cube+xml', marker: 'Provider=EchoInk.InWorkbookCube;' },
];
const aggregations = ['sum', 'count', 'min', 'max', 'average'] as const;
type Scalar = string | number | boolean;
type Aggregate = typeof aggregations[number];
type SourceRange = { start: { row: number; column: number }; end: { row: number; column: number } };
type XmlElement = { name: { localName: string; namespaceUri: string }; children: unknown[] };
type PackageLinks = {
  contentTypes: unknown;
  relationshipSets: readonly {sourcePart?: string;relationships: readonly { type: string; targetMode: string; resolvedTarget: string }[]}[];
};
type WorkbookConnection = {
  connectionId: number; name: string; deleted: boolean; type?: number;
  source?: { kind: string; connectionString?: string };
};

export type CubeMember = {
  name: string; caption: string; group: string; order: number; parent?: CubeMember; level?: string; key?: string;
  properties: Map<string, Scalar>; measure?: {column: string; aggregate: Aggregate};
};

export type LocalCubeDefinition = {
  partPath: string; connectionName: string; connectionId: number; sheetName: string; reference: string; source: SourceRange;
  members: Map<string, CubeMember>; orderedMembers: readonly CubeMember[]; hierarchyColumns: Map<string, string>;
  sets: Map<string, CubeMember[]>; kpis: Map<string, Map<number, CubeMember>>; defaultMeasure: CubeMember;
};

type Fact = { coordinates: Map<string, CubeMember>; values: Map<CubeMember, number> };
export type LocalCube = LocalCubeDefinition & { facts: readonly Fact[] };
export const cubeKey = (value: string) => value.trim().toLowerCase();
const attr = (node: XmlElement, name: string) => getOoxmlAttribute(node, undefined, name) as string | undefined;
const children = (node: XmlElement, name: string) => childOoxmlElements(node, node.name.namespaceUri, name) as XmlElement[];
function required(node: XmlElement, name: string): string {
  const value = attr(node, name)?.trim();
  if (!value || value.length > 512) throw new TypeError(`Invalid local cube ${name}`);
  return value;
}
function unique<Key, Value>(items: Map<Key, Value>, key: Key, value: Value) {
  if (items.has(key)) throw new TypeError('Duplicate local cube identifier');
  items.set(key, value);
}

export function parseXlsxLocalCubeDefinitions(entries: ReadonlyMap<string, Uint8Array>, model: PackageLinks, workbookPath: string,
    connections: readonly WorkbookConnection[]): LocalCubeDefinition[] {
  const links = model.relationshipSets.find(({sourcePart}) => sourcePart === workbookPath)?.relationships ?? [];
  const definitions = new Map<string, LocalCubeDefinition[]>();
  const candidates = links.filter(({type}) => profiles.some(profile => type === `${profile.namespace}/workbook-cube`));
  // A duplicate beyond the bounded scan must not make the first binding look unique.
  if (candidates.length > 16) return [];
  const active = connections.filter(item => !item.deleted);
  for (const link of candidates) {
    const profile = profiles.find(item => link.type === `${item.namespace}/workbook-cube`)!;
    const partPath = link.resolvedTarget;
    const bytes = entries.get(partPath);
    if (link.targetMode !== 'Internal' || !bytes || bytes.length > 512 * 1024
        || ooxmlContentTypeForPart(model.contentTypes as OoxmlContentTypesModel, partPath) !== profile.contentType) continue;
    try {
      const xml = parseOoxmlXml(readArchiveText(entries, partPath), partPath, {maxDepth: 8, maxElements: 4096});
      if (xml.children.some((item: {kind: string}) => item.kind === 'doctype')) continue;
      const node = xml.children.find((item: {kind: string}) => item.kind === 'element') as XmlElement | undefined;
      if (node?.name.namespaceUri !== profile.namespace || node.name.localName !== 'cube') continue;
      const id = required(node, 'connectionId');
      if (!/^\+?\d+$/u.test(id)) continue;
      const primary = active.find(item => item.connectionId === Number(id));
      // P1 §18.13.1. A deleted connection can leave stale provider fields.
      // A Web, text or ODBC source cannot opt in by retaining the marker either.
      if (!primary || primary.source?.kind !== 'database' || primary.source.connectionString !== profile.marker
          || primary.type !== undefined && ![2,3,5,7,8].includes(primary.type)
          || active.some(other => other !== primary && cubeKey(other.name) === cubeKey(primary.name))) continue;
      const definition = parseDefinition(node, partPath, primary);
      const key = cubeKey(definition.connectionName);
      const matches = definitions.get(key) ?? [];
      matches.push(definition);
      definitions.set(key, matches);
    } catch { /* Invalid, ambiguous or detached declarations cannot activate a connection. */ }
  }
  return [...definitions.values()].flatMap(matches => matches.length === 1 ? matches : []);
}

function parseDefinition(root: XmlElement, partPath: string, connection: WorkbookConnection): LocalCubeDefinition {
  const sheetName = required(root, 'sheet');
  const reference = required(root, 'range');
  const source: SourceRange = parseXlsxCellRangeReference(reference);
  if (source.end.row <= source.start.row || source.end.row - source.start.row > 25_000
      || source.end.column - source.start.column >= 64) throw new RangeError('Local cube fact range exceeds supported size');
  const members = new Map<string, CubeMember>();
  const orderedMembers: CubeMember[] = [];
  const hierarchyColumns = new Map<string, string>();
  const knownMembers = (name: string): CubeMember => {
    const member = members.get(cubeKey(name));
    if (!member) throw new TypeError('Unknown local cube member');
    return member;
  };
  function addMember(node: XmlElement, group: string, measure?: CubeMember['measure']) {
    const name = required(node, 'name');
    const properties = new Map<string, Scalar>();
    for (const property of children(node, 'property')) {
      const raw = attr(property, 'value') ?? '';
      const type = attr(property, 'type') ?? 'text';
      const value = type === 'number' && raw.trim() ? Number(raw) : type === 'boolean' && ['0','1'].includes(raw) ? raw === '1' : raw;
      if (type === 'number' && (typeof value !== 'number' || !Number.isFinite(value))
          || type === 'boolean' && typeof value !== 'boolean' || !['text','number','boolean'].includes(type)) {
        throw new TypeError('Invalid typed local cube property');
      }
      unique(properties, cubeKey(required(property, 'name')), value);
    }
    const member: CubeMember = {name, caption: required(node, 'caption'), group, order: orderedMembers.length,
      properties, measure, key: attr(node, 'key'), level: attr(node, 'level')};
    unique(members, cubeKey(name), member);
    for (const alias of children(node, 'alias')) unique(members, cubeKey(required(alias, 'name')), member);
    orderedMembers.push(member);
    return member;
  }
  const hierarchies = children(root, 'hierarchy');
  if (!hierarchies.length || hierarchies.length > 24) throw new RangeError('Invalid local cube hierarchy count');
  for (const hierarchy of hierarchies) {
    const group = cubeKey(required(hierarchy, 'name'));
    if (group === '[measures]') throw new TypeError('Local cube hierarchy name is reserved');
    unique(hierarchyColumns, group, required(hierarchy, 'column'));
    const parents = new Map<CubeMember, string>();
    const keys = new Set<string>();
    for (const node of children(hierarchy, 'member')) {
      const member = addMember(node, group);
      const parent = attr(node, 'parent');
      if (parent) parents.set(member, parent);
      if (member.key !== undefined) {
        if (keys.has(member.key)) throw new TypeError('Duplicate local cube dimension key');
        keys.add(member.key);
      }
    }
    for (const [child, parent] of parents) {
      const ancestor = knownMembers(parent);
      if (ancestor.group !== child.group) throw new TypeError('Cross-hierarchy local cube parent');
      child.parent = ancestor;
    }
    for (const child of parents.keys()) {
      const visited = new Set<CubeMember>([child]);
      for (let parent = child.parent; parent; parent = parent.parent) {
        if (visited.has(parent) || visited.size >= 64) throw new TypeError('Invalid local cube hierarchy ancestry');
        visited.add(parent);
      }
    }
  }
  for (const node of children(root, 'measure')) {
    const aggregate = required(node, 'aggregate') as Aggregate;
    if (!aggregations.includes(aggregate)) throw new TypeError('Invalid local cube aggregate');
    addMember(node, '[measures]', {column: required(node, 'column'), aggregate});
  }
  const defaultMeasure = knownMembers(required(root, 'defaultMeasure'));
  if (!defaultMeasure.measure) throw new TypeError('Invalid local cube default measure');
  const sets = new Map<string, CubeMember[]>();
  for (const node of children(root, 'set')) {
    const name = cubeKey(required(node, 'name'));
    unique(sets, name, children(node, 'item').map(item => knownMembers(required(item, 'member'))));
  }
  const kpis = new Map<string, Map<number, CubeMember>>();
  for (const node of children(root, 'kpi')) {
    const items = new Map<number, CubeMember>();
    for (const item of children(node, 'component')) {
      const component = Number(required(item, 'number'));
      if (!Number.isInteger(component) || component < 1 || component > 6) throw new TypeError('Invalid local cube KPI component');
      unique(items, component, knownMembers(required(item, 'member')));
    }
    unique(kpis, cubeKey(required(node, 'name')), items);
  }
  return {partPath, connectionName: connection.name, connectionId: connection.connectionId, sheetName, reference, source,
    members, orderedMembers, hierarchyColumns, sets, kpis, defaultMeasure};
}

export function loadLocalCubeFacts(definition: LocalCubeDefinition, read: (address: string) => Scalar | undefined): LocalCube | undefined {
  const {start, end} = definition.source;
  const valueAt = (row: number, column: number) => read(formatXlsxCellReference({row, column}));
  const columns = new Map<string, number>();
  for (let column = start.column; column <= end.column; column++) {
    const heading = valueAt(start.row, column);
    if (typeof heading === 'string' && heading) {
      if (columns.has(heading)) return;
      columns.set(heading, column);
    }
  }
  const dimensions = [...definition.hierarchyColumns].map(([group, heading]) => ({group, column: columns.get(heading),
    keys: new Map(definition.orderedMembers.filter(member => member.group === group && member.key !== undefined)
      .map(member => [member.key, member]))}));
  const measures = definition.orderedMembers.filter(member => member.measure)
    .map(member => ({member, column: columns.get(member.measure!.column)}));
  if ([...dimensions, ...measures].some(item => item.column === undefined)) return;
  const sourceColumns = new Set([...dimensions, ...measures].map(item => item.column!));
  const facts: Fact[] = [];
  for (let row = start.row + 1; row <= end.row; row++) {
    const data = new Map<number, Scalar>();
    for (const column of sourceColumns) {
      const value = valueAt(row, column);
      if (value !== undefined && value !== '') data.set(column, value);
    }
    if (!data.size) continue;
    const coordinates = new Map<string, CubeMember>();
    for (const {group, column, keys} of dimensions) {
      const value = data.get(column!);
      const member = value === undefined ? undefined : keys.get(String(value));
      if (!member) return;
      coordinates.set(group, member);
    }
    const values = new Map<CubeMember, number>();
    for (const {member, column} of measures) {
      const value = data.get(column!);
      if (value === undefined) continue;
      if (typeof value !== 'number' || !Number.isFinite(value)) return;
      values.set(member, value);
    }
    facts.push({coordinates, values});
  }
  return {...definition, facts};
}
