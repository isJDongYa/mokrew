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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import type { XlsxMedia } from './mediaResources.js';
import type { VolatileDependencies } from './volatileDependencies.js';
import type { LocalCubeDefinition } from './localCubeModel.js';
import type { WorkbookAuthoredExtension, WorkbookCompatibilityLexical, WorkbookDataSourceRecord, WorkbookCompatibilityResource, WorkbookEmbeddedObject, WorkbookPackageOverview, WorkbookPackagePart, WorkbookPackageRelationship,
  WorkbookPackageView, WorkbookPasswordVerifier, WorkbookProtection, WorkbookSignature, WorkbookUnreferencedPart, WorkbookZipEntry } from '@mokrew/contracts/spreadsheet-package';
import { opcPartComparisonKey } from '@mokrew/document/opc/opc/package';
import { ooxmlContentTypeForPart, parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { inspectOoxmlDigitalSignatures } from '@mokrew/document/opc/ooxml/digitalSignatures';
import { inspectXlsxPackage } from './package.js';
import { inspectWorkbookEmbeddedObjects, workbookObjectImage } from './workbookEmbeddedObjects.js';
import { previewUnreferencedWorkbookParts } from './workbookPackageCleanup.js';
import { inspectWorkbookAuthoredExtensions } from './workbookExtensionInspection.js';
import { inspectWorkbookDataSources } from './workbookDataSourceInspection.js';
import { inspectWorkbookCompatibilityLexicals, type WorkbookCompatibilityAst } from './workbookCompatibilityLexicals.js';
import type { WorkbookExtensionAst, WorkbookExtensionWorksheet } from './workbookExtensionInspection.js';

const pageSize = 40;
type Entries = ReadonlyMap<string, Uint8Array>;
type ProtectionAst = Pick<WorkbookExtensionAst,'metadataCatalog'> & { workbook: import('./calculationTypes.js').CalendarWorkbook & { volatileDependencies?: VolatileDependencies; localCubes?: readonly LocalCubeDefinition[]; extensions?: { activeContent: readonly WorkbookCompatibilityResource[]; media?: XlsxMedia }; security: { protection: { lockStructure?: boolean; lockWindows?: boolean; lockRevision?: boolean; workbookVerifier?: { kind: WorkbookPasswordVerifier } } } };
  worksheets: ReadonlyMap<string, WorkbookExtensionWorksheet & import('./calculationTypes.js').CalculationSheet & { protection?: { sheet: boolean; objects: boolean; scenarios: boolean; verifier?: { kind: WorkbookPasswordVerifier } };
    protectedRanges?: readonly { name: string; ranges: readonly string[]; verifier?: { kind: WorkbookPasswordVerifier }; securityDescriptors: readonly string[] }[] }> } & WorkbookCompatibilityAst;

type OpcRelationship = { id: string; type: string; target: string; resolvedTarget: string;
  targetMode: 'Internal' | 'External'; diagnostic?: string };
type RelationshipSet = { sourcePart: string; relationshipPart: string; relationships: readonly OpcRelationship[] };
type XlsxPackage = ReturnType<typeof inspectXlsxPackage>;
type Report = { overview: WorkbookPackageOverview; parts: WorkbookPackagePart[]; relationships: WorkbookPackageRelationship[]; signatures: WorkbookSignature[]; relationshipSets: readonly RelationshipSet[];
  resources: readonly WorkbookCompatibilityResource[]; objects?: WorkbookEmbeddedObject[]; unreferenced?: WorkbookUnreferencedPart[]; extensions?: WorkbookAuthoredExtension[]; dataSources?: WorkbookDataSourceRecord[]; lexicals?: WorkbookCompatibilityLexical[]; layout: XlsxPackage['parts']; profile: XlsxPackage['profile'] };

function protectionOf(ast: ProtectionAst): WorkbookProtection {
  const active = ast.workbook.security.protection;
  const sheets = [...ast.worksheets.values()].filter(item => item.protection || item.protectedRanges?.length).map(item => ({
    name: item.name, sheet: Boolean(item.protection?.sheet), objects: Boolean(item.protection?.objects), scenarios: Boolean(item.protection?.scenarios), ...optionalField('password', item.protection?.verifier?.kind),
    ranges: (item.protectedRanges ?? []).map(range => ({ name: range.name, ranges: [...range.ranges],
      ...optionalField('password', range.verifier?.kind), descriptors: range.securityDescriptors.length })),
  }));
  return { structure: !!active.lockStructure, windows: !!active.lockWindows, revisions: !!active.lockRevision, ...optionalField('workbookPassword', active.workbookVerifier?.kind), sheets };
}

function buildReport(entries: Entries, physical: readonly WorkbookZipEntry[], ast: ProtectionAst): Report {
  const model = parseOoxmlPackageModel(entries);
  const { identity, contentType, profile, parts: layout } = inspectXlsxPackage(entries, model);
  const relationships: WorkbookPackageRelationship[] = [];
  const incoming = new Map<string, number>();
  for (const set of model.relationshipSets) {
    const source = set.sourcePart;
    for (const row of set.relationships) {
      let issue: WorkbookPackageRelationship['issue'];
      if (row.targetMode === 'Internal') {
        const target = itemAt(row.resolvedTarget.split(/[?#]/u, 1), 0);
        if (!entries.has(target)) issue = 'missing-target';
        else incoming.set(target, (incoming.get(target) ?? 0) + 1);
      } else if (row.diagnostic === 'invalid-external-uri') issue = 'invalid-uri';
      if (!issue && source && !entries.has(source)) issue = 'missing-source';
      relationships.push({ source, part: set.relationshipPart, id: row.id, type: row.type, mode: row.targetMode,
        target: row.target, resolved: row.resolvedTarget, ...(issue ? { issue } : {}) });
    }
  }
  const parts: WorkbookPackagePart[] = [];
  for (const [path, bytes] of entries) {
    const type = ooxmlContentTypeForPart(model.contentTypes, path);
    const declaration = path === '[Content_Types].xml' ? 'container' : model.contentTypes.overrideKeys?.has(opcPartComparisonKey(path))
      ? 'Override' : type ? 'Default' : 'missing';
    parts.push({ path, ...(type ? { contentType: type } : {}), bytes: bytes.length, declaration, incoming: incoming.get(path) ?? 0 });
  }
  const { signatures } = inspectOoxmlDigitalSignatures(entries, model);
  const overview: WorkbookPackageOverview = { section: 'overview', identity, contentType, family: profile.conformance, workbook: layout.workbook,
    working: false, parts: parts.length, relationships: relationships.length, issues: relationships.filter(item => item.issue).length,
    physical: physical.length, signatures: signatures.length, macros: model.specialParts.macros.map(String), thumbnails: [...new Set((ast.workbook.extensions?.media?.items??[])
      .flatMap(item=>item.role==='thumbnail'&&!item.issue&&item.partPath?[item.partPath]:[]))].sort(), properties: model.properties.core, protection: protectionOf(ast) };
  return { overview, parts, relationships, signatures, relationshipSets: model.relationshipSets, layout, profile, resources: ast.workbook.extensions?.activeContent ?? [] };
}

export function workbookPackageInspection(physical: readonly WorkbookZipEntry[]) {
  let cached: { entries: Entries; report: Report } | undefined;
  return (entries: Entries, working: boolean, request: Record<string, unknown>, ast: ProtectionAst, signal?: AbortSignal): WorkbookPackageView => {
    signal?.throwIfAborted();
    const { section, query } = request;
    if (cached?.entries !== entries) cached = { entries, report: buildReport(entries, physical, ast) };
    const report = cached.report;
    if (section === undefined || section === 'overview') return { ...report.overview, working };
    const offset = typeof request.offset === 'number' && Number.isSafeInteger(request.offset) ? Math.max(0, request.offset) : 0;
    const term = typeof query === 'string' ? query.slice(0, 512).trim().toLowerCase() : '';
    function page<Item extends object>(items: readonly Item[], match = (item: Item) => {
      for (const key in item) {
        if (Object.hasOwn(item,key) && String(item[key]).toLowerCase().includes(term)) return true;
      }
      return false;
    }) {
      const rows: Item[] = [];
      let total = 0;
      for (const item of items) {
        signal?.throwIfAborted();
        if (term && !match(item)) continue;
        if (total >= offset && rows.length < pageSize) rows.push(item);
        total++;
      }
      return { rows, total, offset, pageSize };
    }
    if (section === 'parts') return { section, ...page(report.parts) };
    if (section === 'relationships') return { section, ...page(report.relationships) };
    if (section === 'zip') return { section, ...page(physical) };
    if (section === 'signatures') return { section, ...page(report.signatures) };
    if (section === 'resources') return { section, ...page(report.resources) };
    if (section === 'data-sources') {
      const volatile = ast.workbook.volatileDependencies;
      const sources = report.dataSources ??= [
        ...(volatile?.topics.map((topic):WorkbookDataSourceRecord=>({
          kind:'volatile', part:volatile.partPath, title:topic.first, dataType:topic.type,
          value:topic.value, valueType:topic.valueType, detail:[...topic.arguments],
          reference:topic.dependencies.map(d=>d.sheetId.split(':').at(-1)+':'+d.reference).join(' · '),
          dependencies:topic.dependencies.map(d=>({...d})),
        })) ?? []),
        ...(ast.workbook.localCubes ?? []).map((cube): WorkbookDataSourceRecord => ({kind: 'local-cube', part: cube.partPath,
          title: cube.connectionName, sheet: cube.sheetName, reference: cube.reference, connection: String(cube.connectionId),
          dataType: 'OLAP', detail: [...cube.hierarchyColumns.values(), cube.defaultMeasure.name]})),
        ...inspectWorkbookDataSources(entries, report.relationships, report.parts, report.layout, report.profile, signal),
      ];
      return { section, ...page(sources, item => JSON.stringify(item).toLowerCase().includes(term)) };
    }
    if (section === 'compatibility-lexicals') {
      const rows = report.lexicals ??= inspectWorkbookCompatibilityLexicals(entries,report.relationships,report.layout,report.profile,
        ast,signal);
      return {section,...page(rows,item=>JSON.stringify(item).toLowerCase().includes(term))};
    }
    if (section === 'extensions') {
      const extensions = report.extensions ??= inspectWorkbookAuthoredExtensions(entries, report.relationships, report.profile, ast, signal);
      return { section, ...page(extensions) };
    }
    if (section === 'unreferenced') {
      const unreferenced = report.unreferenced ??= previewUnreferencedWorkbookParts(report, signal);
      return { section, ...page(unreferenced) };
    }
    if (section === 'objects' || section === 'object-image') {
      const objects = report.objects ??= inspectWorkbookEmbeddedObjects(entries, report.relationships, report.layout, report.profile,
        new Map(report.parts.map(part=>[part.path,part.contentType])),signal);
      if (section === 'object-image') return workbookObjectImage(entries, objects, request.part);
      return { section, ...page(objects, item => JSON.stringify(item).toLowerCase().includes(term)) };
    }
    throw new Error('请选择支持的工作簿封装视图');
  };
}
