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
export type WorkbookPackageIdentity = 'xlsx' | 'xltx' | 'xlsm' | 'xltm';
export type WorkbookPackagePart = { path: string; contentType?: string; bytes: number;
  declaration: 'Default' | 'Override' | 'container' | 'missing'; incoming: number };
export type WorkbookPackageRelationship = { source: string; part: string; id: string; type: string;
  mode: 'Internal' | 'External'; target: string; resolved: string; issue?: 'missing-target' | 'invalid-uri' | 'missing-source' };
export type WorkbookZipEntry = { name: string; part: string; compression: number; bytes: number;
  compressedBytes: number; crc32: number; piece?: number; last?: boolean };
export type WorkbookSignatureReference = { uri?: string; part?: string; status: 'match' | 'mismatch' | 'unavailable';
  transforms: string[]; selectedIds?: string[]; selectedTypes?: string[] };
export type WorkbookSignatureCertificate = { part: string; subject?: string; issuer?: string;
  fingerprint?: string; validation: 'untrusted' | 'unavailable'; encoded?: string };
export type WorkbookSignature = { origin?: string; part?: string; signingTime?: string; timeFormat?: string;
  status: 'integrity-valid' | 'invalid' | 'unavailable'; reason?: string;
  coverage?: WorkbookSignatureReference[]; certificates?: WorkbookSignatureCertificate[] };
export type WorkbookPasswordVerifier = 'legacy' | 'modern';
export type WorkbookProtection = { structure: boolean; windows: boolean; revisions: boolean; workbookPassword?: WorkbookPasswordVerifier;
  sheets: { name: string; sheet: boolean; objects: boolean; scenarios: boolean; password?: WorkbookPasswordVerifier;
    ranges: { name: string; ranges: string[]; password?: WorkbookPasswordVerifier; descriptors: number }[] }[] };
export type WorkbookPackageOverview = { section: 'overview'; identity: WorkbookPackageIdentity;
  workbook: string; contentType: string; family: 'strict' | 'transitional'; working: boolean;
  parts: number; relationships: number; issues: number; physical: number; signatures: number; thumbnails: string[];
  macros: string[]; properties: Record<string, unknown>; protection: WorkbookProtection };
export type WorkbookCompatibilityResource = { partPath: string; kind: 'vba' | 'activeX' | 'python' | 'external-code';
  relationshipType?: string; contentType?: string; policy: 'blocked-never-execute' };
export type WorkbookEmbeddedObject = { id: string; kind: 'control' | 'ole' | 'note' | 'legacy-drawing' | 'ink' | 'diagram' | 'connection';
  part: string; sheet?: string; name?: string; shape?: string; cell?: string; linkedCell?: string; visibility?: string;
  anchor?: string; style?: string; controlType?: string; classId?: string; persistence?: string; progId?: string;
  binaryBytes?: number; description?: string; relationships: WorkbookPackageRelationship[];
  fallback?: string };
export type WorkbookEmbeddedImage = { section: 'object-image'; mediaType: 'image/png' | 'image/jpeg' | 'image/gif' | 'image/webp'; base64: string };
export type WorkbookUnreferencedPart = WorkbookPackagePart & { reason: 'unlinked' | 'unreachable' | 'relationship-part' };
export type WorkbookAuthoredExtension = { kind: 'function' | 'provenance' | 'person' | 'thread' | 'survey' | 'chart-access' | 'table-access';
  part: string; title: string; sheet?: string; reference?: string;
  description?: string; summary?: string; source?: string; license?: string;
  details?: string[]; decorative?: boolean; functionSupport?: 'recalculate' | 'preserve-only' | 'unknown' | 'blocked'; functionVersion?: string; functionDependency?: string };
export type WorkbookDataSourceRecord = {
  kind: 'query' | 'connection' | 'external-book' | 'external-cell' | 'dde' | 'dde-value' | 'ole-link' | 'volatile'
    | 'local-cube' | 'subtotal' | 'consolidation' | 'scenario' | 'power-query' | 'data-model' | 'xml-map' | 'xml-schema' | 'xml-binding';
  part: string; title: string; sheet?: string; reference?: string; dataType?: string; value?: string; target?: string;
  externalReferenceId?: string; pathMissing?: boolean;
  localSpec?: string; textSourceName?: string; description?: string; connection?: string; credentials?: string; signOn?: string; cacheState?: 'saved' | 'unavailable'; refresh?: { onLoad: boolean; background: boolean; disabled: boolean };
  detail?: string[]; rows?: number; columns?: number; bytes?: number; xml?: string;
  valueType?: 'b' | 'n' | 'e' | 's'; dependencies?: { sheetId:string; reference:string }[];
};
export type WorkbookCompatibilityLexical = { kind: 'date-storage' | 'calculation-reference' | 'file-sharing' | 'dynamic-filter' | 'pivot-area' | 'text-source';
  part: string; title: string; sheet?: string; reference?: string; details: { key:string; value:string }[] };
export type WorkbookPackageSection = 'overview' | 'parts' | 'relationships' | 'zip' | 'signatures' | 'resources' | 'objects' | 'unreferenced' | 'extensions' | 'data-sources' | 'compatibility-lexicals';
type WorkbookPackagePage<Section, Record> = { section: Section; rows: Record[]; total: number; offset: number; pageSize: number };
export type WorkbookPackageView = WorkbookPackageOverview |
  WorkbookPackagePage<'parts', WorkbookPackagePart> |
  WorkbookPackagePage<'relationships', WorkbookPackageRelationship> |
  WorkbookPackagePage<'zip', WorkbookZipEntry> |
  WorkbookPackagePage<'signatures', WorkbookSignature> |
  WorkbookPackagePage<'resources', WorkbookCompatibilityResource> |
  WorkbookPackagePage<'objects', WorkbookEmbeddedObject> | WorkbookPackagePage<'unreferenced', WorkbookUnreferencedPart> |
  WorkbookPackagePage<'extensions', WorkbookAuthoredExtension> | WorkbookPackagePage<'data-sources', WorkbookDataSourceRecord> | WorkbookPackagePage<'compatibility-lexicals', WorkbookCompatibilityLexical> | WorkbookEmbeddedImage |
  (Omit<WorkbookEmbeddedImage,'section'> & {section:'thumbnail'});

export type WorkbookSourceSpan = { id: string; start: number; end: number; line: number; column: number };
export type WorkbookSourceBranch = { requires: { prefix: string; namespace?: string }[]; supported: boolean };
export type WorkbookSourceAttribute = { owner: string; path: string; occurrence: number; quote: string; length: number };
export type WorkbookSourceElement = { parent?: string; path: string; occurrence: number; length: number };
export type WorkbookSourceRow = { category: 'node' | 'attribute' | 'alternate' | 'scope' | 'unknown' | 'removed';
  name: string; qualifiedName: string; source: WorkbookSourceSpan; value?: string; cell?: string;
  attribute?: WorkbookSourceAttribute; element?: WorkbookSourceElement; choices?: WorkbookSourceBranch[]; selected?: number | 'fallback' | null;
  bindings?: { prefix: string; namespace: string }[]; directive?: string };
export type WorkbookSourceView = { parts: string[]; part: string; partLength: number;
  rows: WorkbookSourceRow[]; total: number; offset: number; pageSize: number; diagnostic?: string;
  revision?: string; valueChunk?: { value: string; offset: number; length: number } };

export type WorkbookXmlBinding = { name: string; part: string; sheet: string; sheetId: string; type: string;
  xpath: string; first: string; last: string; error?: string };
export type WorkbookXmlMap = { id: string; name: string; part: string; schemaId: string; rootName: string;
  namespace: string; available: boolean; error?: string; bindings: WorkbookXmlBinding[] };
export type WorkbookXmlValueCommand = { kind: 'sheet.setCell'; sheet: string; cell: string; value: string | number | boolean | null };
