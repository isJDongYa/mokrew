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
import {
  choice, either, finite, flag, isObject, list, nullable, optional, reader, shape, strings, text, type Check,
} from '@mokrew/contracts/response-checks';
import type {
  WorkbookAuthoredExtension, WorkbookCompatibilityLexical, WorkbookCompatibilityResource, WorkbookDataSourceRecord,
  WorkbookXmlValueCommand, WorkbookXmlMap, WorkbookEmbeddedImage, WorkbookEmbeddedObject, WorkbookPackageOverview, WorkbookPackagePart, WorkbookPackageRelationship,
  WorkbookPackageView, WorkbookSignature, WorkbookSourceRow, WorkbookSourceView, WorkbookZipEntry,
} from '@mokrew/contracts/spreadsheet-package';

const label = optional(text);
const count = optional(finite);
const password = optional(choice('legacy', 'modern'));
const overview = shape<WorkbookPackageOverview>({
  section: choice('overview'), identity: choice('xlsx', 'xlsm', 'xltx', 'xltm'), workbook: text, contentType: text,
  family: choice('strict', 'transitional'), working: flag, parts: finite, relationships: finite, issues: finite,
  physical: finite, signatures: finite, thumbnails: strings, macros: strings, properties: isObject,
  protection: shape({
    structure: flag, windows: flag, revisions: flag, workbookPassword: password,
    sheets: list(shape({
      name: text, sheet: flag, objects: flag, scenarios: flag, password,
      ranges: list(shape({ name: text, ranges: strings, password, descriptors: finite })),
    })),
  }),
});

const part = {
  path: text, contentType: label, bytes: finite, incoming: finite,
  declaration: choice('Default', 'Override', 'container', 'missing'),
};
const relationship = shape<WorkbookPackageRelationship>({
  source: text, part: text, id: text, type: text, mode: choice('Internal', 'External'), target: text, resolved: text,
  issue: optional(choice('missing-target', 'invalid-uri', 'missing-source')),
});
const zipEntry = shape<WorkbookZipEntry>({
  name: text, part: text, compression: finite, bytes: finite, compressedBytes: finite, crc32: finite, piece: count, last: optional(flag),
});
const signature = shape<WorkbookSignature>({
  origin: label, part: label, signingTime: label, timeFormat: label, status: choice('integrity-valid', 'invalid', 'unavailable'),
  reason: label, coverage: optional(list(shape({
    uri: label, part: label, status: choice('match', 'mismatch', 'unavailable'), transforms: strings,
    selectedIds: optional(strings), selectedTypes: optional(strings),
  }))),
  certificates: optional(list(shape({
    part: text, subject: label, issuer: label, fingerprint: label, validation: choice('untrusted', 'unavailable'), encoded: label,
  }))),
});
const resource = shape<WorkbookCompatibilityResource>({
  partPath: text, kind: choice('vba', 'activeX', 'python', 'external-code'), relationshipType: label, contentType: label,
  policy: choice('blocked-never-execute'),
});
const embedded = shape<WorkbookEmbeddedObject>({
  id: text, kind: choice('control', 'ole', 'note', 'legacy-drawing', 'ink', 'diagram', 'connection'),
  part: text, sheet: label, name: label, shape: label, cell: label, linkedCell: label, visibility: label,
  anchor: label, style: label, controlType: label, classId: label, persistence: label, progId: label,
  binaryBytes: count, description: label, relationships: list(relationship), fallback: label,
});
const image = { mediaType: choice('image/png', 'image/jpeg', 'image/gif', 'image/webp'), base64: text };
const embeddedImage = shape<WorkbookEmbeddedImage>({ section: choice('object-image'), ...image });
const thumbnail = shape({ section: choice('thumbnail'), ...image });
const location = { part: text, title: text, sheet: label, reference: label };
const extension = shape<WorkbookAuthoredExtension>({
  ...location, kind: choice('function', 'provenance', 'person', 'thread', 'survey', 'chart-access', 'table-access'),
  description: label, summary: label, source: label, license: label, details: optional(strings), decorative: optional(flag),
  functionSupport: optional(choice('recalculate', 'preserve-only', 'unknown', 'blocked')), functionVersion: label, functionDependency: label,
});
const dataSource = shape<WorkbookDataSourceRecord>({
  ...location, kind: choice('query', 'connection', 'external-book', 'external-cell', 'dde', 'dde-value', 'ole-link',
    'volatile', 'local-cube', 'subtotal', 'consolidation', 'scenario', 'power-query', 'data-model', 'xml-map', 'xml-schema', 'xml-binding'),
  dataType: label, value: label, target: label, externalReferenceId: label, pathMissing: optional(flag),
  localSpec: label, textSourceName: label, description: label, connection: label, credentials: label, signOn: label,
  cacheState: optional(choice('saved', 'unavailable')), refresh: optional(shape({ onLoad: flag, background: flag, disabled: flag })),
  detail: optional(strings), rows: count, columns: count, bytes: count, xml: label, valueType: optional(choice('b', 'n', 'e', 's')),
  dependencies: optional(list(shape({ sheetId: text, reference: text }))),
});
const lexical = shape<WorkbookCompatibilityLexical>({
  ...location, kind: choice('date-storage', 'calculation-reference', 'file-sharing', 'dynamic-filter', 'pivot-area', 'text-source'),
  details: list(shape({ key: text, value: text })),
});

// A row is meaningful only for its own section. Check the discriminator before scanning the page.
const pagination = { total: finite, offset: finite, pageSize: finite };
function page<S extends WorkbookPackageView['section'], Row>(section: S, check: Check<Row>) {
  return shape({ section: choice(section), ...pagination, rows: list(check) });
}
const packageView: Check<WorkbookPackageView> = either(
  overview, embeddedImage, thumbnail, page('parts', shape<WorkbookPackagePart>(part)), page('relationships', relationship),
  page('zip', zipEntry), page('signatures', signature), page('resources', resource), page('objects', embedded),
  page('unreferenced', shape({ ...part, reason: choice('unlinked', 'unreachable', 'relationship-part') })),
  page('extensions', extension), page('data-sources', dataSource), page('compatibility-lexicals', lexical),
);

const sourceRow = shape<WorkbookSourceRow>({
  category: choice('node', 'attribute', 'alternate', 'scope', 'unknown', 'removed'), name: text, qualifiedName: text,
  source: shape({ id: text, start: finite, end: finite, line: finite, column: finite }), value: label, cell: label,
  attribute: optional(shape({ owner: text, path: text, occurrence: finite, quote: text, length: finite })),
  element: optional(shape({ parent: label, path: text, occurrence: finite, length: finite })),
  choices: optional(list(shape({ requires: list(shape({ prefix: text, namespace: label })), supported: flag }))),
  selected: optional(either(finite, choice('fallback', null))),
  bindings: optional(list(shape({ prefix: text, namespace: text }))), directive: label,
});
const sourceView = shape<WorkbookSourceView>({
  parts: strings, part: text, partLength: finite, ...pagination, rows: list(sourceRow), diagnostic: label, revision: label,
  valueChunk: optional(shape({ value: text, offset: finite, length: finite })),
});

export const readPackage = reader(shape({ content: packageView }), 'workbook package response');
export const readEmbeddedImage = reader(shape({ content: embeddedImage }), 'workbook image response');
export const readSource = reader(shape({ content: sourceView }), 'workbook source response');
export const readDataSources = reader(shape({ rows: list(dataSource), total: count }), 'workbook data sources');

export const readXmlMaps = reader(list(shape<WorkbookXmlMap>({
  id: text, name: text, part: text, schemaId: text, rootName: text, namespace: text,
  available: flag, error: label, bindings: list(shape({
    name: text, part: text, sheet: text, sheetId: text, type: text, xpath: text, first: text, last: text, error: label,
  })),
})), 'workbook XML maps');

export const readXmlImport = reader(shape({
  matched: finite,
  commands: list(shape<WorkbookXmlValueCommand>({
    kind: choice('sheet.setCell'), sheet: text, cell: text, value: nullable(either(text, finite, flag)),
  })),
}), 'workbook XML import');
export const readXmlExport = reader(shape({ name: text, xml: text }), 'workbook XML export');
