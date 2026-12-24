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
import type { WorkbookPackageIdentity, WorkbookPackageRelationship } from '@mokrew/contracts/spreadsheet-package';
import type { createNodeMeta } from '@mokrew/document/metadata/metadata';
import type { XlsxSourceSpan, XlsxXmlPart } from './xmlPart.js';

export type XlsxSourceFamily = 'strict' | 'transitional';
export type XlsxWorkbookSourceRoot = Readonly<{
  partPath: string;
  conformance: XlsxSourceFamily;
  identity: WorkbookPackageIdentity;
}>;
export type XlsxSourceRelationship = Readonly<WorkbookPackageRelationship & { sourceSpan?: XlsxSourceSpan }>;
export type XlsxPartRepresentation = 'xml-ast' | 'xml-source' | 'deferred-resource' | 'opaque';

type XlsxSourcePart = Readonly<{
  path: string;
  contentType?: string;
  sourceSha256?: string;
  compressedSha256?: string;
  declaration: 'Override' | 'Default' | 'container' | 'missing';
  incoming: number;
  representation: XlsxPartRepresentation;
  meta: ReturnType<typeof createNodeMeta>;
}>;

export type XlsxPackageSource = Readonly<{
  family: XlsxSourceFamily;
  identity: WorkbookPackageIdentity;
  workbookPart: string;
  standard: Readonly<{
    name: 'ECMA-376';
    profile: XlsxSourceFamily;
    editions: Readonly<{ part1: string; part2: string; part3: string; part4?: string }>;
  }>;
  parts: readonly XlsxSourcePart[];
  relationships: readonly XlsxSourceRelationship[];
  diagnostics: readonly XlsxSourceRelationship[];
  signatureParts: readonly string[];
  xmlParts: ReadonlyMap<string, XlsxXmlPart>;
}>;
