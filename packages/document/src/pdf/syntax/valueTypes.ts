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
export interface PdfDictValue {
  kind: 'dict';
  entries: Record<string, PdfValue>;
  /** Binary string fields that must be emitted as hex strings in an authored dictionary. */
  hexStringKeys?: readonly string[];
}

export type PdfValue =
  | null
  | boolean
  | number
  | string
  | PdfNameValue
  | PdfRefValue
  | PdfKeywordValue
  | PdfDictValue
  | PdfStreamValue
  | PdfArrayValue;

export interface PdfNameValue {
  kind: 'name';
  value: string;
}

export interface PdfRefValue {
  kind: 'ref';
  objectNumber: number;
  generationNumber: number;
}

export interface PdfKeywordValue {
  kind: 'keyword';
  value: string;
}

export interface PdfStreamValue {
  kind: 'stream';
  dict: PdfDictValue;
  data: Buffer;
  source?: PdfStreamSource;
}

export interface PdfStreamSource {
  declaredLength: number;
  lineBreak: 'LF' | 'CRLF' | 'CR';
  objectSpan: PdfSourceSpan;
  dictionarySpan: PdfSourceSpan;
  streamKeywordSpan: PdfSourceSpan;
  dataSpan: PdfSourceSpan;
  endstreamSpan: PdfSourceSpan;
}

export interface PdfSourceSpan {
  startOffset: number;
  endOffset: number;
}

export type PdfArrayValue = PdfValue[];

export interface PdfIndirectReadOptions {
  trackSource?: boolean;
  maxDepth?: number;
  resolveStreamLength?: (reference: PdfRefValue, offset: number) => number | null;
}

export interface PdfIndirectObject {
  objectNumber: number;
  generationNumber: number;
  value: PdfValue;
}

export type PdfIndirectObjectSource = PdfInUseObjectSource | PdfCompressedObjectSource;

export interface PdfInUseObjectSource extends PdfObjectSourceBase {
  kind: 'in-use';
  offset: number;
  objectSpan: {
    startOffset: number;
    endOffset: number;
  };
}

export interface PdfObjectSourceBase {
  readonly syntaxSpan?: PdfSourceSpan;
  readonly valueSpan?: PdfSourceSpan;
  readonly duplicateKeys?: readonly { key: string; firstOffset: number; offset: number }[];
  objectNumber: number;
  generationNumber: number;
  revisionIndex: number;
  sectionIndex: number;
  sectionStartOffset: number;
  sectionKind: PdfXrefSectionKind;
  sectionSource: PdfXrefSectionSource;
}

export type PdfXrefSectionKind = 'table' | 'stream';

export type PdfXrefSectionSource =
  | { kind: 'startxref' }
  | { kind: 'linearized' }
  | { kind: 'previous'; fromOffset: number }
  | { kind: 'hybrid-reference'; tableOffset: number };

export interface PdfCompressedObjectSource extends PdfObjectSourceBase {
  kind: 'compressed';
  objectStreamNumber: number;
  objectStreamGenerationNumber: 0;
  objectStreamIndex: number;
  decodedSpan: {
    startOffset: number;
    endOffset: number;
  };
}

export interface PdfObjectReferenceIndex {
  edges: PdfObjectReference[];
  outgoing: Map<string, PdfObjectReference[]>;
  incoming: Map<string, PdfObjectReference[]>;
  unresolved: PdfObjectReference[];
}

export interface PdfObjectReference {
  source: 'object' | 'trailer';
  from: PdfRefValue | null;
  fromKey: string | null;
  to: PdfRefValue;
  toKey: string;
  path: string[];
  resolved: boolean;
}

export interface ParsedPdfPage extends PdfPageModel {
  inheritance: PdfPageInheritanceModel & {
    attributes: Record<'BleedBox'|'TrimBox'|'ArtBox', PdfPageInheritedAttributeSource>;
  };
  pageRef: PdfRefValue;
  bleedBox: number[];
  trimBox: number[];
  artBox: number[];
  userUnit: number;
}

export interface PdfPageInheritanceModel {
  ancestors: PdfRefValue[];
  attributes: Record<PdfPageInheritedAttributeName, PdfPageInheritedAttributeSource>;
}

export type PdfPageInheritedAttributeName = 'Resources' | 'MediaBox' | 'CropBox' | 'Rotate';

export interface PdfPageInheritedAttributeSource {
  defaultFrom?: 'CropBox' | 'MediaBox';
  objectType: 'Page' | 'Pages' | 'default';
  objectRef: PdfRefValue | null;
  inherited: boolean;
}

export interface PdfPageModel {
  userUnit?: number;
  pageNumber: number;
  pageRef: PdfRefValue | null;
  dict: PdfDictValue;
  resources: PdfDictValue;
  mediaBox: number[];
  cropBox: number[];
  rotation: 0 | 90 | 180 | 270;
  inheritance: PdfPageInheritanceModel;
  contents: PdfStreamValue[];
  blank?: boolean;
}

export interface PdfDocumentHeader {
  version: string;
  span?: PdfSourceSpan;
}

export interface PdfCrossReference {
  trailer: PdfDictValue;
  sections: PdfXrefSection[];
  revisions: PdfXrefRevision[];
  entries: Map<string, PdfXrefEntry>;
  repairs?: { kind: string; declaredOffset: number; recoveredOffset: number; span: PdfSourceSpan }[];
  ending?: {
    keywordOffset: number; endOffset: number; declaredOffset: number;
    selectedOffset?: number; tailBytes: number; incompleteAt?: number;
  };
}

export interface PdfXrefSection {
  kind: PdfXrefSectionKind;
  source: PdfXrefSectionSource;
  startOffset: number;
  trailer: PdfDictValue;
  entries: Map<string, PdfRawXrefEntry>;
  duplicateKeys?: readonly {key:string; firstOffset:number; offset:number}[];
  externalFile?: string;
}

export type PdfRawXrefEntry =
  | { kind: 'unknown'; objectNumber: number; generationNumber: 0; type: number; [key: string]: unknown }
  | { kind: 'free'; objectNumber: number; generationNumber: number; nextFreeObjectNumber: number }
  | { kind: 'in-use'; objectNumber: number; generationNumber: number; offset: number }
  | { kind: 'compressed'; objectNumber: number; generationNumber: 0; objectStreamNumber: number; objectStreamIndex: number };

export interface PdfXrefRevision {
  index: number;
  startOffset: number;
  previousOffset: number | null;
  trailer: PdfDictValue;
  sections: PdfXrefSection[];
  entryKeys: string[];
  linearized?: boolean;
}

export type PdfXrefEntry = PdfRawXrefEntry & { source: PdfXrefEntrySource };

export interface PdfXrefEntrySource {
  revisionIndex: number;
  sectionIndex: number;
  sectionStartOffset: number;
  sectionKind: PdfXrefSectionKind;
  sectionSource: PdfXrefSectionSource;
}

export interface PdfDocumentMutation {
  freedObjects?: readonly { objectNumber: number; generationNumber: number }[];
  objects: ReadonlyArray<{
    ref: PdfRefValue;
    value: PdfValue;
  }>;
  trailerEntries?: Record<string, PdfValue>;
}
