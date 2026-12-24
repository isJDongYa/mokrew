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
import { numbers } from '@mokrew/contracts/field-values';
import { pdfAccessPermissions } from '@mokrew/contracts/pdf-protection';
import { isBox } from '@mokrew/contracts/pdf-values';
import {
  choice, either, finite, flag, isObject, list, optional, reader, shape, strings, text, valuesOf,
} from '@mokrew/contracts/response-checks';
import type { PdfRedactionMark } from './office-pdf-redaction.js';
import type { PdfAnnotationImportPreview } from './pdf-annotation-import.js';
import type { PdfComparison } from './pdf-compare-dialog.js';
import type { PdfFormImportPreview } from './pdf-form-import-preview.js';
import type { PdfOcrResult } from './pdf-ocr-panel.js';
import type { PdfPageImportPreview } from './pdf-page-import-preview.js';
import type { Protection } from './pdf-protection.js';
import type { ScanExport, ScanPrepared, ScanPreview } from './pdf-scan-panel.js';
import type { TextSelection } from './pdf-text-output.js';

const statistics = { originalBytes: finite, outputBytes: finite, removed: finite };
export const readScanPreview = reader(shape<ScanPreview>({
  ...statistics, before: text, after: text, beforeSize: numbers, afterSize: numbers,
}), 'PDF scan preview');
export const readScanPrepared = reader(shape<ScanPrepared>({ ...statistics, edits: list(isObject) }), 'PDF scan edits');
export const readScanExport = reader(shape<ScanExport>({
  name: text, mimeType: text, base64: text, entries: strings, width: optional(finite), height: optional(finite),
}), 'PDF image export');

export const readOcrLanguages = reader(shape({ available: flag, languages: strings }), 'PDF OCR languages');
export const readOcrDrop = reader(shape({ candidateId: optional(text), total: finite }), 'PDF OCR count');
export const readOcrResult = reader(shape<PdfOcrResult>({
  candidateId: optional(text), pageNumber: finite, region: optional(isBox),
  runs: list(shape({
    lineId: optional(finite), text, rect: isBox, confidence: finite, confirmed: optional(flag), sensitive: optional(flag),
    review: optional(list(shape({ start: finite, end: finite, basis: text }))),
  })),
  coverage: optional(shape({ native: finite, existing: finite, images: finite, skippedNative: finite, overlap: optional(finite) })),
}), 'PDF OCR result');

export const readTextSelection = reader(shape<TextSelection>({
  pages: list(shape({
    page: finite, text,
    spans: list(shape({ text, sourceType: text, start: finite, end: finite, rect: numbers })),
  })),
  selected: numbers, skipped: list(shape({ page: finite })), complete: flag,
}), 'PDF text selection');
export const readSelectedPages = reader(numbers, 'PDF selected pages');

const annotation = {
  page: finite, reason: optional(text), name: optional(text), author: optional(text),
  subtype: text, reply: optional(text),
};
export const readAnnotationRows = reader(list(shape(annotation)), 'PDF annotations');
export const readAnnotationImport = reader(shape<PdfAnnotationImportPreview>({
  rows: list(shape({ ...annotation, result: choice('add', 'update', 'conflict') })), ready: flag, error: optional(text),
}), 'PDF annotation import');
export const readFormImport = reader(shape<PdfFormImportPreview>({
  format: text, error: optional(text), ready: flag,
  rows: list(shape({
    name: text, values: strings, current: optional(either(text, strings)),
    result: choice('matched', 'unmatched', 'unavailable', 'invalid'), masked: optional(flag), reason: optional(text),
  })),
}), 'PDF form import');

function rename(value: unknown): value is [string, string] {
  return strings(value) && value.length === 2;
}

export const readPageImport = reader(shape<PdfPageImportPreview>({
  pages: list(shape({ file: text, source: finite, destination: finite, label: text, width: finite, height: finite, rotation: finite })),
  summaries: list(shape({
    file: text, links: finite, bookmarks: finite, tagged: flag, renamed: list(rename),
    replacement: optional(shape({
      label: text, anchors: list(shape({ label: text })), widgets: strings, fields: strings,
      linked: strings, retained: strings, removed: strings,
    })),
  })),
  thumbnails: list(shape({ destination: finite, image: text })), more: flag,
}), 'PDF page import');

export const readCleanup = reader(shape({
  removals: list(shape({ category: text, name: text, pages: numbers })), skipped: finite,
}), 'PDF resource cleanup');
export const readAppearance = reader(shape({ before: text, preview: text, page: finite }), 'PDF redaction preview');
export const readRedactions = reader(shape({
  marks: list(shape<PdfRedactionMark>({ id: text, annotationId: text, page: finite, index: finite, rect: optional(isBox) })),
  hasLayers: optional(flag),
}), 'PDF redaction options');

export const readProtection = reader(shape<Protection>({
  encrypted: flag, certificateEncrypted: optional(flag),
  access: optional(shape({
    authenticatedAs: choice('user', 'owner'), method: choice('AESV4', 'AESV3', 'AESV2', 'RC4', 'Identity'),
    keyLengthBits: finite, encryptMetadata: flag, permissions: list(choice(...pdfAccessPermissions)),
    print: flag, printHigh: flag, copy: flag, assistive: optional(flag), modify: flag, annotate: flag, form: flag, assemble: flag,
  })),
  protection: optional(shape({ restricted: valuesOf(text) })),
}), 'PDF protection state');

const page = shape({ name: text, page: finite, total: finite, image: optional(text), width: finite, height: finite });
const words = list(shape({ text, box: isBox }));
const pair = shape({ changes: strings });
export const readComparison = reader(shape<PdfComparison>({
  original: page, comparison: page, difference: text, changedPixels: finite, totalPixels: finite,
  dimensionsChanged: flag, hasText: flag, changes: list(shape({ before: words, after: words })),
  alignment: optional(shape({ index: finite, pair, pairs: list(pair) })),
}), 'PDF comparison');
