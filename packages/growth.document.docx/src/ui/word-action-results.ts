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
import { isList } from '@mokrew/contracts/field-values';
import { choice, finite, flag, isObject, list, nullable, optional, reader, shape, strings, text } from '@mokrew/contracts/response-checks';
import type { WordPositionChange } from '@mokrew/docx-shared/positions';
import type { WordImageLine } from './word-image-order.js';

const id = shape({ id:text });
const version = shape({ revision:finite });
const asset = shape({ base64:text, mime:text });
export const readWordAsset = reader(asset, 'DOCX resource');
export const readFont = reader(shape({ base64:text }), 'DOCX font');
export const readOpened = reader(id, 'opened document');
export const readRevision = reader(version, 'document revision');
export const readPath = reader(shape({ path:text }), 'saved document path');
export const readPaths = reader(shape({ paths:strings }), 'exported file paths');
export const readPreview = reader(shape({ content:isObject }), 'DOCX preview');
export const readDraft = reader(shape({ content:shape({ word:shape({ blocks:list(id) }) }) }), 'DOCX draft');
export const readSaved = reader(shape({ name:text, path:text }), 'saved document');
export const readTarget = reader(nullable(shape({ path:text, version:text, revision:finite })), 'replacement target');
export const readExtension = reader(shape({
  document:shape({ id:text, revision:finite }), content:optional(text),
}), 'DOCX save extension');
export const readPositions = reader(shape({
  revision:finite, wordPositionChanges:optional(list(shape<WordPositionChange>({
    kind:choice('text', 'split', 'join'), paragraphId:text, start:finite, end:finite, inserted:finite, nextParagraphId:optional(text),
  }))),
}), 'DOCX position changes');
export const readCompression = reader(shape({
  document:version, content:shape({ sourceSize:finite, size:finite }),
}), 'DOCX compression preview');
export const readTextLines = reader(shape({ content:shape({ lines:list(shape({ text })) }) }), 'image text');
export const readAvailability = reader(shape({ content:shape({ available:flag }) }), 'OCR availability');
function rectangle(value: unknown): value is WordImageLine['rect'] {
  return isList(value) && value.length === 4 && value.every(finite);
}
export const readOcr = reader(shape({ content:shape({
  lines:list(shape<WordImageLine>({ text, rect:rectangle, confidence:finite })),
}) }), 'OCR result');
