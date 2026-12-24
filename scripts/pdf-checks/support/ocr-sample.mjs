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
import assert from 'node:assert/strict';
import { compile, engine, parse, sample } from './runtime.mjs';
import { environmentBonds } from './raster.mjs';

const { applyPdfDocumentAstMutation } = await engine('document/pdfDocumentAst');
const { buildPdfOcrLayers } = await engine('editing/pdfOcrTextLayer');
const { pdfSystemGlyphs } = await engine('font/pdfSystemGlyphs');

export const ocrSampleName = 'pdf-27-rotated-text-and-native-ocr-redaction.pdf';

// Keep the original native text, rotation and marks. Author both OCR layers
// with the current writer so these tests exercise its actual metadata, glyphs
// and resource bindings. Never treat another producer's streams as ours.
export function authorOcrSample(source) {
  const original = parse(source);
  const [first, second] = original.pages;
  const { Contents } = second.dict.entries;
  assert.equal(Contents.length, 6);
  const body = Contents[1];
  assert.equal(body.objectNumber, 11);
  const page = { ...second.dict, entries: { ...second.dict.entries, Contents: body, Resources: first.dict.entries.Resources } };
  const base = applyPdfDocumentAstMutation(original, { objects: [{ ref: second.pageRef, value: page }] });
  const clean = parse(compile(base, { mode: 'full' }));
  const hidden = buildPdfOcrLayers(clean.model, { kind: 'pdf.writeOcrTextLayer', pages: [{ pageNumber: 2, runs: [
    { text: 'HIDDEN OCR TOKEN-27', rect: [48,502,404,529], confidence: 0.989 },
    { text: 'PUBLIC OCR LINE RETAINED-27', rect: [48,356,404,389], confidence: 0.97 },
  ] }] });
  const searchable = applyPdfDocumentAstMutation(clean, hidden);
  const text = 'EDITABLE OCR TOKEN-27';
  const editable = buildPdfOcrLayers(searchable.model, { kind: 'pdf.writeOcrEditableBlocks',
    glyphs: pdfSystemGlyphs([text], environmentBonds),
    pages: [{ pageNumber: 2, runs: [{ text, rect: [48,421,405,449], confidence: 0.995,
      background: [0.947,0.978,0.998], color: [0.13,0.28,0.45] }] }] });
  return compile(applyPdfDocumentAstMutation(searchable, editable), { mode: 'full' });
}

export function textSample(name) {
  const source = sample(name);
  return name === ocrSampleName ? authorOcrSample(source) : source;
}
