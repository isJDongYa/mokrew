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
import assert from 'node:assert/strict'
import test from 'node:test'
import { isPdfCommand } from '../dist/tree/node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime/editing/pdfCommandInputs.js'
import { pdfId, pdfOperation, projectedPdfEdit } from '../dist/tree/node_modules/@mokrew/growth.document.pdf/dist/ui/pdf-edit.js'

test('PDF editor projections retain the selected revision and validate every operation before dispatch', () => {
  const target = { documentId: 'sample', revision: 2, nodeId: 'n', streamObjectNumber: 4,
    streamGenerationNumber: 0, operatorIndex: 3, textOperandIndex: 0 }
  const change = { operation: 'replaceText', pageNumber: 1, target, replacements: [{start: 0, end: 1, text: 'x'}] }
  const resize = { operation: 'setTextBlockGeometry', pageNumber: 1, target, width: 120 }
  const batch = { operation: 'batch', revision: 2, edits: [change, resize] }
  assert.equal(pdfOperation(change), change)
  assert.deepEqual(projectedPdfEdit(batch), batch)
  assert.equal(pdfId('annot:3'), 'annot:3')
  assert.throws(() => pdfId(null), TypeError)
  for (const edit of [null, {}, { ...change, kind: 'pdf.replaceText' }, { ...change, pageNumber: '1' },
    { ...batch, edits: [] }, { ...batch, edits: [batch] }, { ...batch, edits: [change, { ...resize, width: '120' }] }]) {
    assert.throws(() => projectedPdfEdit(edit), TypeError)
  }
})

test('PDF command decoding accepts only known operations and the matching payload', () => {
  const rotate = { kind: 'pdf.setPageGeometry', pageNumber: 1, rotation: 90 }
  assert.ok(isPdfCommand(rotate))
  for (const kind of ['constructor', 'toString', '__proto__', 'pdf.unknown', 'document.batch']) {
    assert.equal(isPdfCommand({ ...rotate, kind }), false)
  }
  assert.equal(isPdfCommand({ ...rotate, pageNumber: '1' }), false)
  assert.equal(isPdfCommand({ ...rotate, rotation: 91 }), false)
  const target = { streamObjectNumber: 2, streamGenerationNumber: 0, operatorIndex: 1, textOperandIndex: 0 }
  const replace = { kind: 'pdf.replaceText', pageNumber: 1, target }
  const replacements = [{ start: 0, end: 1, text: 'B' }]
  assert.ok(isPdfCommand({ ...replace, text: 'B' }))
  assert.ok(isPdfCommand({ ...replace, replacements }))
  assert.equal(isPdfCommand({ ...replace, text: 'B', replacements }), false)
  assert.equal(isPdfCommand({ ...replace, replacements: [{ ...replacements[0], end: '1' }] }), false)
})

test('PDF OCR commands validate every page, rectangle and optional color before staging', () => {
  const run = { text: 'A', rect: [0, 1, 20, 21], confidence: 1, color: [0, 0, 1] }
  const page = { pageNumber: 1, runs: [run] }
  const input = { kind: 'pdf.writeOcrTextLayer', pages: [page] }
  assert.ok(isPdfCommand(input))
  for (const patch of [{ rect: [1, 2] }, { color: [0, , 1] }, { confirmed: 'yes' }, { confidence: null }]) {
    const bad = { pageNumber: 2, runs: [run, { ...run, ...patch }] }
    assert.equal(isPdfCommand({ ...input, pages: [page, bad] }), false)
  }
})

test('PDF decoration selection requires a role and watermark commands cannot target another role', () => {
  const target = { pageNumber: 1, nodeId: 'mark', groupId: 'edition' }
  const decoration = { ...target, kind: 'pdf.removePageDecoration' }
  const watermark = { ...target, kind: 'pdf.removePageWatermark' }
  assert.equal(isPdfCommand(decoration), false)
  assert.equal(isPdfCommand({ ...decoration, role: 'body' }), false)
  assert.ok(isPdfCommand({ ...decoration, role: 'header' }))
  assert.ok(isPdfCommand(watermark))
  assert.ok(isPdfCommand({ ...watermark, role: 'watermark' }))
  assert.equal(isPdfCommand({ ...watermark, role: 'footer' }), false)
  assert.throws(() => projectedPdfEdit({ ...target, operation: 'removePageDecoration' }), TypeError)
})
