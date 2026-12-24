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
