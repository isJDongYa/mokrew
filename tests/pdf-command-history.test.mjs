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
import { test } from 'node:test'
import {
  freezePdfDocumentCommand, preparePdfDocumentCommand,
} from '../dist/tree/node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime/editing/pdfDocumentCommand.js'

test('PDF replay owns its nested data without freezing caller-owned commands', () => {
  const rect = [20, 30, 40, 50]
  const segment = ['M', 0, 1]
  const run = { rect, text: 'A', confidence: 0.8 }
  const commands = [
    { kind: 'pdf.writeOcrTextLayer', pages: [{ pageNumber: 1, runs: [run] }], glyphs: { A: { width: 90, path: [segment] } } },
    { kind: 'pdf.setStructureTableHeaders', elementId: 'cell', headerIds: ['heading'] },
    { kind: 'pdf.addInkAnnotation', pageNumber: 1, inkList: [[10, 10, 30, 30]] },
  ]
  const replay = freezePdfDocumentCommand({ kind: 'document.batch', commands })
  rect[1] = 0
  segment[1] = 3
  commands[1].headerIds.push('more')
  commands[2].inkList[0][2] = 6
  commands.pop()
  const [ocr, table, ink] = replay.commands
  assert.deepEqual(ocr.pages[0].runs[0].rect, [20, 30, 40, 50])
  assert.deepEqual(ocr.glyphs.A.path, [['M', 0, 1]])
  assert.deepEqual(table.headerIds, ['heading'])
  assert.deepEqual(ink.inkList, [[10, 10, 30, 30]])
  for (const item of [replay, replay.commands, ocr.pages[0].runs[0].rect, ocr.glyphs.A.path[0], table.headerIds, ink.inkList[0]]) {
    assert.ok(Object.isFrozen(item))
  }
})

test('PDF batch preparation validates each operation against its prefix and records attachment time', () => {
  const calls = []
  const options = {
    model: { version: 0 },
    clock: { now: () => new Date('2025-03-04T13:02:11Z') },
    validate: (model, command) => calls.push([model.version, command.kind]),
    advanceModel: model => ({ version: model.version + 1 }),
  }
  const add = { kind: 'pdf.addAttachment', filename: 'a.txt', dataBase64: 'YQ==' }
  const meta = { kind: 'pdf.setMetadata', values: { Title: 'A' } }
  const batch = { kind: 'document.batch', commands: [add, meta] }
  const prepared = preparePdfDocumentCommand(batch, options)
  assert.deepEqual(calls, [[0, add.kind], [1, meta.kind]])
  assert.equal(prepared.commands[0].modifiedAt, 'D:20250304130211Z')
  assert.equal(Object.hasOwn(add, 'modifiedAt'), false)
  assert.throws(() => preparePdfDocumentCommand({ ...batch, commands: [batch] }, options), /Nested/)
  assert.throws(() => preparePdfDocumentCommand({ ...batch, commands: [] }, options), /empty/)
  assert.throws(() => preparePdfDocumentCommand({ ...batch, commands: Array(1001).fill(meta) }, options), /1,000/)
})
