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
import { createEmptyXlsxDocumentSession, createXlsxDocumentSession } from '../scripts/xlsx-session.mjs'

const file = 'mixed-edits.xlsx'
const target = 'https://example.invalid/invoice'

function verify(doc, sheetId) {
  const sheet = doc.ast().worksheets.get(sheetId)
  assert.equal(sheet.cells.find(cell => cell.reference === 'C3').content.value.text, 'Invoice')
  assert.equal(sheet.cells.find(cell => cell.reference === 'D3').content.value, 42)
  assert.equal(sheet.hyperlinks.length, 1)
  assert.equal(sheet.hyperlinks[0].reference, 'C3')
  assert.equal(sheet.hyperlinks[0].target, target)
}

test('XLSX mixed cell and hyperlink edits move with both axes and survive save and undo', t => {
  const doc = createEmptyXlsxDocumentSession(file)
  t.after(() => doc.close())
  const sheetId = doc.ast().workbook.sheets[0].id
  doc.apply({ kind: 'document.batch', commands: [
    { kind: 'sheet.setCell', sheet: sheetId, cell: 'B2', value: 'Invoice' },
    { kind: 'sheet.setTypedCell', sheetId, cell: 'C2', content: { kind: 'number', value: 42 } },
    { kind: 'sheet.setHyperlink', sheetId, range: 'B2', target },
    { kind: 'sheet.insertRows', sheetId, beforeRow: 2, count: 1 },
    { kind: 'sheet.insertColumns', sheetId, beforeColumn: 2, count: 1 },
  ] })
  verify(doc, sheetId)
  doc.apply({ kind: 'sheet.deleteHyperlink', sheetId, range: 'C3' })
  assert.equal(doc.ast().worksheets.get(sheetId).hyperlinks.length, 0)
  assert.ok(doc.undo())
  verify(doc, sheetId)
  for (const mode of ['incremental', 'full']) {
    const copy = createXlsxDocumentSession(file, doc.compile({ mode }).bytes)
    try {
      verify(copy, sheetId)
    } finally {
      copy.close()
    }
  }
})

test('a plain string replacement stays on the scalar path and a rejected batch leaves it intact', t => {
  const original = createEmptyXlsxDocumentSession(file)
  const sheet = original.ast().workbook.sheets[0].id
  const set = value => ({ kind: 'sheet.setCell', sheet, cell: 'A1', value })
  original.apply(set('old'))
  const doc = createXlsxDocumentSession(file, original.serialize())
  original.close()
  t.after(() => doc.close())
  doc.apply(set('unchanged address'))
  const before = doc.ast()
  assert.equal(before.gridEdits.at(-1).kind, 'sheet.setCell')
  assert.throws(() => doc.apply({ kind: 'document.batch', commands: [
    set('must roll back'),
    { kind: 'sheet.insertColumns', sheetId: sheet, beforeColumn: 0, count: 1 },
  ] }), error => error.commandIndex === 1 && error.commandKind === 'sheet.insertColumns')
  assert.equal(doc.ast(), before)
  assert.equal(doc.ast().worksheets.get(sheet).cells[0].content.value.text, 'unchanged address')
})
