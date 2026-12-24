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
import * as cryptography from 'node:crypto'
import { deflateSync } from 'node:zlib'
import { parseXlsxFormula } from '../dist/tree/node_modules/@mokrew/document/dist/xlsx/formula-language.js'
import { findPdfInlineImageBoundary } from '../dist/tree/node_modules/@mokrew/document/dist/pdf/syntax/objectParser/pdfInlineImageBoundary.js'
import {
  cloneOoxmlResources, ooxmlResourceStatus, readOoxmlArchive, sharesDeferredOoxmlResource, writeOoxmlArchive,
} from '../dist/tree/node_modules/@mokrew/document/dist/opc/opc/package.js'
import {
  decryptOfficeOpenXmlPackage, encryptOfficeOpenXmlPackage,
} from '../dist/tree/node_modules/@mokrew/document/dist/opc/ooxml/encryption.js'

test('formula calls retain omitted arguments, references and ranges in their original slots', () => {
  const formula = parseXlsxFormula('IF(A1,,SUM(A2:B4))')
  assert.equal(formula.kind, 'call')
  assert.equal(formula.name, 'IF')
  assert.deepEqual(formula.arguments.map(arg => arg.kind), ['reference', 'missing', 'call'])
  assert.equal(formula.arguments[0].reference, 'A1')
  assert.equal(formula.arguments[2].arguments[0].kind, 'range')
})

test('an inline PDF image ends at the compressed stream boundary even with an internal EI token', () => {
  const payload = deflateSync(Buffer.from('inside EI data'), { level: 0 }).toString('latin1')
  const start = 3
  const dataEnd = start + payload.length
  const filter = { F: { kind: 'name', value: 'Fl' } }
  assert.deepEqual(findPdfInlineImageBoundary('ID ' + payload + '\nEI Q', start, filter),
    { dataEnd, endOperator: dataEnd + 1 })
})

const types = ['[Content_Types].xml', Buffer.from('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')]

test('copying a deferred ZIP member preserves its order and replacing it leaves the original intact', () => {
  const archive = writeOoxmlArchive(new Map([types, ['word/a.xml', Buffer.from('<a/>')], ['word/b.png', Buffer.from('pixels')]]))
  const files = readOoxmlArchive(archive, {}, undefined, undefined, path => path.endsWith('.png'))
  const copy = cloneOoxmlResources(files)
  assert.equal(ooxmlResourceStatus(files, 'word/b.png').state, 'unloaded')
  assert.equal(sharesDeferredOoxmlResource(files, copy, 'word/b.png'), true)
  assert.deepEqual([...copy.keys()], [types[0], 'word/a.xml', 'word/b.png'])
  copy.set('word/b.png', Buffer.from('changed'))
  assert.equal(sharesDeferredOoxmlResource(files, copy, 'word/b.png'), false)
  const reopened = readOoxmlArchive(writeOoxmlArchive(copy))
  assert.equal(Buffer.from(reopened.get('word/b.png')).toString(), 'changed')
  assert.equal(Buffer.from(files.get('word/b.png')).toString(), 'pixels')
})

test('Office encryption round trips a ZIP through the native crypto and entropy providers', () => {
  const archive = writeOoxmlArchive(new Map([types, ['xl/workbook.xml', Buffer.from('<workbook/>')]]))
  const options = { cryptography, entropy: { bytes: cryptography.randomBytes }, password: 'Mokrew 测试' }
  const output = encryptOfficeOpenXmlPackage(archive, options)
  assert.deepEqual(decryptOfficeOpenXmlPackage(output, options), archive)
})
