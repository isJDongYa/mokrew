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
import test from 'node:test'
import assert from 'node:assert/strict'
import { fileEntries, fileInspection, fileRead, filePath, fileVersion, searchReport, replaceReport }
  from '../dist/tree/node_modules/@mokrew/workbench/dist/ui/panel-tools.js'

const tool = value => ({ ok: true, text: '', value })

test('inspection distinguishes media, folders and documents, including file previews', () => {
  const metadata = { path: '/tmp/report', name: 'report', size: 32 }
  for (const kind of ['image', 'video', 'audio']) {
    const value = { ...metadata, kind, mime: kind + '/test', base64: 'AA==' }
    assert.equal(fileInspection(tool(value)), value)
    assert.throws(() => fileInspection(tool({ ...value, mime: undefined })), TypeError)
  }
  for (const format of ['docx', 'xlsx', 'pptx', 'pdf']) {
    const value = { ...metadata, kind: 'document', format }
    assert.deepEqual(fileInspection(tool(value)), value)
  }
  assert.equal(fileInspection(tool({ ...metadata, kind: 'directory' })).kind, 'directory')
  assert.throws(() => fileInspection(tool({ ...metadata, kind: 'document', format: 'bad' })), TypeError)
  assert.throws(() => fileInspection(tool({ ...metadata, kind: 'text', sha256: 5 })), TypeError)
})

test('editor results require valid versions, encoding names, paths and directory entries', () => {
  const source = { version: 'v1', encoding: 'utf-8', bom: false }
  assert.deepEqual(fileRead(tool(source)), source)
  assert.equal(fileVersion(tool(source)), source.version)
  for (const patch of [{ version: 1 }, { encoding: 'invalid' }, { bom: 'false' }])
    assert.throws(() => fileRead(tool({ ...source, ...patch })), TypeError)
  const entry = { path: '/tmp/report', name: 'report', kind: 'link' }
  assert.equal(filePath(tool(entry)), entry.path)
  assert.deepEqual(fileEntries(tool([entry])), [entry])
  assert.throws(() => fileEntries(tool([entry, null])), TypeError)
  assert.throws(() => filePath(tool({ path: 1 })), TypeError)
})

test('file search and replacement validate every match before displaying a report', () => {
  const hit = { path: 'a', line: 3, column: 1, length: 1, text: 'x' }
  const replacement = { paths: ['a'], count: 1 }
  const report = { ...replacement, rows: 1, version: 'v1', hits: [hit] }
  assert.deepEqual(searchReport(tool(report)), report)
  assert.deepEqual(replaceReport(tool(replacement)), replacement)
  assert.throws(() => searchReport(tool({ ...report, hits: [hit, { ...hit, line: '3' }] })), TypeError)
  assert.throws(() => replaceReport(tool({ paths: ['a', null], count: 1 })), TypeError)
})
