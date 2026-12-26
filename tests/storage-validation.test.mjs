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
import { strict as assert } from 'node:assert'
import { existsSync, mkdirSync, mkdtempSync, readdirSync, rmSync, symlinkSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { DatabaseSync } from 'node:sqlite'
import test from 'node:test'
import { editorStateForStorage, restoreEditorState } from '../dist/tree/node_modules/@mokrew/growth.web/dist/ui/editor-state.js'
import { Store, storagePaths } from '../dist/tree/node_modules/@mokrew/storage/dist/index.js'

function profile(t) {
  const root = mkdtempSync(join(tmpdir(), 'mokrew-check-storage-'))
  t.after(() => rmSync(root, { recursive: true, force: true }))
  const original = new Store(root)
  original.close()
  return storagePaths(root)
}

function insertDraft(paths, draft) {
  const db = new DatabaseSync(paths.app)
  try {
    db.prepare("INSERT INTO records(collection,id,position,owner,value) VALUES('drafts','message:test',0,'',?)")
      .run(JSON.stringify(draft))
  } finally { db.close() }
}

test('a draft must have an explicit revision and references', t => {
  const draft = { target: 'test', kind: 'message', body: 'message', version: 7, references: [] }
  for (const key of ['version', 'references']) {
    const paths = profile(t)
    insertDraft(paths, { ...draft, [key]: undefined })
    assert.throws(() => new Store(paths.root), /stored draft/)
  }
  const paths = profile(t)
  insertDraft(paths, draft)
  const store = new Store(paths.root)
  try {
    assert.deepEqual(store.read().drafts, [draft])
  } finally { store.close() }
})

test('invalid nested records fail before rewriting the database and release the writer', t => {
  const paths = profile(t)
  const draft = { target: 'test', kind: 'message', body: 'keep me', version: 1, references: [{ kind: 'file', path: 123 }] }
  insertDraft(paths, draft)
  assert.throws(() => new Store(paths.root), /stored draft/)
  assert.equal(existsSync(join(paths.run, 'runtime.lock')), false)
  const db = new DatabaseSync(paths.app)
  try {
    const row = db.prepare("SELECT value FROM records WHERE collection='drafts'").get()
    assert.deepEqual(JSON.parse(row.value), draft)
  } finally { db.close() }
})

test('program preferences require a registration list and valid program kinds', t => {
  for (const invalid of [
    { registrations: undefined }, { registrations: null }, { registrations: [{ kind: 'node' }] },
    { defaults: { extensionNode: 'node' } }, { workspaces: { a: { other: 'node' } } },
  ]) {
    const paths = profile(t)
    const store = new Store(paths.root)
    try {
      store.write(next => {
        next.environment = { revision: 1, defaults: {}, workspaces: {}, registrations: [], ...invalid }
      })
    } finally { store.close() }
    assert.throws(() => new Store(paths.root), /数据版本不受支持/)
  }
})

test('opening current data does not create an upgrade journal or rewrite the revision', t => {
  const paths = profile(t)
  const store = new Store(paths.root)
  const revision = store.read().revision
  try {
    assert.throws(() => new Store(paths.root), /已由运行端/)
  } finally { store.close() }
  const reopened = new Store(paths.root)
  try { assert.equal(reopened.read().revision, revision) } finally { reopened.close() }
  assert.equal(existsSync(join(paths.root, 'recovery')), false)
  assert.equal(existsSync(join(paths.data, 'profile-format.json')), false)
})

test('unsupported state and evidence versions release the writer without conversion', t => {
  for (const key of ['version', 'conversationEvidenceVersion']) {
    const paths = profile(t)
    const db = new DatabaseSync(paths.app)
    try {
      db.prepare("UPDATE records SET value=json_set(value,?,999) WHERE collection='state'").run('$.' + key)
    } finally { db.close() }
    assert.throws(() => new Store(paths.root), /数据版本不受支持/)
    assert.equal(existsSync(join(paths.run, 'runtime.lock')), false)
  }
})

test('data writes cannot follow a linked profile directory', t => {
  const root = mkdtempSync(join(tmpdir(), 'mokrew-data-link-'))
  t.after(() => rmSync(root, { recursive: true, force: true }))
  const external = join(root, 'external')
  mkdirSync(external)
  symlinkSync(external, join(root, 'data'), process.platform === 'win32' ? 'junction' : 'dir')
  assert.throws(() => new Store(root), /数据目录无效/)
  assert.deepEqual(readdirSync(external), [])
  assert.equal(existsSync(join(storagePaths(root).run, 'runtime.lock')), false)
})

test('MCP requires a current global registration and never infers launch approval', t => {
  for (const invalid of [{ workspaceId: 'workspace' }, { revision: undefined }, { transport: undefined }, { startApproved: undefined }]) {
    const paths = profile(t)
    const store = new Store(paths.root)
    try {
      store.write(next => {
        next.mcpServers = [{ id: 'notes', transport: 'stdio', version: 'auto', command: process.execPath,
          revision: 'configured', startApproved: false, enabled: false, ...invalid }]
      })
    } finally { store.close() }
    assert.throws(() => new Store(paths.root), /数据版本不受支持/)
  }
})

test('editor drafts store a single replacement and restore the current editor view', t => {
  const paths = profile(t)
  const position = { lineNumber: 1, column: 3 }
  const view = {
    cursorState: [{ inSelectionMode: false, selectionStart: position, position }],
    viewState: { scrollLeft: 0, firstPosition: position, firstPositionDeltaTop: 0 },
    contributionsState: {},
  }
  const buffer = { original: 'a中c', text: 'a文🙂c', version: 'test', encoding: 'utf-8', view, wrap: true }
  const value = editorStateForStorage(buffer)
  assert.deepEqual(value.draft, { base: 'a中c', start: 1, end: 2, replacement: '文🙂' })
  const slot = JSON.stringify(['local-file', 'test.txt'])
  const store = new Store(paths.root)
  try {
    store.write(next => {
      next.workbench = [{ kind: 'editor', key: JSON.stringify(['', '', 'editor', slot]), slot, revision: 1, value }]
    })
  } finally { store.close() }
  const reopened = new Store(paths.root)
  try {
    assert.deepEqual(restoreEditorState(reopened.read().workbench[0].value), buffer)
  } finally { reopened.close() }
  assert.throws(() => restoreEditorState({ draft: { ...value.draft, start: -1 } }), /draft range/)
  assert.throws(() => restoreEditorState({ draft: { ...value.draft, replacement: 1 } }), /editor state/)
  assert.throws(() => restoreEditorState({ view: { ...view, cursorState: [{}] } }), /editor state/)
  assert.deepEqual(editorStateForStorage({ original: 'saved', text: 'saved', wrap: false }), { wrap: false })
})
