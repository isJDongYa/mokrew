import { strict as assert } from 'node:assert'
import { existsSync, mkdtempSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { DatabaseSync } from 'node:sqlite'
import test from 'node:test'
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
