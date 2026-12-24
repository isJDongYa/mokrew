import { strict as assert } from 'node:assert'
import { existsSync, mkdirSync, mkdtempSync, rmSync, symlinkSync } from 'node:fs'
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

test('data writes cannot follow a linked profile directory', { skip: process.platform === 'win32' }, t => {
  const root = mkdtempSync(join(tmpdir(), 'mokrew-data-link-'))
  t.after(() => rmSync(root, { recursive: true, force: true }))
  const external = join(root, 'external')
  mkdirSync(external)
  symlinkSync(external, join(root, 'data'))
  assert.throws(() => new Store(root), /数据目录无效/)
  assert.equal(existsSync(join(external, 'app.sqlite3')), false)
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
