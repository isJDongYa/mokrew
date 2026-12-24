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
import { spawnSync } from 'node:child_process'
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import ts from 'typescript'
import { checkHeader } from '../scripts/license-headers.mjs'
import { inspectTypes } from '../scripts/check-types.mjs'
import { workspacePackages } from '../scripts/workspace-packages.mjs'

const root = fileURLToPath(new URL('../', import.meta.url))
const checker = resolve(root, 'scripts/check-types.mjs')

const requiredChecks = {
  noUncheckedIndexedAccess: true, noImplicitReturns: true, noImplicitOverride: true,
  noFallthroughCasesInSwitch: true, exactOptionalPropertyTypes: true,
}

function check(text, { libraries = false } = {}) {
  const file = 'fixture.ts'
  const options = { target: ts.ScriptTarget.ES2024, strict: true, ...requiredChecks, noEmit: true, noLib: !libraries, types: [] }
  const host = ts.createCompilerHost(options, true)
  const load = host.getSourceFile.bind(host)
  host.getSourceFile = (path, ...args) => path === file ? ts.createSourceFile(file, text, ts.ScriptTarget.Latest, true)
    : libraries ? load(path, ...args) : undefined
  const program = ts.createProgram([file], options, host)
  return inspectTypes(program)
}

test('type policy detects escape hatches and reads from untyped sources', () => {
  const violations = check(`
    // @ts-nocheck
    declare const parse: () => any
    const leaked = parse().field
    declare const x: string
    const forged = (x as unknown) as number
    const impossible = x as never
    const missing = undefined!
    let callback: Function
    // @ts-ignore
    callback()
  `)
  const rules = violations.map(v => v.rule)
  for (const rule of ['explicit-any','unsafe-value','double-assertion','assert-never','assert-undefined','untyped-function']) {
    assert.ok(rules.includes(rule), rule)
  }
  assert.equal(rules.filter(r => r === 'suppression').length, 2)
})

test('raw inputs require validation before becoming arrays or typed values', () => {
  const findings = check(`
    declare const wire: unknown
    const masked = wire as unknown
    const rows = wire as readonly unknown[][]
    const aliases = wire as ReadonlyArray<unknown>
    const nested = <Array<unknown[]>>wire
  `)
  assert.equal(findings.filter(item => item.rule === 'opaque-assertion').length, 4)
  assert.deepEqual(check(`
    declare function read(): any
    const wire: unknown = read()
    if (typeof wire === 'number') { const n: number = wire }
  `).map(item => item.rule), ['explicit-any'])
})

test('type policy accepts narrowing and does not interpret literal text as directives', () => {
  assert.deepEqual(check(`
    const example = "// @ts-ignore"
    function message(value: unknown): string {
      return typeof value === "string" ? value : example
    }
  `), [])
})

test('literal const inference and satisfies preserve type checking', () => {
  assert.deepEqual(check(`
    const form = { operation: 'open', revision: 0 } as const
    const command = form satisfies { operation: 'open'; revision: number }
  `, { libraries: true }), [])
})

test('type violations are reported individually even on the same line', () => {
  const findings = check('let a: any; let b: any; let callback: Function')
  assert.deepEqual(findings.map(item => item.rule), ['explicit-any', 'explicit-any', 'untyped-function'])
  assert.equal(new Set(findings.map(item => item.column)).size, 3)
})

test('inference cannot smuggle untyped collections or fields through strict builds', () => {
  const violations = check(`
    let evolving
    const rows = []
    rows.push(1)
    const index = new Map()
    const mixed = Math.random() ? 'x' : new Map()
    const failure = () => JSON.parse('3')
    const { value } = JSON.parse('{}')
    class Missing { name!: string }
    let later!: number
    declare const maybe: string | undefined
    const definite = maybe!
    declare const input: unknown
    const forged = input as { name: string }
    const read = (items: unknown) => Array.isArray(items) ? items[0] : 1
    class Unchecked { declare value: number }
  `, { libraries: true })
  const lines = rule => violations.filter(item => item.rule === rule).map(item => item.line)
  assert.deepEqual(lines('implicit-any'), [2, 3, 5, 6, 8])
  assert.deepEqual(lines('unsafe-return'), [7, 15])
  assert.deepEqual(lines('definite-assignment'), [9, 10])
  assert.deepEqual(lines('non-null-assertion'), [12])
  assert.deepEqual(lines('unvalidated-assertion'), [14])
  assert.deepEqual(lines('unchecked-field'), [16])
})

test('checks nested generics, dictionaries and narrowed array uses without banning DOM objects', () => {
  const violations = check(`
    const blank = new Set()
    const nested = Promise.resolve(new Map())
    declare const raw: unknown
    if (Array.isArray(raw)) raw.map(String)
    declare const data: object
    const dictionary = Object.fromEntries(Object.entries(data))
    const form = document.createElement('form')
  `, { libraries: true })
  const lines = rule => violations.filter(item => item.rule === rule).map(item => item.line)
  assert.deepEqual(lines('untyped-collection'), [2, 3])
  assert.deepEqual(lines('implicit-any'), [3, 7])
  assert.deepEqual(lines('untyped-array-use'), [5])
  assert.ok(lines('unsafe-value').includes(7))
  assert.ok(!violations.some(item => item.line === 8))
})

test('typed inputs, checks, literal constants and ordinary negation remain available', () => {
  assert.deepEqual(check(`
    const data: unknown = JSON.parse('[]')
    const bucket = new Map<string, number>()
    const entries: number[] = []
    const ready = !entries.length
    function read(raw: unknown) {
      if (typeof raw !== 'string') return
      return { value: raw } as const
    }
    if (typeof data === 'number') entries.push(data)
  `, { libraries: true }), [])
})

test('all independent packages and private libraries resolve and check their dependencies', () => {
  for (const { manifest, directory } of workspacePackages(join(root, 'packages')).values()) {
    const config = ts.getParsedCommandLineOfConfigFile(join(directory, 'tsconfig.json'), {}, {
      ...ts.sys, onUnRecoverableConfigFileDiagnostic: d => assert.fail(String(d.messageText)),
    })
    assert.deepEqual(config.errors, [], manifest.name)
    assert.equal(config.options.strict, true, manifest.name)
    for (const key of Object.keys(requiredChecks)) assert.equal(config.options[key], true, manifest.name + ' ' + key)
    assert.ok(!config.options.allowJs, manifest.name)
    assert.equal(config.options.noEmitOnError, true, manifest.name)
    assert.ok(!config.options.noCheck && !config.options.noResolve && !config.options.noEmit, manifest.name)
    const [runtime, script, mode] = manifest.scripts.build.split(' ')
    assert.equal(runtime, 'node')
    assert.equal(resolve(directory, script), checker)
    assert.equal(mode, '--build-package')
  }
})

test('a local build rejects incorrect imports and new any types before changing the last good output', t => {
  const cwd = mkdtempSync(join(tmpdir(), 'mokrew-local-build-'))
  t.after(() => rmSync(cwd, { recursive: true, force: true }))
  mkdirSync(join(cwd, 'src'))
  writeFileSync(join(cwd, 'package.json'), JSON.stringify({ name: '@mokrew/contracts', private: true }))
  writeFileSync(join(cwd, 'tsconfig.json'), JSON.stringify({
    compilerOptions: {
      target: 'ES2024', strict: true, ...requiredChecks, noEmitOnError: true, rootDir: 'src', outDir: 'dist', types: [], skipLibCheck: true,
    },
    include: ['src/**/*.ts'],
  }))
  const source = join(cwd, 'src/page.ts')
  const output = join(cwd, 'dist/page.js')
  const build = () => spawnSync(process.execPath, [checker, '--build-package'], { cwd, encoding: 'utf8' })
  writeFileSync(source, 'export const page = 2')
  writeFileSync(join(cwd, 'src/index.ts'), "import { page } from './page'; export const selected: number = page")
  const success = build()
  assert.equal(success.status, 0, success.stderr)
  const original = readFileSync(output, 'utf8')
  checkHeader(output, original)
  for (const [code, expected] of [
    ["export const page = '2'", /TS2322/],
    ['export const page: any = 3', /explicit-any/],
    ["export const page = JSON.parse('3')", /unsafe-value/],
    ['const table = new Map(); export const page = table.size', /implicit-any/],
    ['declare const n: number | undefined; export const page = n!', /non-null-assertion/],
    ['declare const input: unknown; export const page = input as number', /unvalidated-assertion/],
    ['export const page = ([] as unknown[]).length', /opaque-assertion/],
    ['declare const value: 1 | 2; export const page = value as 1', /type-assertion/],
    ['declare const value: 1 | 2; export const page = <1>value', /type-assertion/],
    ['export const page = 1; const patch: { name?: string } = { name: undefined }', /TS2375/],
    ['export const page = 1; function f(ok: boolean) { if (ok) return 1 }', /TS7030/],
    ['export const page = 1; class A { f() {} } class B extends A { f() {} }', /TS4114/],
    ['export const page = 1; function f(n: number) { switch(n) { case 0: n++; case 1: break } }', /TS7029/],
  ]) {
    writeFileSync(source, code)
    const rejected = build()
    assert.notEqual(rejected.status, 0)
    assert.match(rejected.stderr, expected)
    assert.equal(readFileSync(output, 'utf8'), original)
    assert.ok(existsSync(join(cwd, 'dist/index.js')))
  }
  writeFileSync(source, 'export const page = 5')
  const file = join(cwd, 'tsconfig.json')
  const config = JSON.parse(readFileSync(file, 'utf8'))
  for (const option of ['noImplicitAny', 'strictPropertyInitialization', 'strictNullChecks', ...Object.keys(requiredChecks)]) {
    writeFileSync(file, JSON.stringify({ ...config, compilerOptions: { ...config.compilerOptions, [option]: false } }))
    const rejected = build()
    assert.notEqual(rejected.status, 0)
    assert.match(rejected.stderr, /must check types and dependencies/)
    assert.equal(readFileSync(output, 'utf8'), original)
  }
})
