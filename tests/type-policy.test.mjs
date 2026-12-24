import test from 'node:test'
import assert from 'node:assert/strict'
import { spawnSync } from 'node:child_process'
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import ts from 'typescript'
import { inspectTypes, regressions, summarize } from '../scripts/check-types.mjs'
import { workspacePackages } from '../scripts/workspace-packages.mjs'

const root = fileURLToPath(new URL('../', import.meta.url))
const checker = resolve(root, 'scripts/check-types.mjs')

function check(text) {
  const file = 'fixture.ts'
  const options = { strict: true, noEmit: true, noLib: true, types: [] }
  const host = ts.createCompilerHost(options, true)
  host.getSourceFile = path => path === file ? ts.createSourceFile(file, text, ts.ScriptTarget.Latest, true) : undefined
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

test('the workspace has no type exceptions', () => {
  assert.deepEqual(JSON.parse(readFileSync(join(root, 'scripts/type-baseline.json'), 'utf8')), {})
})

test('type policy accepts narrowing and does not interpret literal text as directives', () => {
  assert.deepEqual(check(`
    const example = "// @ts-ignore"
    function message(value: unknown): string {
      return typeof value === "string" ? value : example
    }
  `), [])
})

test('type debt cannot be transferred between files or between rules', () => {
  const prior = check('let a: any')
  const budget = summarize(prior)
  assert.equal(regressions(prior, budget).length, 0)
  assert.equal(regressions(check('let b: any; let c: any'), budget).length, 1)
  assert.equal(regressions(check('let b: Function'), budget).length, 1)
  assert.equal(regressions([{...prior[0], file:'another.ts'}], budget).length, 1)
})

test('all independent packages and private libraries resolve and check their dependencies', () => {
  for (const { manifest, directory } of workspacePackages(join(root, 'packages')).values()) {
    const config = ts.getParsedCommandLineOfConfigFile(join(directory, 'tsconfig.json'), {}, {
      ...ts.sys, onUnRecoverableConfigFileDiagnostic: d => assert.fail(String(d.messageText)),
    })
    assert.deepEqual(config.errors, [], manifest.name)
    assert.equal(config.options.strict, true, manifest.name)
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
  writeFileSync(join(cwd, 'tsconfig.json'), JSON.stringify({
    compilerOptions: {
      strict: true, noEmitOnError: true, rootDir: 'src', outDir: 'dist', types: [], skipLibCheck: true,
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
  for (const [code, expected] of [
    ["export const page = '2'", /TS2322/],
    ['export const page: any = 3', /explicit-any/],
  ]) {
    writeFileSync(source, code)
    const rejected = build()
    assert.notEqual(rejected.status, 0)
    assert.match(rejected.stderr, expected)
    assert.equal(readFileSync(output, 'utf8'), original)
    assert.ok(existsSync(join(cwd, 'dist/index.js')))
  }
})
