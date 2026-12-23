import test from 'node:test'
import assert from 'node:assert/strict'
import ts from 'typescript'
import { inspectTypes, regressions, summarize } from '../scripts/check-types.mjs'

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
