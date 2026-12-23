import ts from 'typescript'
import { readFileSync, writeFileSync } from 'node:fs'
import { relative, resolve, sep } from 'node:path'
import { fileURLToPath } from 'node:url'

const root = fileURLToPath(new URL('../', import.meta.url))
const baselinePath = new URL('type-baseline.json', import.meta.url)
const cast = node => ts.isAsExpression(node) || ts.isTypeAssertionExpression(node)
const unsafe = type => Boolean(type.flags & ts.TypeFlags.Any)
const explicitUnknown = type => type?.kind === ts.SyntaxKind.UnknownKeyword

// Check only the first-party inputs of the root project. Library declarations
// still participate in inference, so an untyped API cannot silently leak in.
export function inspectTypes(program, files = program.getRootFileNames()) {
  const checker = program.getTypeChecker()
  const findings = []
  for (const path of files) {
    const source = program.getSourceFile(path)
    if (!source) throw new Error('Missing TypeScript input ' + path)
    const file = relative(root, source.fileName).split(sep).join('/')
    function report(rule, start) {
      const { line, character } = source.getLineAndCharacterOfPosition(start)
      findings.push({ file, rule, line: line + 1, column: character + 1 })
    }
    function visit(node) {
      const start = () => node.getStart(source)
      if (node.kind === ts.SyntaxKind.AnyKeyword) report('explicit-any', start())
      if (ts.isTypeReferenceNode(node) && ts.isIdentifier(node.typeName) && node.typeName.text === 'Function')
        report('untyped-function', start())
      if (cast(node)) {
        const expression = ts.skipParentheses(node.expression)
        if (cast(expression) && (explicitUnknown(expression.type) || expression.type.kind === ts.SyntaxKind.AnyKeyword))
          report('double-assertion', start())
        if (node.type.kind === ts.SyntaxKind.NeverKeyword) report('assert-never', start())
      }
      if (ts.isNonNullExpression(node) && ts.isIdentifier(node.expression) && node.expression.text === 'undefined')
        report('assert-undefined', start())
      if (ts.isCallExpression(node) || ts.isNewExpression(node) || ts.isAwaitExpression(node)
          || ts.isPropertyAccessExpression(node) || ts.isElementAccessExpression(node)) {
        // Assigning external data to an explicitly opaque input is safe. All
        // subsequent reads require a guard before it can enter a typed model.
        const parent = node.parent
        const quarantined = (ts.isVariableDeclaration(parent) && parent.initializer === node && explicitUnknown(parent.type))
          || (cast(parent) && explicitUnknown(parent.type))
        if (!quarantined && unsafe(checker.getTypeAtLocation(node))) report('unsafe-value', start())
      }
      ts.forEachChild(node, visit)
    }
    visit(source)
    if (!source.text.includes('@ts-')) continue
    const seen = new Set()
    // Use TypeScript's comment ranges to avoid matching strings and templates.
    const comments = pos => {
      if (seen.has(pos)) return
      seen.add(pos)
      const inspect = (from, to) => {
        if (/@ts-(?:nocheck|ignore|expect-error)\b/.test(source.text.slice(from, to))) report('suppression', from)
      }
      ts.forEachLeadingCommentRange(source.text, pos, inspect)
      ts.forEachTrailingCommentRange(source.text, pos, inspect)
    }
    comments(0)
    function scan(node) {
      comments(node.pos)
      comments(node.end)
      ts.forEachChild(node, scan)
    }
    scan(source)
  }
  return findings
}

export function summarize(findings) {
  const counts = Object.create(null)
  for (const { file, rule } of findings) {
    const row = counts[file] ??= Object.create(null)
    row[rule] = (row[rule] ?? 0) + 1
  }
  return counts
}

export function regressions(findings, baseline) {
  const seen = new Map()
  return findings.filter(({ file, rule }) => {
    const key = file + '\0' + rule
    const n = (seen.get(key) ?? 0) + 1
    seen.set(key, n)
    return n > (baseline[file]?.[rule] ?? 0)
  })
}

function main() {
  const diagnostics = []
  const config = ts.getParsedCommandLineOfConfigFile(resolve(root, 'tsconfig.json'), {}, {
    ...ts.sys, onUnRecoverableConfigFileDiagnostic: d => diagnostics.push(d),
  })
  const host = { getCanonicalFileName: name => name, getCurrentDirectory: () => root, getNewLine: () => '\n' }
  if (!config) throw new Error(ts.formatDiagnostics(diagnostics, host))
  const program = ts.createProgram(config.fileNames, config.options)
  const errors = [...config.errors, ...ts.getPreEmitDiagnostics(program)]
  if (errors.length) {
    console.error(ts.formatDiagnostics(errors, host))
    process.exitCode = 1
    return
  }
  const findings = inspectTypes(program)
  const baseline = JSON.parse(readFileSync(baselinePath, 'utf8'))
  const failures = regressions(findings, baseline)
  if (failures.length) {
    for (const {file,line,column,rule} of failures.slice(0,60)) console.error(file + '(' + line + ',' + column + ') ' + rule)
    console.error('New type violations: ' + failures.length)
    process.exitCode = 1
    return
  }
  if (process.argv.includes('--reduce')) {
    const totals = summarize(findings)
    writeFileSync(baselinePath, serializeBaseline(totals))
  }
  console.log('Checked ' + config.fileNames.length + ' TypeScript files. No new type violations.')
}

export function serializeBaseline(counts) {
  const rows = Object.keys(counts).sort().map(file => '  ' + JSON.stringify(file) + ': ' + JSON.stringify(counts[file]))
  return '{\n' + rows.join(',\n') + '\n}\n'
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) main()
