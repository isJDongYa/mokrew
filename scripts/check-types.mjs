import { prepareRuntimeAssets } from './runtime-assets.mjs'
import ts from 'typescript'
import { readFileSync, writeFileSync } from 'node:fs'
import { relative, resolve, sep } from 'node:path'
import { fileURLToPath } from 'node:url'

const root = fileURLToPath(new URL('../', import.meta.url))
const baselinePath = new URL('type-baseline.json', import.meta.url)
const cast = node => ts.isAsExpression(node) || ts.isTypeAssertionExpression(node)
const unsafe = type => Boolean(type.flags & ts.TypeFlags.Any)
const explicitUnknown = type => type?.kind === ts.SyntaxKind.UnknownKeyword

// Use a typed variable for untrusted inputs and narrow it at the boundary.
// Casting a value to an opaque array does not validate its dimensions.
function opaqueAssertion(type) {
  if (explicitUnknown(type)) return true
  if (ts.isArrayTypeNode(type)) return opaqueAssertion(type.elementType)
  if (ts.isParenthesizedTypeNode(type) || ts.isTypeOperatorNode(type) && type.operator === ts.SyntaxKind.ReadonlyKeyword)
    return opaqueAssertion(type.type)
  return ts.isTypeReferenceNode(type) && ts.isIdentifier(type.typeName)
    && ['Array', 'ReadonlyArray'].includes(type.typeName.text)
    && type.typeArguments?.length === 1 && opaqueAssertion(type.typeArguments[0])
}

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
        if (opaqueAssertion(node.type)) report('opaque-assertion', start())
        if (node.type.kind === ts.SyntaxKind.NeverKeyword) report('assert-never', start())
      }
      if (ts.isNonNullExpression(node) && ts.isIdentifier(node.expression) && node.expression.text === 'undefined')
        report('assert-undefined', start())
      if (ts.isCallExpression(node) || ts.isNewExpression(node) || ts.isAwaitExpression(node)
          || ts.isPropertyAccessExpression(node) || ts.isElementAccessExpression(node)) {
        // Assigning external data to an explicitly opaque input is safe. All
        // subsequent reads require a guard before it can enter a typed model.
        const parent = node.parent
        const quarantined = ts.isVariableDeclaration(parent) && parent.initializer === node && explicitUnknown(parent.type)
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

const host = { getCanonicalFileName: name => name, getCurrentDirectory: () => root, getNewLine: () => '\n' }

function requireClean(diagnostics) {
  if (diagnostics.length) throw new Error(ts.formatDiagnostics(diagnostics, host).trimEnd())
}

export function checkProject(directory, { emit = false, workspaceOutput, reduce = false } = {}) {
  const diagnostics = []
  const options = workspaceOutput
    ? { noEmit: false, sourceMap: false, rootDir: resolve(root, 'packages'), outDir: workspaceOutput }
    : {}
  const config = ts.getParsedCommandLineOfConfigFile(resolve(directory, 'tsconfig.json'), options, {
    ...ts.sys, onUnRecoverableConfigFileDiagnostic: d => diagnostics.push(d),
  })
  requireClean(diagnostics)
  if (!config) throw new Error('Missing TypeScript project in ' + directory)
  requireClean(config.errors)
  const { strict, noCheck, noResolve, noEmitOnError, noEmit } = config.options
  const weakened = ['noImplicitAny', 'strictNullChecks', 'strictFunctionTypes', 'useUnknownInCatchVariables']
    .some(key => config.options[key] === false)
  if (!strict || weakened || noCheck || noResolve || !noEmitOnError || (emit && noEmit)) {
    throw new Error('TypeScript project must check types and dependencies before emitting ' + directory)
  }
  const program = ts.createProgram(config.fileNames, config.options)
  requireClean(ts.getPreEmitDiagnostics(program))
  const findings = inspectTypes(program)
  const baseline = JSON.parse(readFileSync(baselinePath, 'utf8'))
  if (Object.keys(baseline).length) throw new Error('Type exceptions are no longer allowed')
  if (findings.length) {
    for (const {file,line,column,rule} of findings.slice(0,60)) console.error(file + '(' + line + ',' + column + ') ' + rule)
    throw new Error('Type violations: ' + findings.length)
  }
  if (reduce) {
    if (resolve(directory) !== resolve(root)) throw new Error('Only the root project can update the type baseline')
    writeFileSync(baselinePath, serializeBaseline(summarize(findings)))
  }
  if (emit) {
    const result = program.emit()
    requireClean(result.diagnostics)
    if (result.emitSkipped) throw new Error('TypeScript skipped output in ' + directory)
    if (!workspaceOutput) prepareRuntimeAssets(directory)
  }
  console.log('Checked ' + config.fileNames.length + ' TypeScript files. No type violations.')
}

function main() {
  const buildPackage = process.argv.includes('--build-package')
  const workspaceOutput = process.argv[2] === '--build-tree' ? process.argv[3] : undefined
  try {
    checkProject(buildPackage ? process.cwd() : root, {
      emit: buildPackage || Boolean(workspaceOutput), workspaceOutput,
      reduce: process.argv.includes('--reduce'),
    })
  } catch (error) {
    console.error(error.message)
    process.exitCode = 1
  }
}

export function serializeBaseline(counts) {
  const rows = Object.keys(counts).sort().map(file => '  ' + JSON.stringify(file) + ': ' + JSON.stringify(counts[file]))
  if (!rows.length) return '{}\n'
  return '{\n' + rows.join(',\n') + '\n}\n'
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) main()
