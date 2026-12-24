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
import { prepareRuntimeAssets } from './runtime-assets.mjs'
import ts from 'typescript'
import { relative, resolve, sep } from 'node:path'
import { fileURLToPath } from 'node:url'

const root = fileURLToPath(new URL('../', import.meta.url))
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
  // TypeScript permits evolving variables and defaults some library type
  // parameters to any even with noImplicitAny. Inspect the inferred type at
  // its declaration, before control flow narrows individual uses.
  const checked = new Map()
  function unsafeIndex(type) {
    // Built-in DOM objects such as HTMLFormElement have a named indexer.
    // Only inspect the index signatures of records and inferred literals here.
    if (!(type.flags & ts.TypeFlags.Object)
        || !(type.objectFlags & (ts.ObjectFlags.Anonymous | ts.ObjectFlags.Mapped))) return false
    return [ts.IndexKind.String, ts.IndexKind.Number].some(kind => {
      const indexed = checker.getIndexTypeOfType(type, kind)
      return indexed && unsafe(indexed)
    })
  }
  function leaksAny(type) {
    if (unsafe(type)) return true
    if (checked.has(type)) return checked.get(type)
    // Recursive aliases such as a JSON value may contain themselves.
    checked.set(type, false)
    const leaks = type.isUnionOrIntersection() ? type.types.some(leaksAny)
      : unsafeIndex(type) || Boolean(type.flags & ts.TypeFlags.Object && type.objectFlags & ts.ObjectFlags.Reference)
        && checker.getTypeArguments(type).some(leaksAny)
    checked.set(type, leaks)
    return leaks
  }
  function unsafeArray(type) {
    return checker.isArrayType(type) && checker.getTypeArguments(type).some(unsafe)
  }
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
      if (ts.isNewExpression(node) && !node.arguments?.length && !node.typeArguments?.length
          && ts.isIdentifier(node.expression) && ['Map', 'Set', 'WeakMap', 'WeakSet', 'Array'].includes(node.expression.text))
        report('untyped-collection', start())
      // Array.isArray can erase the element type even if the original binding
      // was a readonly tuple or a checked external input.
      if (ts.isIdentifier(node) && node.parent.name !== node && unsafeArray(checker.getTypeAtLocation(node)))
        report('untyped-array-use', start())
      if (node.kind === ts.SyntaxKind.AnyKeyword) report('explicit-any', start())
      if (ts.isTypeReferenceNode(node) && ts.isIdentifier(node.typeName) && node.typeName.text === 'Function')
        report('untyped-function', start())
      if (ts.isVariableDeclaration(node) || ts.isPropertyDeclaration(node) || ts.isPropertySignature(node)
          || ts.isParameter(node) || ts.isBindingElement(node)) {
        if (ts.isPropertyDeclaration(node) && !source.isDeclarationFile && !node.questionToken
            && node.modifiers?.some(modifier => modifier.kind === ts.SyntaxKind.DeclareKeyword))
          report('unchecked-field', start())
        if (node.exclamationToken) report('definite-assignment', node.exclamationToken.getStart(source))
        // Explicit any and Function already have dedicated syntax diagnostics.
        if (ts.isIdentifier(node.name) && node.type?.kind !== ts.SyntaxKind.AnyKeyword
            && !(node.type && ts.isTypeReferenceNode(node.type) && ts.isIdentifier(node.type.typeName)
              && node.type.typeName.text === 'Function') && leaksAny(checker.getTypeAtLocation(node.name)))
          report('implicit-any', node.name.getStart(source))
      }
      if (ts.isFunctionLike(node) && node.body && node.type?.kind !== ts.SyntaxKind.AnyKeyword) {
        const signature = checker.getSignatureFromDeclaration(node)
        if (signature && leaksAny(checker.getReturnTypeOfSignature(signature))) report('unsafe-return', start())
      }
      if (cast(node)) {
        const expression = ts.skipParentheses(node.expression)
        if (cast(expression) && (explicitUnknown(expression.type) || expression.type.kind === ts.SyntaxKind.AnyKeyword))
          report('double-assertion', start())
        const from = checker.getTypeAtLocation(expression)
        if (from.flags & ts.TypeFlags.Unknown) report('unvalidated-assertion', start())
        if (unsafe(from) || unsafeArray(from)) report('unsafe-assertion', start())
        if (opaqueAssertion(node.type)) report('opaque-assertion', start())
        if (node.type.kind === ts.SyntaxKind.NeverKeyword) report('assert-never', start())
        const literal = ts.isTypeReferenceNode(node.type) && ts.isIdentifier(node.type.typeName)
          && node.type.typeName.text === 'const' && !node.type.typeArguments
        if (!literal) report('type-assertion', start())
      }
      if (ts.isNonNullExpression(node)) {
        const missing = ts.isIdentifier(node.expression) && node.expression.text === 'undefined'
        report(missing ? 'assert-undefined' : 'non-null-assertion', start())
      }
      if (ts.isCallExpression(node) || ts.isNewExpression(node) || ts.isAwaitExpression(node)
          || ts.isPropertyAccessExpression(node) || ts.isElementAccessExpression(node)) {
        // Assigning external data to an explicitly opaque input is safe. All
        // subsequent reads require a guard before it can enter a typed model.
        const parent = node.parent
        const quarantined = ts.isVariableDeclaration(parent) && parent.initializer === node && explicitUnknown(parent.type)
        const type = checker.getTypeAtLocation(node)
        if (!quarantined && (unsafe(type) || unsafeArray(type)
            || (ts.isCallExpression(node) || ts.isNewExpression(node))
              && (unsafeIndex(type) || checker.isArrayType(type) && leaksAny(type))))
          report('unsafe-value', start())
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

const host = { getCanonicalFileName: name => name, getCurrentDirectory: () => root, getNewLine: () => '\n' }

function requireClean(diagnostics) {
  if (diagnostics.length) throw new Error(ts.formatDiagnostics(diagnostics, host).trimEnd())
}

export function checkProject(directory, { emit = false, workspaceOutput } = {}) {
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
  const weakened = ['noImplicitAny', 'noImplicitThis', 'strictBindCallApply', 'strictBuiltinIteratorReturn',
    'strictNullChecks', 'strictPropertyInitialization', 'strictFunctionTypes', 'useUnknownInCatchVariables']
    .some(key => config.options[key] === false)
  const missing = ['noUncheckedIndexedAccess', 'noImplicitReturns', 'noImplicitOverride',
    'noFallthroughCasesInSwitch', 'exactOptionalPropertyTypes'].filter(key => config.options[key] !== true)
  if (!strict || weakened || missing.length || config.options.allowJs
      || noCheck || noResolve || !noEmitOnError || (emit && noEmit)) {
    const reason = missing.length ? ' (enable ' + missing.join(', ') + ')' : ''
    throw new Error('TypeScript project must check types and dependencies before emitting ' + directory + reason)
  }
  const program = ts.createProgram(config.fileNames, config.options)
  requireClean(ts.getPreEmitDiagnostics(program))
  const findings = inspectTypes(program)
  if (findings.length) {
    for (const {file,line,column,rule} of findings.slice(0,60)) console.error(file + '(' + line + ',' + column + ') ' + rule)
    throw new Error('Type violations: ' + findings.length)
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
    })
  } catch (error) {
    console.error(error.message)
    process.exitCode = 1
  }
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) main()
