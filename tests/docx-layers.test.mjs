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
import assert from 'node:assert/strict';
import test from 'node:test';
import ts from 'typescript';
import { readFileSync, readdirSync } from 'node:fs';
import { dirname, join, relative, resolve, sep } from 'node:path';
import { fileURLToPath } from 'node:url';

const runtime = fileURLToPath(new URL('../packages/growth.document.docx/src/engine/docxRuntime', import.meta.url));

function sources(directory) {
  return readdirSync(directory, { withFileTypes: true }).flatMap(item => {
    const path = join(directory, item.name);
    return item.isDirectory() ? sources(path) : path.endsWith('.ts') ? [path] : [];
  });
}

function dependencies(path, source) {
  const file = ts.createSourceFile(path, source, ts.ScriptTarget.Latest, false);
  const paths = new Set();
  function collect(node) {
    const specifier = ts.isImportDeclaration(node) || ts.isExportDeclaration(node) ? node.moduleSpecifier
      : ts.isCallExpression(node) && (node.expression.kind === ts.SyntaxKind.ImportKeyword
        || ts.isIdentifier(node.expression) && node.expression.text === 'require') ? node.arguments[0]
      : ts.isImportTypeNode(node) && ts.isLiteralTypeNode(node.argument) ? node.argument.literal : undefined;
    if (relative(runtime,path).split(sep)[0]==='ast') {
      const input=specifier && ts.isStringLiteralLike(specifier) ? specifier.text : '';
      if (/^(?:node:)?(?:fs(?:\/promises)?|child_process|http|https|net|electron)$/u.test(input))
        throw new Error('DOCX AST direct I/O '+relative(runtime,path)+' -> '+input);
      if (ts.isIdentifier(node) && ['document','window','navigator','clipboard','DOMParser','fetch','XMLHttpRequest'].includes(node.text))
        throw new Error('DOCX AST external read '+relative(runtime,path)+' -> '+node.text);
    }
    if (specifier && ts.isStringLiteralLike(specifier) && specifier.text.startsWith('.')) {
      paths.add(resolve(dirname(path), specifier.text.replace(/\.js$/u, '.ts')));
    }
    ts.forEachChild(node, collect);
  }
  collect(file);
  return [...paths];
}

const permissions = {
  ast: ['ast'],
  parser: ['parser', 'ast', 'opc'],
  editor: ['editor', 'parser', 'ast', 'opc'],
  render: ['render', 'ast'],
  compiler: ['compiler', 'ast', 'opc'],
};
const layers = new Set([...Object.keys(permissions), 'opc']);
const layerOf = path => relative(runtime, path).split(sep)[0];
function check(graph) {
  for (const [layer, allowed] of Object.entries(permissions)) {
    for (const path of graph.keys()) {
      if (layerOf(path) !== layer) continue;
      const visited = new Set([path]);
      const queue = [[path]];
      while (queue.length) {
        const trail = queue.pop();
        for (const dependency of graph.get(trail.at(-1)) ?? []) {
          if (visited.has(dependency)) continue;
          const target = layerOf(dependency);
          const chain = [...trail, dependency];
          if (!graph.has(dependency) || target === 'session.ts' || layers.has(target) && !allowed.includes(target)) {
            throw new Error('DOCX forbidden dependency ' + chain.map(file => relative(runtime, file)).join(' -> '));
          }
          visited.add(dependency);
          queue.push(chain);
        }
      }
    }
  }
}

test('DOCX parsing, AST, editing, projection and compilation respect transitive layer boundaries', () => {
  const graph = new Map(sources(runtime).map(path => [path, dependencies(path, readFileSync(path, 'utf8'))]));
  for (const name of Object.keys(permissions)) {
    assert.ok([...graph.keys()].some(path => layerOf(path) === name), name);
  }
  check(graph);
});

test('DOCX rejects direct external AST reads and indirect imports into a compiler', () => {
  for (const source of ["import { readFileSync } from 'node:fs'", "import('fs/promises')", 'document.getSelection()', 'window.document.body.innerText', 'navigator.clipboard.readText()']) {
    assert.throws(()=>dependencies(join(runtime,'ast','bad-reader.ts'),source),/DOCX AST .+bad-reader\.ts/u);
  }
  const negative = new Map([[join(runtime, 'compiler', 'package.ts'), []]]);
  for (const [local, source] of [
    ['ast/probe.ts', "export * from '../bridge.js'"],
    ['bridge.ts', "import './forward.js'"],
    ['forward.ts', "const run = () => import('./compiler/package.js')"],
  ]) {
    const path = join(runtime, local);
    negative.set(path, dependencies(path, source));
  }
  assert.throws(() => check(negative), error => error.message.includes(
    ['ast/probe.ts','bridge.ts','forward.ts','compiler/package.ts'].join(' -> ').replaceAll('/', sep)));
});
