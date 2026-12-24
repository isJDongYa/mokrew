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
import { dirname, resolve, sep } from 'node:path';
import ts from 'typescript';

/** Applied to emitted JavaScript. Type-only imports have no runtime edge. */
export function growthBoundary(directory, declaration, dependencies = {}) {
  if (!declaration?.children?.length) return undefined;
  const directories = new Set();
  function visit(source) {
    for (const child of source.children ?? []) {
      directories.add(dirname(resolve(directory, child.declaration.entry)));
      visit(child.declaration);
    }
  }
  visit(declaration);
  const roots = [...directories].sort((a, b) => b.length - a.length);
  const owner = file => roots.find(root => file.startsWith(root + sep));
  return (file, code) => {
    const from = owner(file);
    const ast = ts.createSourceFile(file, code, ts.ScriptTarget.Latest, true, ts.ScriptKind.JS);
    // Synchronous native libraries can be optional at run time. Accept only a
    // direct, literal load of a declared external package. Never pass a loader
    // around or let it resolve a workspace, file, subpath or caller-supplied name.
    function directExternal(node) {
      const factory = node.parent;
      if (!ts.isCallExpression(factory) || factory.expression !== node || factory.arguments.length !== 1
        || factory.arguments[0].getText(ast) !== 'import.meta.url') return false;
      const load = factory.parent;
      if (!ts.isCallExpression(load) || load.expression !== factory || load.arguments.length !== 1
        || !ts.isStringLiteral(load.arguments[0])) return false;
      const name = load.arguments[0].text;
      return /^(?:@[a-z0-9_-]+\/)?[a-z0-9][a-z0-9_.-]*$/u.test(name)
        && !name.startsWith('@mokrew/') && Object.hasOwn(dependencies, name);
    }
    function inspect(node) {
      if (ts.isIdentifier(node) && node.text === 'createRequire' && !ts.isImportSpecifier(node.parent)
        && !directExternal(node)) throw new Error('组合包只允许直接加载已声明的外部依赖 ' + file);
      let source;
      if (ts.isImportDeclaration(node) || ts.isExportDeclaration(node)) source = node.moduleSpecifier;
      if (ts.isCallExpression(node) && (node.expression.kind === ts.SyntaxKind.ImportKeyword
        || ts.isIdentifier(node.expression) && node.expression.text === 'require')) {
        source = node.arguments[0];
        if (!source || !ts.isStringLiteralLike(source)) throw new Error('组合包动态导入必须使用可核验的路径 ' + file);
      }
      if (source && ts.isStringLiteralLike(source)) {
        const name = source.text;
        if (name.startsWith('.') && (/[?#%\\]/u.test(name) || owner(resolve(dirname(file), name)) !== from)) {
          throw new Error('禁止跨 Growth 导入 ' + file + ' ' + name);
        }
        if (name === 'node:module' && !from && ts.isImportDeclaration(node) && !node.importClause?.name) {
          const members = node.importClause?.namedBindings;
          if (members && ts.isNamedImports(members) && members.elements.length === 1
            && !members.elements[0].propertyName && members.elements[0].name.text === 'createRequire') return;
        }
        if (name.startsWith('/') || name.startsWith('file:') || name === 'node:module' || name === 'module') {
          throw new Error('组合包不支持绕过构建检查的装载方式 ' + file);
        }
      }
      ts.forEachChild(node, inspect);
    }
    inspect(ast);
  };
}
