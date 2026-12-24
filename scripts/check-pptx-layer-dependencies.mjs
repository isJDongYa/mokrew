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
import { readFileSync, readdirSync } from 'node:fs';
import { dirname, join, relative, resolve, sep } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = fileURLToPath(new URL('../packages/growth.document.pptx/src/engine/pptxRuntime/', import.meta.url));
const boundaries = new Map([
  ['ast', new Set(['ast'])],
  ['parser', new Set(['parser', 'ast'])],
  ['editor', new Set(['editor', 'parser', 'ast'])],
  ['render', new Set(['render', 'ast'])],
  ['compiler', new Set(['compiler', 'ast'])],
]);
function sources(directory) {
  return readdirSync(directory, { withFileTypes: true }).flatMap(entry => {
    const file = join(directory, entry.name);
    return entry.isDirectory() ? sources(file) : file.endsWith('.ts') ? [file] : [];
  });
}
for (const [layer, allowed] of boundaries) {
  const files = sources(join(root, layer));
  assert.ok(files.length, 'Missing PPTX layer ' + layer);
  for (const file of files) {
    for (const [, imported] of readFileSync(file, 'utf8').matchAll(/\b(?:from\s+|import\s*\(\s*)['"](\.[^'"]+\.js)['"]/gu)) {
      const path = relative(root, resolve(dirname(file), imported));
      const dependency = path.split(sep)[0];
      assert.ok(!boundaries.has(dependency) || allowed.has(dependency), relative(root, file) + ' imports ' + path);
    }
  }
}
const session = readFileSync(join(root, 'session.ts'), 'utf8');
for (const entry of ['parser/document', 'editor/transaction', 'render/presentationProjection', 'compiler/package']) {
  assert.ok(session.includes("'./" + entry + ".js'"), 'The document session must use ' + entry);
}
assert.doesNotMatch(session, /\b(?:applyPptxCommand|readOoxmlArchive|writeOoxmlArchive)\b/u);
console.log('PPTX parser, AST, editor, render and compiler dependency boundaries passed.');
