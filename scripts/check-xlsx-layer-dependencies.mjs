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

const runtime = fileURLToPath(new URL('../packages/growth.document.xlsx/src/engine/xlsxRuntime/', import.meta.url));
const allowed = new Map([
  ['compatibility',new Set(['compatibility','spreadsheet','ast'])],
  ['ast', new Set(['ast','spreadsheet'])],
  ['spreadsheet',new Set(['spreadsheet','ast','opc'])],
  ['opc',new Set(['opc','ast','spreadsheet'])],
  ['preview',new Set(['preview','spreadsheet','ast'])],
  ['parser', new Set(['parser','ast','spreadsheet','opc','preview'])],
  ['editor', new Set(['editor','parser','ast','spreadsheet','opc'])],
  ['render', new Set(['render','ast','spreadsheet','preview'])],
  ['compiler', new Set(['compiler','ast','spreadsheet','opc'])],
]);

// Only the relevant rules are callable at each boundary. A stage cannot
// import the review coordinator, the trial evaluator or another editor.
const ruleImports = new Map([
  ['ast', new Set(['displayImages','formulas','source'])],
  ['spreadsheet', new Set(['controlHosts','controlMarkers','displayImages','source','compactRows','arrayChain'])],
  ['parser', new Set(['displayImages'])],
  ['editor', new Set(['displayImages'])],
  ['render', new Set(['profiles'])],
]);

function sources(directory) {
  return readdirSync(directory, { withFileTypes: true }).flatMap(item => {
    const path = join(directory, item.name);
    return item.isDirectory() ? sources(path) : path.endsWith('.ts') ? [path] : [];
  });
}

for (const [layer, permitted] of allowed) {
  const files = sources(join(runtime, layer));
  assert.ok(files.length > 0, 'Missing XLSX layer ' + layer);
  for (const file of files) {
    const source = readFileSync(file, 'utf8');
    if (layer !== 'compatibility') {
      assert.doesNotMatch(source, /\btarget\.(?:product|platform|version)\s*[!=]==?/u, relative(runtime,file));
    }
    for (const [, target] of source.matchAll(/\b(?:from\s+|import\s*\(\s*)['"](\.[^'"]+\.js)['"]/gu)) {
      const path = relative(runtime, resolve(dirname(file), target));
      const dependency = path.split(sep)[0];
      if (dependency === 'compatibility' && layer !== dependency) {
        const [, rule] = /^compatibility\/([a-zA-Z]+)\.js$/u.exec(path.split(sep).join('/')) ?? [];
        if (rule === 'formulaEntry') {
          // The cell authoring adapter may encode new formula text. It has
          // no access to the formula review or trial machinery.
          assert.equal(relative(runtime,file),join('spreadsheet','dynamicSpillCommands.ts'));
          continue;
        }
        assert.ok(ruleImports.get(layer)?.has(rule), relative(runtime, file) + ' cannot use ' + path);
        continue;
      }
      if (layer === 'compatibility') {
        const owner = relative(runtime,file).split(sep).join('/');
        if (owner === 'compatibility/formulaEntry.ts') {
          assert.ok(['spreadsheet/formulaLanguage.js','spreadsheet/futureFunctionCatalog.js'].includes(path.split(sep).join('/')),
            'Formula entry is limited to the formula language and namespace catalog');
        }
        if (owner === 'compatibility/review.ts' && path === join('compiler','saveChecks.js')) continue;
        if (owner === 'compatibility/source.ts' && path === join('opc','partTrees.js')) continue;
      }
      assert.ok(permitted.has(dependency), relative(runtime, file) + ' depends on ' + path);
    }
  }
}

const session = readFileSync(join(runtime, 'session.ts'), 'utf8');
for (const entry of ['parser/workbook', 'editor/transaction', 'render/workbookProjection', 'compiler/package']) {
  assert.ok(session.includes("'./" + entry + ".js'"), 'The normal session must use ' + entry);
}
assert.doesNotMatch(session, /\b(?:applyXlsxCommand|readOoxmlArchive|writeOoxmlArchive)\b/u);
console.log('XLSX parser, AST, editor, render and compiler dependency boundaries passed.');
