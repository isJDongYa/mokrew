import assert from 'node:assert/strict';
import { readFileSync, readdirSync } from 'node:fs';
import { dirname, join, relative, resolve, sep } from 'node:path';
import { fileURLToPath } from 'node:url';

const runtime = fileURLToPath(new URL('../packages/growth.document.xlsx/src/engine/xlsxRuntime/', import.meta.url));
const allowed = new Map([
  ['ast', new Set(['ast','spreadsheet'])],
  ['spreadsheet',new Set(['spreadsheet','ast','opc'])],
  ['opc',new Set(['opc','ast','spreadsheet'])],
  ['preview',new Set(['preview','spreadsheet','ast'])],
  ['parser', new Set(['parser','ast','spreadsheet','opc','preview'])],
  ['editor', new Set(['editor','parser','ast','spreadsheet','opc'])],
  ['render', new Set(['render','ast','spreadsheet','preview'])],
  ['compiler', new Set(['compiler','ast','spreadsheet','opc'])],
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
    for (const [, target] of source.matchAll(/\b(?:from\s+|import\s*\(\s*)['"](\.[^'"]+\.js)['"]/gu)) {
      const path = relative(runtime, resolve(dirname(file), target));
      const dependency = path.split(sep)[0];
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
