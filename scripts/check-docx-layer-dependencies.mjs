import assert from 'node:assert/strict';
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

const graph = new Map(sources(runtime).map(path => {
  const source = readFileSync(path, 'utf8');
  const imports = [...source.matchAll(/\b(?:from\s+|import\s*\(\s*)['"](\.[^'"]+\.js)['"]/gu)]
    .map(match => resolve(dirname(path), match[1].replace(/\.js$/u, '.ts')));
  return [path, imports];
}));

const permissions = {
  ast: ['ast'],
  parser: ['parser', 'ast', 'opc'],
  editor: ['editor', 'parser', 'ast', 'opc'],
  render: ['render', 'ast'],
  compiler: ['compiler', 'ast', 'opc'],
};
const layers = new Set([...Object.keys(permissions), 'opc']);
const layerOf = path => relative(runtime, path).split(sep)[0];
for (const [layer, allowed] of Object.entries(permissions)) {
  for (const path of graph.keys()) {
    if (layerOf(path) !== layer) continue;
    const visited = new Set([path]);
    const queue = [path];
    while (queue.length) {
      const parent = queue.pop();
      for (const dependency of graph.get(parent) ?? []) {
        assert.ok(graph.has(dependency), `${relative(runtime, parent)} imports missing ${relative(runtime, dependency)}`);
        const target = layerOf(dependency);
        assert.ok(target !== 'session.ts' && (!layers.has(target) || allowed.includes(target)),
          `${relative(runtime, path)} reaches ${relative(runtime, dependency)} through ${relative(runtime, parent)}`);
        if (!visited.has(dependency)) {
          visited.add(dependency);
          queue.push(dependency);
        }
      }
    }
  }
}
console.log('DOCX parser, AST, editor, render and compiler dependency boundaries passed.');
