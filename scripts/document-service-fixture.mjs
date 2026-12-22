import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { pathToFileURL } from 'node:url';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const { documentTools } = await import(pathToFileURL(resolve(tree, 'node_modules/@mokrew/growth.documents/dist/tools/contracts.js')));
const { createStorage } = await import(pathToFileURL(resolve(tree, 'node_modules/@mokrew/growth.documents/dist/storage/index.js')));

export function fixtureFiles(files) {
  return Object.create(files, Object.getOwnPropertyDescriptors(createStorage(files)));
}

// Isolated engine tests inject file failures below the running application.
// Use the same catalogue and validation as the installed document service.
export function fixtureTools(owner, format) {
  return new Map(documentTools(owner.toolHandlers(), [format]).map(tool => [tool.name, tool]));
}

// Fault injection replaces the engine root only. Its real private children
// still use the same installation, resource checks and contexts as production.
export async function fixtureEngine(format) {
  const load = createRequire(import.meta.url);
  const { installation } = await import(pathToFileURL(resolve(tree, 'node_modules/@mokrew/tree/dist/installation.js')));
  const { definition } = await import(pathToFileURL(resolve(tree, 'node_modules/@mokrew/growth/dist/module.js')));
  const release = installation(tree);
  const part = release.components.find(item => item.declaration.id === 'mokrew.document.' + format);
  if (!part) throw new Error('Fixture engine not installed ' + format);
  return definition({
    declaration: part.declaration, load: entry => load(part.entry(entry)), readResource: part.readResource,
  }, { version: release.version });
}
