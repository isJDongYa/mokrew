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
import { createRequire } from 'node:module';
import { installed, tree } from './document-check.mjs';

const { documentTools } = await installed('growth.documents/dist/tools/contracts.js');
const { createStorage } = await installed('growth.documents/dist/storage/index.js');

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
  const { installation } = await installed('tree/dist/installation.js');
  const { definition } = await installed('growth/dist/module.js');
  const release = installation(tree);
  const part = release.components.find(item => item.declaration.id === 'mokrew.document.' + format);
  if (!part) throw new Error('Fixture engine not installed ' + format);
  return definition({
    declaration: part.declaration, load: entry => load(part.entry(entry)), readResource: part.readResource,
  }, { version: release.version });
}
