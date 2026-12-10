import { FileTools } from './file-tools.js';
import { FileChanges } from './file-changes.js';
import { resources, workspace, documentState, toolkit } from '@mokrew/contracts/domain';
import { file } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';
import type { GrowthContext } from '@mokrew/growth/module';

export function start(wiring: Wiring, { store }: GrowthContext): FileChanges {
  const attachments = wiring.use(resources);
  const workspaces = wiring.use(workspace);
  const documents = wiring.use(documentState);
  const files = wiring.use({ ...file, operations: [...file.operations, 'atomicWriteNew', 'lstatSync', 'trashItem', 'watch'] });
  new FileTools(store.directory, wiring.use(toolkit), files, attachments,
    (from, to, project) => store.write(next => {
      attachments.movedIn(next, from, to, project);
      workspaces.movePathsIn(next, project);
      documents.movePathsIn(next, project);
    }));
  return new FileChanges(files, store.directory, store.paths.skills, store.paths.templates);
}

export function release(changes: FileChanges): void { changes.close() }
