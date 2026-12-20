import { FileTools } from './file-tools.js';
import { FileChanges } from './file-changes.js';
import { resources, workspace, documentState, toolkit } from '@mokrew/contracts/domain';
import { file, processPipe } from '@mokrew/contracts/environment-traits';
import { installMediaTools } from './media-tools.js';
import type { Wiring } from '@mokrew/growth';
import type { StorageContext } from '@mokrew/growth/module';

export function start(wiring: Wiring, { store }: StorageContext): FileChanges {
  const attachments = wiring.use(resources);
  const workspaces = wiring.use(workspace);
  const documents = wiring.use(documentState);
  const files = wiring.use({ ...file, operations: [...file.operations, 'atomicWriteNew', 'lstatSync', 'trashItem', 'watch'] });
  const tools = wiring.use(toolkit);
  installMediaTools(tools, files, attachments, wiring.use(processPipe), store.directory);
  const changes = new FileChanges(files, store.directory, store.paths.skills, store.paths.templates);
  try {
    new FileTools(store.directory, tools, files, attachments, changes,
      (from, to, project) => store.write(next => {
        attachments.movedIn(next, from, to, project);
        workspaces.movePathsIn(next, project);
        documents.movePathsIn(next, project);
      }));
    return changes;
  } catch (error) {
    changes.close();
    throw error;
  }
}

export function release(changes: FileChanges): void { changes.close() }
