import { basename } from 'node:path';
import { client } from '@mokrew/contracts/domain';
import type { FileEnvironment } from '@mokrew/contracts/environment';
import { tuiFramework } from '@mokrew/contracts/tui';
import { trait } from '@mokrew/growth';
import type { Wiring } from '@mokrew/growth';

const attachments = trait<Pick<FileEnvironment, 'readFileSync' | 'statSync'>>('sand.file', 'call', 'readFileSync', 'statSync');

export function start(wiring: Wiring) {
  const entry = wiring.optional(client);
  if (entry) return { ...entry, dispatch: (action: string, args?: unknown, signal?: AbortSignal) => entry.dispatch(action, args, signal, 'tui') };
  const framework = wiring.use(tuiFramework);
  const files = wiring.use(attachments);
  return {
    createSurface: () => framework.createSurface(),
    readAttachment(path: string) {
      if (!files.statSync(path).isFile()) throw new Error('请选择文件');
      return { name: basename(path), base64: files.readFileSync(path).toString('base64') };
    },
  };
}
