import { homedir } from 'node:os';
import { isAbsolute, join, posix, win32 } from 'node:path';
import { userLocations } from './user-locations.js';

export function defaultWorkspaceDirectory(platform: NodeJS.Platform, home: string,
  provision: (directory: string) => string | undefined, knownDocuments: () => string | undefined = () => userLocations(home).documents) {
  if (platform === 'win32') {
    const primary = 'D:\\mokrew';
    const path = provision(primary);
    if (path) return { directory: primary, path };
    const directory = win32.join(knownDocuments() ?? win32.join(home, 'Documents'), 'mokrew');
    return { directory, path: provision(directory) };
  }
  const directory = platform === 'darwin' ? posix.join(home, 'Documents', 'mokrew') : posix.join(home, 'mokrew');
  return { directory, path: provision(directory) };
}

export function provisionDefaultWorkspace(provision: (directory: string) => string | undefined) {
  const override = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  if (override) {
    if (!isAbsolute(override)) throw new Error('默认工作区路径必须是绝对路径');
    return { directory: override, path: provision(override) };
  }
  return defaultWorkspaceDirectory(process.platform, homedir(), provision);
}
