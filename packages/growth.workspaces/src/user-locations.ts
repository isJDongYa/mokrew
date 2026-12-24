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
import { itemAt, isObject } from '@mokrew/contracts/field-values';
import { execFileSync } from 'node:child_process';
import { readFileSync } from 'node:fs';
import { join, posix, win32 } from 'node:path';

const folders = ['desktop', 'documents', 'downloads'] as const;
type Folder = typeof folders[number];
type Locations = Partial<Record<Folder, string>>;

function xdgUserLocations(source: string, home: string): Locations {
  const result: Locations = {};
  for (const line of source.split(/\r?\n/u)) {
    const match = /^\s*XDG_(DESKTOP|DOCUMENTS|DOWNLOAD)_DIR="((?:[^"\\]|\\.)*)"\s*(?:#.*)?$/u.exec(line);
    if (!match) continue;
    const name = itemAt(match, 1);
    const value = itemAt(match, 2);
    const unescape = (text: string) => text.replace(/\\(["\\$\x60])/gu, '$1');
    const path = /^\$HOME(?=\/|$)/u.test(value) ? home + unescape(value.slice(5)) : unescape(value);
    if (!posix.isAbsolute(path) || path.includes('\0')) continue;
    const key = name === 'DOWNLOAD' ? 'downloads' : name === 'DESKTOP' ? 'desktop' : 'documents';
    result[key] = posix.normalize(path);
  }
  return result;
}

let windowsCache: { locations: Locations; at: number } | undefined;
function windowsLocations(): Locations {
  if (windowsCache && Date.now() - windowsCache.at < 30_000) return windowsCache.locations;
  const locations: Locations = {};
  try {
    const program = win32.join(process.env.SystemRoot || 'C:\\Windows', 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe');
    const script = [
      '[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)',
      "$key = Get-ItemProperty -LiteralPath 'HKCU:\\Software\\Microsoft\\Windows\\CurrentVersion\\Explorer\\User Shell Folders' -ErrorAction SilentlyContinue",
      "$downloads = $key.'{374DE290-123F-4565-9164-39C4925E467B}'",
      'if ($downloads) { $downloads = [Environment]::ExpandEnvironmentVariables($downloads) }',
      '@{ desktop = [Environment]::GetFolderPath("DesktopDirectory"); documents = [Environment]::GetFolderPath("MyDocuments");',
      'downloads = $downloads } | ConvertTo-Json -Compress',
    ].join('\n');
    const output = execFileSync(program, ['-NoProfile', '-NonInteractive', '-EncodedCommand', Buffer.from(script, 'utf16le').toString('base64')],
      { encoding: 'utf8', windowsHide: true, timeout: 3000, stdio: ['ignore', 'pipe', 'ignore'] });
    const result:unknown=JSON.parse(output);
    if(!isObject(result))throw new TypeError('Invalid folder list');
    for (const name of folders) {
      const path = result[name];
      if (typeof path === 'string' && win32.isAbsolute(path)) locations[name] = path;
    }
  } catch { /* Conventional paths remain available when the folder service is unavailable. */ }
  windowsCache = { locations, at: Date.now() };
  return locations;
}

export function userLocations(home: string): Required<Locations> {
  const fallback = { desktop: join(home, 'Desktop'), documents: join(home, 'Documents'), downloads: join(home, 'Downloads') };
  if (process.platform === 'win32') return { ...fallback, ...windowsLocations() };
  if (process.platform === 'linux') {
    const config = process.env.XDG_CONFIG_HOME;
    const directory = config && posix.isAbsolute(config) ? config : join(home, '.config');
    try { return { ...fallback, ...xdgUserLocations(readFileSync(join(directory, 'user-dirs.dirs'), 'utf8'), home) } }
    catch { /* XDG user directories are optional. */ }
  }
  return fallback;
}
