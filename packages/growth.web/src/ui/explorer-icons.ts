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
import { isObject, stringFields } from '@mokrew/contracts/field-values';
import { element, resourceIcon } from '@mokrew/workbench/ui/elements';

interface FileIconTheme {
  fallback: string;
  fileNames: Record<string, string>;
  fileExtensions: Record<string, string>;
  icons: Record<string, string>;
}

type FileIcon = (name: string) => HTMLElement;
let fileIcons: Promise<FileIcon> | undefined;

function lookup(table: Record<string, string>, candidates: string[]): string | undefined {
  const match = candidates.find(candidate => Object.hasOwn(table, candidate));
  return match === undefined ? undefined : table[match];
}

function iconFor(theme: FileIconTheme, name: string): HTMLElement {
  const normalized = name.trim().toLowerCase();
  const stem = normalized.replace(/^\.+/u, '');
  const parts = stem.split('.');
  const extensions = parts.slice(1).map((_, index) => parts.slice(index + 1).join('.'));
  if (normalized.startsWith('.') && parts[0]) extensions.push(parts[0]);
  extensions.sort((a, b) => b.length - a.length);
  const id = lookup(theme.fileNames, [normalized, stem]) ?? lookup(theme.fileExtensions, extensions) ?? theme.fallback;
  const asset = theme.icons[id];
  if (!asset) return fallbackIcon(name);
  const image = element('img', 'file-icon');
  image.alt = '';
  image.src = '/file-icons/' + encodeURIComponent(asset);
  image.addEventListener('error', () => image.replaceWith(fallbackIcon(name)), { once: true });
  return image;
}

function fallbackIcon(name: string): HTMLElement {
  const fallback = resourceIcon(name);
  fallback.classList.add('file-icon');
  return fallback;
}

export function loadFileIcons(): Promise<FileIcon> {
  return fileIcons ??= fetch('/file-icons/theme.json').then(async response => {
    if (!response.ok) throw new Error('Could not load file icons');
    const data:unknown=await response.json();
    if(!isObject(data)||typeof data.fallback!=='string'||!stringFields(data.fileNames)
      ||!stringFields(data.fileExtensions)||!stringFields(data.icons))throw new Error('Invalid file icon theme');
    const {fallback,fileNames,fileExtensions,icons}=data;
    const theme:FileIconTheme={fallback,fileNames,fileExtensions,icons};
    return (name: string) => iconFor(theme, name);
  }).catch(() => fallbackIcon);
}
