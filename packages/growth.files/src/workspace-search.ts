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
import type { Stats } from 'node:fs';
import { createHash } from 'node:crypto';
import { basename, join, relative, sep } from 'node:path';
import type { FileEnvironment } from '@mokrew/contracts/environment';
import { decoded, encoded, versionOf } from '@mokrew/contracts/file-text';
import { fileKind } from '@mokrew/contracts/file-format';
import type { FileReplaceReport, FileSearchReport } from '@mokrew/contracts/schema';
import { inside } from '@mokrew/contracts/tool';

const maxSearchBytes = 512 * 1024;
const escape = (value: string) => value.replace(/[.*+?^$(){}|[\]\\]/g, '\\$&');
const literal = (value: string, caseSensitive: boolean) => new RegExp(escape(value), caseSensitive ? 'gu' : 'giu');

function pathFilter(filter: string): (path: string) => boolean {
  const patterns = filter.split(',').map(value => value.trim().replaceAll('\\', '/').replace(/^\.?\//, '')).filter(Boolean);
  const matchers = patterns.map(pattern => {
    if (!/[*?]/.test(pattern)) {
      const exact = pattern.replace(/\/+$/, '');
      if (exact.startsWith('.')) return (path: string) => path.endsWith(exact);
      return (path: string) => path === exact || path.startsWith(exact + '/')
        || (!pattern.includes('/') && basename(path) === exact);
    }
    const tokens = pattern.match(/\*\*\/|\*\*|\*|\?|./gu) ?? [];
    const source = tokens.map(token => {
      switch (token) {
        case '**/': return '(?:.*/)?';
        case '**': return '.*';
        case '*': return '[^/]*';
        case '?': return '[^/]';
        default: return escape(token);
      }
    }).join('');
    const matcher = new RegExp('^' + source + '$', 'iu');
    return (path: string) => matcher.test(pattern.includes('/') ? path : basename(path));
  });
  return path => matchers.some(matches => matches(path));
}

interface SearchSnapshot {
  value: FileSearchReport;
  versions: Map<string, string>;
  caseSensitive: boolean;
  skipped: number;
}

export function workspaceSearch(files: FileEnvironment, directory: string, root: string, query: string,
  filters: Record<string, unknown>, limit: number, signal: AbortSignal,
  visitDirectory?: (path: string, info: Stats) => void): SearchSnapshot {
  if (/[\r\n]/.test(query)) throw new Error('工作区搜索仅支持单行文字');
  const include = typeof filters.include === 'string' ? filters.include.trim() : '';
  const exclude = typeof filters.exclude === 'string' ? filters.exclude.trim() : '';
  const included = pathFilter(include);
  const excluded = pathFilter(exclude);
  const hasInclude = include.split(',').some(value => value.trim());
  const caseSensitive = filters.caseSensitive === true;
  const names = filters.kind === 'name';
  const matcher = literal(query, caseSensitive);
  const hits: FileSearchReport['hits'] = [];
  const versions = new Map<string, string>();
  const fingerprint = createHash('sha256').update(JSON.stringify([root, query, include, exclude, caseSensitive, names]));
  const pending = [root];
  let count = 0;
  let rows = 0;
  let skipped = 0;
  while (pending.length) {
    signal.throwIfAborted();
    const path = pending.pop();
    if (path === undefined) break;
    if (inside(directory, path) || files.realpathSync(path) !== path) continue;
    const info = files.statSync(path);
    const name = relative(root, path).split(sep).join('/') || basename(path);
    const accepted = (!hasInclude || included(name)) && !excluded(name);
    if (names && accepted) {
      const match = name.matchAll(matcher).next().value;
      if (match) {
        rows++;
        count++;
        if (hits.length < limit) hits.push({ path, line: 1, column: match.index + 1, length: match[0].length, text: name });
        const identity = String(info.ino);
        versions.set(path, identity);
        fingerprint.update(JSON.stringify([path, identity]));
      }
    }
    if (info.isDirectory()) {
      visitDirectory?.(path, info);
      const entries = files.readdirSync(path, { withFileTypes: true })
        .filter(entry => (entry.isDirectory() || entry.isFile()) && !entry.name.startsWith('.'))
        .sort((a, b) => a.name < b.name ? 1 : a.name > b.name ? -1 : 0);
      pending.push(...entries.map(entry => join(path, entry.name)));
      continue;
    }
    if (names || !accepted || !info.isFile()) continue;
    if (info.size > maxSearchBytes) { skipped++; continue }
    const bytes = files.readFileSync(path);
    if (fileKind(path, bytes.subarray(0, 8192)).kind !== 'text') { skipped++; continue }
    let source: string;
    try { source = decoded(bytes).text } catch { skipped++; continue }
    const before = count;
    for (const [index, line] of source.split(/\r\n|\r|\n/).entries()) {
      let first: RegExpExecArray | undefined;
      for (const match of line.matchAll(matcher)) {
        first ??= match;
        count += 1;
      }
      if (!first) continue;
      rows += 1;
      if (hits.length < limit) hits.push({ path, line: index + 1, column: first.index + 1, length: first[0].length, text: line });
    }
    if (before === count) continue;
    const version = versionOf(bytes);
    versions.set(path, version);
    fingerprint.update(JSON.stringify([path, version]));
  }
  return { value: { hits, paths: [...versions.keys()], count, rows, version: fingerprint.digest('hex') }, versions, caseSensitive, skipped };
}

export function workspaceReplace(files: FileEnvironment, root: string, query: string, replacement: string,
  preview: SearchSnapshot, signal: AbortSignal): FileReplaceReport {
  const matcher = literal(query, preview.caseSensitive);
  const applied: { path: string; before: Buffer; after: Buffer; mode: number }[] = [];
  let count = 0;
  try {
    for (const [path, expected] of preview.versions) {
      signal.throwIfAborted();
      if (!inside(root, path) || files.realpathSync(path) !== path) throw new Error('路径已变化 ' + path);
      const before = files.readFileSync(path);
      if (versionOf(before) !== expected) throw new Error('文件已被外部修改 ' + path);
      const source = decoded(before).text;
      const updated = source.replace(matcher, match => {
        if (match !== replacement) count += 1;
        return replacement;
      });
      if (source === updated) continue;
      const after = encoded(updated, before);
      const mode = files.statSync(path).mode & 0o777;
      files.atomicWrite(path, after, mode);
      applied.push({ path, before, after, mode });
    }
  } catch (error) {
    const failed: string[] = [];
    for (const entry of applied.reverse()) {
      try {
        if (files.realpathSync(entry.path) !== entry.path || !entry.after.equals(files.readFileSync(entry.path))) {
          failed.push(entry.path);
          continue;
        }
        files.atomicWrite(entry.path, entry.before, entry.mode);
      } catch { failed.push(entry.path) }
    }
    if (failed.length) throw new Error((error instanceof Error ? error.message : String(error)) + '。无法还原 ' + failed.join('、'));
    throw error;
  }
  return { paths: applied.map(entry => entry.path), count };
}
