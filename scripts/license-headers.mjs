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
import { existsSync, readdirSync, writeFileSync } from 'node:fs';
import { extname, join, relative, sep } from 'node:path';
import { local, packages, policy, root, text } from './license-policy.mjs';

const family = 'LicenseRef-Mokrew-';
const marker = 'SPDX-License-Identifier: ' + family;
export const identifier = family + policy.version;
export const copyright = 'Copyright (c) ' + policy.copyrightYear + ' ' + policy.owner;
export const nativeNotice = 'Mokrew ' + copyright + '. ' + policy.name + ' ' + policy.version + ' (' + identifier + ').';
const lines = [
  'Mokrew',
  copyright,
  'SPDX-License-Identifier: ' + identifier,
  '',
  'Licensed under the ' + policy.name + ' ' + policy.version + '.',
  'Free for personal, non-commercial use. Commercial use requires prior authorization.',
  'Third-party materials retain their own terms.',
  policy.repository + '/blob/main/LICENSE',
];
const block = ['/*!', ...lines.map(line => line ? ' * ' + line : ' *'), ' */'].join('\n');
const html = ['<!--', ...lines, '-->'].join('\n');
const comment = prefix => lines.map(line => line ? prefix + ' ' + line : prefix).join('\n');
const hash = comment('#');
const batch = comment('rem');
const shell = new Set(['.py', '.sh', '.command', '.ps1', '.yml', '.yaml']);
const code = new Set(['.rs', '.ts', '.tsx', '.mts', '.cts', '.js', '.jsx', '.mjs', '.cjs', '.css',
  '.c', '.h', '.cc', '.cpp', '.m', '.mm', '.cs', '.swift', '.html', '.cmd', ...shell]);

// These files contain upstream tables. Keep their attribution and pinned bytes intact.
const upstream = new Set([
  'document/drawing/shapePresets',
  'document/drawing/textWarpPresets',
  'growth.document.pdf/engine/pdfRuntime/font/pdfStandardEncodingTables',
]);
const excluded = new Set(['node_modules', '.git', 'vendor', 'third-party', 'preview-mermaid', '__pycache__']);
export function isOwnedCode(name, path) {
  if (!code.has(extname(path)) || path.split('/').some(part => excluded.has(part))) return false;
  if (name === 'mokrew') return true;
  if (!policy.official.includes(name)) return false;
  const key = name.slice('@mokrew/'.length) + '/' + path.replace(/^(?:dist|src)\//u, '').replace(/\.(?:ts|js)$/u, '');
  return !upstream.has(key);
}

function layout(file, source) {
  const ext = extname(file);
  const eol = source.match(/\r?\n/u)?.[0] ?? '\n';
  const hashComment = shell.has(ext) || source.startsWith('#!/bin/sh');
  const template = ext === '.html' ? html : ext === '.cmd' ? batch : hashComment ? hash : block;
  const header = template.replaceAll('\n', eol);
  // Interpreters and parsers must still see these directives first.
  const preamble = source.match(/^\uFEFF?(?:(?:#![^\r\n]*|<!doctype html>|@charset [^\r\n]+;|@echo off)\r?\n)?/iu)[0];
  const encoding = ext === '.py' ? source.slice(preamble.length).match(/^[ \t]*#.*?coding[:=][^\r\n]*\r?\n/u)?.[0] ?? '' : '';
  return { prefix: preamble + encoding, header, eol };
}

export function checkHeader(file, source) {
  const { prefix, header, eol } = layout(file, source);
  const start = prefix + header + eol;
  if (!source.startsWith(start) || source.includes(marker, start.length))
    throw new Error('Missing, outdated or repeated Mokrew license header in ' + file);
}

export function stripHeader(file, source) {
  const { prefix, header, eol } = layout(file, source);
  const start = prefix + header + eol;
  return source.startsWith(start) ? prefix + source.slice(start.length) : source;
}

// Bundlers can collect legal comments at the end of the file. Move only our
// complete notice to the top and leave all unrelated legal comments in place.
export function withHeader(file, source) {
  const { prefix, header, eol } = layout(file, source);
  const body = source.slice(prefix.length);
  const clean = body.replaceAll(header + eol, '').replaceAll(header, '');
  const result = prefix + header + eol + clean;
  checkHeader(file, result);
  return result;
}

function* files(directory, ignore) {
  for (const item of readdirSync(directory, { withFileTypes: true })) {
    const file = join(directory, item.name);
    if (item.isDirectory() && !excluded.has(item.name) && !ignore.has(item.name)) yield* files(file, ignore);
    if (item.isFile() && code.has(extname(file))) yield file;
  }
}

function previousHeaderLength(body) {
  const end = body.startsWith('/*!') ? /^ \*\/\r?\n/mu
    : body.startsWith('<!--') ? /^-->\r?\n/mu
    : /^(?:#|rem) https:\/\/[^\r\n]+\/LICENSE\r?\n/mu;
  const match = end.exec(body.slice(0, 1024));
  if (!match) return 0;
  const length = match.index + match[0].length;
  const notice = body.slice(0, length);
  return /^(?:\/\*!\r?\n \* |<!--\r?\n|# |rem )Mokrew\r?\n/u.test(notice) && notice.includes(marker) ? length : 0;
}

export function sourceHeaders(write = false) {
  let changed = 0;
  const invalid = [];
  const skip = new Set(['dist', 'libraries', 'coverage', 'target']);
  const check = (file, name, path) => {
    if (!isOwnedCode(name, path)) return;
    const value = text(file);
    const { prefix, header, eol } = layout(file, value);
    if (!value.startsWith(prefix + header + eol)) {
      if (!write) { invalid.push(local(file)); return }
      const body = value.slice(prefix.length);
      // Only replace a previous Mokrew header. Never absorb an unrelated notice.
      const updated = prefix + header + eol + body.slice(previousHeaderLength(body));
      checkHeader(file, updated);
      writeFileSync(file, updated);
      changed++;
    } else checkHeader(file, value);
  };
  for (const { directory, manifest } of packages()) {
    if (directory === root) {
      for (const part of ['scripts','tests','types','.github/workflows']) {
        if (existsSync(join(root,part))) for (const file of files(join(root,part),skip)) check(file,manifest.name,local(file));
      }
      for (const entry of readdirSync(root,{withFileTypes:true})) {
        if (entry.isFile() && code.has(extname(entry.name))) check(join(root,entry.name),manifest.name,entry.name);
      }
      continue;
    }
    if (!policy.official.includes(manifest.name)) continue;
    for (const file of files(directory,skip)) {
      const path = relative(directory,file).split(sep).join('/');
      if (/^assets\/(?:chrome-extension\/[^/]+\.js|(?:desktop|onboarding)-preload\.cjs)$/u.test(path)) continue;
      check(file,manifest.name,path);
    }
  }
  if (invalid.length) throw new Error('Run npm run license:sync to update ' + invalid.length + ' source headers\n' + invalid.slice(0,12).join('\n'));
  return changed;
}

export function verifyPackageHeaders(name, directory) {
  for (const file of files(directory, new Set(['LICENSES']))) {
    const path = relative(directory, file).split(sep).join('/');
    if (isOwnedCode(name,path)) checkHeader(file, text(file));
  }
}
