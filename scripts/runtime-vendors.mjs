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

import { cpSync, existsSync, writeFileSync } from 'node:fs';
import { basename, join, relative, sep } from 'node:path';
import { noticeFile } from './third-party.mjs';

// Scope each rule to the audited consumer and version. Other consumers
// still pull in their own dependencies, including hoisted ones.
const rules = new Map([
  ['node-pty@1.1.0', { omit: ['node-addon-api'] }], // Native build headers.
  ['cfb@1.2.2', { omit: ['adler-32', 'crc-32'] }], // cfb.js embeds its checksum code.
  ['bidi-js@1.1.0', { omit: ['require-from-string'] }], // Build tool.
  ['ajv@8.20.0', { exclude: ['lib', 'dist/standalone'], omit: ['require-from-string'] }],
  ['zod@4.6.7', { exclude: ['src'] }],

  // Match growth.server's /vendor/ routes. Keep dynamic trees intact for
  // languages, workers, icons, math fonts and extensions.
  ['monaco-editor@0.52.2', { assets: ['min'] }],
  ['lucide-static@1.83.0', { assets: ['icons'] }],
  ['katex@0.16.46', { assets: ['dist'], omit: ['commander'] }], // Upstream CLI only.
  ['dompurify@3.3.3', { assets: ['dist/purify.min.js'], omit: ['@types/trusted-types'] }],
  ['@xterm/xterm@5.5.0', { assets: ['lib/xterm.js', 'css/xterm.css'] }],
  ['@xterm/addon-fit@0.10.0', { assets: ['lib/addon-fit.js'] }],
]);

export function omittedDependencies(name, version) {
  return rules.get(name + '@' + version)?.omit ?? [];
}

export function copyVendorFiles(source, destination, { name, version }) {
  const { assets, exclude } = rules.get(name + '@' + version) ?? {};
  cpSync(source, destination, { recursive: true, filter(file) {
    const path = relative(source, file).split(sep).join('/');
    if (!path || path === 'package.json') return true;
    if (basename(file) === 'node_modules' || exclude?.includes(path)) return false;
    if (assets) {
      if (!path.includes('/') && (noticeFile(path) || /^readme\b/iu.test(path))) return true;
      return assets.some(asset => path === asset || path.startsWith(asset + '/') || asset.startsWith(path + '/'));
    }
    return !/^(?:tests?|\.git)$/u.test(basename(file)) && !/(?:\.map|\.d\.[cm]?ts)$/u.test(path);
  } });
  for (const path of assets ?? []) {
    if (!existsSync(join(destination, path))) throw new Error('安装包缺少网页资源 ' + name + '/' + path);
  }
}

// Keep installed metadata in sync with the graph used to generate notices.
// Never change the original manifest or the npm lockfile.
export function writeRuntimeManifest(destination, manifest) {
  const runtime = { ...manifest };
  for (const field of ['devDependencies', 'scripts', 'types', 'typings', 'typesVersions']) delete runtime[field];
  const omitted = omittedDependencies(runtime.name, runtime.version);
  for (const field of ['dependencies', 'optionalDependencies', 'peerDependencies', 'peerDependenciesMeta']) {
    if (!runtime[field] || !omitted.length) continue;
    runtime[field] = { ...runtime[field] };
    for (const name of omitted) delete runtime[field][name];
    if (!Object.keys(runtime[field]).length) delete runtime[field];
  }
  if (rules.get(runtime.name + '@' + runtime.version)?.assets) {
    delete runtime.bin;
    delete runtime.module;
    if (runtime.main && !existsSync(join(destination, runtime.main))) {
      delete runtime.main;
      delete runtime.exports;
    }
  }
  writeFileSync(join(destination, 'package.json'), JSON.stringify(runtime, null, 2) + '\n');
}
