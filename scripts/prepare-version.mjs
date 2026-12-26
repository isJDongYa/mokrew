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
import { join } from 'node:path';
import { isDeepStrictEqual } from 'node:util';
import { local, packages, read, root, text } from './license-policy.mjs';
import { synchronize } from './sync-licenses.mjs';
import { seriesOf, releaseArticle } from './github-release.mjs';

const [option, ...args] = process.argv.slice(2);
const check = option === '--check';
const from = read(join(root, 'package.json')).version;
const to = check ? from : option;
if (args.length || !to) throw Error('Expected --check or X.Y.Z');
const current = seriesOf(from);
const next = seriesOf(to);
const dir = join(root, 'docs', next);
const config = join(root, 'docs/versions.json');
const registry = read(config);
if (registry.schema !== 2 || registry.version !== from || registry.product !== 'mokrew') throw Error('Incorrect release configuration');
if (!check && to.localeCompare(from, 'en', {numeric: true}) <= 0) throw Error('Choose a higher version on the target branch');
if (!check && next !== current && !to.endsWith('.0')) throw Error('Start a new series at patch zero');
const existing = existsSync(dir);
if (!existing && (check || next === current)) throw Error('Missing guide ' + next);
const pending = new Map();
if (!check) pending.set(config, JSON.stringify({ ...registry, version: to }, null, 2) + '\n');
function change(path, body) {
  if (body !== text(path)) pending.set(path,body);
}
const lockPath = join(root, 'package-lock.json');
const lock = read(lockPath);
const workspaces = packages();
const names = new Set(workspaces.map(({manifest}) => manifest.name));
for (const { directory, manifest } of workspaces) {
  const entry = lock.packages[local(directory)];
  if (manifest.version !== from || entry?.version !== from) throw Error('Version mismatch in ' + manifest.name);
  for (const item of [entry, manifest]) {
    item.version = to;
    for (const field of ['dependencies','devDependencies','optionalDependencies','peerDependencies']) {
      for (const [dep, value] of Object.entries(item[field] ?? {})) {
        if (!names.has(dep)) continue;
        if (value !== from) throw Error('Unexpected workspace dependency ' + manifest.name + ' -> ' + dep);
        item[field][dep] = to;
      }
    }
  }
  if (!check) {
    const path = join(directory, 'package.json');
    const updated = text(path).replace(/("([^"]+)"\s*:\s*")([^"]+)"/gu, (raw, prefix, name, value) =>
      value === from && (name === 'version' || names.has(name)) ? prefix + to + '"' : raw);
    change(path, isDeepStrictEqual(JSON.parse(updated), manifest) ? updated : JSON.stringify(manifest, null, 2) + '\n');
  }
  for (const kind of ['growth', 'seed', 'soil', 'sand']) {
    const file = join(directory,kind + '.json');
    if (!existsSync(file)) continue;
    const raw = text(file);
    if (JSON.parse(raw).version !== from) throw Error('Version mismatch in ' + file);
    const updated = raw.replace(/("version"\s*:\s*")([^"]+)"/u, '$1' + to + '"');
    if (JSON.parse(updated).version !== to) throw Error('Unknown declaration layout ' + file);
    change(file, updated);
  }
}
if (lock.version !== from) throw Error('Incorrect root lockfile version');
lock.version = to;
if (!check) change(lockPath, JSON.stringify(lock, null, 2) + '\n');
for (const name of ['README.md','README.zh-CN.md','GROWTH.md']) {
  const path = join(root, name);
  if (!text(path).includes('docs/' + current + '/')) throw Error('Outdated links in ' + name);
  change(path, text(path).replaceAll('docs/' + current + '/', 'docs/' + next + '/')
    .replaceAll('version ' + from, 'version ' + to).replaceAll('版本 ' + from, '版本 ' + to));
}
const langs = ['en','zh-CN'];
if (check) {
  if (pending.size) throw Error('Inconsistent metadata in ' + [...pending.keys()].join(', '));
  if (!text(join(dir,'assets/brand/version.svg')).includes('>' + to + '</text>')) throw Error('Outdated version badge');
  const articles = langs.map(lang => releaseArticle(text(join(dir, lang, 'release.md')), to, lang));
  if (articles[0].history !== articles[1].history) throw Error('Bilingual history mismatch');
  console.log('Mokrew ' + to + ' · ' + (workspaces.length-1) + ' workspace packages · ' + next + ' guide');
} else {
  // A new series inherits the working guide. Never change historical guides or the published channel selection.
  const template = current;
  const base = existing ? dir : join(root,'docs',template);
  const date = new Date().toISOString().slice(0,10);
  for (const lang of langs) {
    const source = join(base,lang);
    const cn = lang === 'zh-CN';
    const history = cn ? '## 更新记录' : '## Release history';
    const section = '### ' + to + ' · ' + date + '\n\n- TODO\n';
    const release = join(dir,lang,'release.md');
    if (!existing) {
      pending.set(release, '# Mokrew ' + next + '\n\nTODO\n\n' + history + '\n\n' + section);
    } else {
      const body = text(release);
      if (!body.includes(history)) throw Error('Missing history in ' + release);
      if (!body.includes('### ' + to + ' · ')) change(release,body.replace(history,history + '\n\n' + section.trimEnd()));
    }
    for (const name of ['README.md', 'development/contribute.md']) {
      const updated = text(join(source,name)).replaceAll('docs/' + (existing ? next : template) + '/', 'docs/' + next + '/')
        .replace(/\[\d+\.\d+ (Release notes|发布说明)\]/u, '[' + next + ' $1]');
      pending.set(join(dir,lang,name),updated);
    }
  }
  const badge = 'assets/brand/version.svg';
  pending.set(join(dir,badge),text(join(base,badge)).replaceAll(/\d+\.\d+\.\d+/gu,to));
  if (!existing) {
    cpSync(base,dir,{recursive:true,errorOnExist:true,force:false});
  }
  for (const [path, body] of pending) writeFileSync(path,body);
  synchronize(true);
  console.log('Prepared ' + to + '. Complete both docs/' + next + '/{en,zh-CN}/release.md files, then run npm run version:check.');
}
