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
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { createReadStream } from 'node:fs';
import { appendFile, mkdir, rename, stat, writeFile } from 'node:fs/promises';
import { basename, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const platforms = [
  ['darwin-arm64', 'macos-15', 'dmg', 'macos-arm64.dmg'],
  ['darwin-x64', 'macos-15-intel', 'dmg', 'macos-x64.dmg'],
  ['win32-x64', 'windows-2025', 'exe', 'windows-x64-setup.exe'],
  ['linux-x64', 'ubuntu-24.04', 'deb', 'linux-x64.deb', 'amd64'],
  ['linux-arm64', 'ubuntu-24.04-arm', 'deb', 'linux-arm64.deb', 'arm64'],
];
const fullSha = /^[a-f0-9]{40}$/u;
const fixedTag = /^v(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)$/u;
const root = 'https://mokrew.com';

function requireCondition(value, message) {
  if (!value) throw new Error(message);
}

function github(repo) {
  const gh = (...args) => execFileSync('gh', args, { encoding: 'utf8', maxBuffer: 32 * 1024 * 1024 });
  const endpoint = path => 'repos/' + repo + '/' + path;
  const get = path => JSON.parse(gh('api', endpoint(path)));
  const list = path => JSON.parse(gh('api', endpoint(path), '--paginate', '--slurp')).flat();
  return {
    get, list,
    content: (commit, path) => gh('api', endpoint('contents/' + path + '?ref=' + commit),
      '--header', 'Accept: application/vnd.github.raw+json'),
    release: (...args) => gh('release', ...args, '--repo', repo),
    moveDev: sha => gh('api', endpoint('git/refs/tags/dev'), '--method', 'PATCH', '-f', 'sha=' + sha, '-F', 'force=true'),
    moveSeries: (tag, sha) => {
      requireCondition(/^v\d+\.\d+$/u.test(tag), 'Only a series tag can move');
      gh('api', endpoint('git/refs/tags/' + tag), '--method', 'PATCH', '-f', 'sha=' + sha, '-F', 'force=true');
    },
    rename: (id, name) => gh('api', endpoint('releases/assets/' + id), '--method', 'PATCH', '-f', 'name=' + name),
    putRegistry: (sha, content, branch) => gh('api', endpoint('contents/docs/versions.json'), '--method', 'PUT',
      '-f', 'message=Record published Mokrew channels', '-f', 'branch=' + branch, '-f', 'sha=' + sha,
      '-f', 'content=' + Buffer.from(content).toString('base64')),
    remove: id => gh('api', endpoint('releases/assets/' + id), '--method', 'DELETE'),
  };
}

export function releaseNames(version) {
  return platforms.map(([, , , suffix]) => 'mokrew-' + version + '-' + suffix);
}

export function seriesOf(version) {
  requireCondition(fixedTag.test('v' + version), 'Invalid release version ' + version);
  return version.slice(0, version.lastIndexOf('.'));
}

export function releaseArticle(source, version, lang) {
  const series = seriesOf(version);
  const heading = lang === 'en' ? '## Release history' : '## 更新记录';
  const article = source.replaceAll('\r\n', '\n').trim();
  const [title, summary] = article.split(/\n\s*\n/u);
  const parts = article.split('\n' + heading + '\n');
  requireCondition(title === '# Mokrew ' + series && summary && !summary.startsWith('#') && parts.length === 2
    && !/\bTODO\b/u.test(article), 'Complete the ' + lang + ' release article for ' + series);
  const entries = parts[1].trim().split(/(?=^### )/mu);
  let previous;
  const history = entries.map(section => {
    const match = section.match(/^### (\d+\.\d+\.\d+) · (\d{4}-\d\d-\d\d)\n\s*(\S[\s\S]*)$/u);
    requireCondition(match && seriesOf(match[1]) === series && (previous ? BigInt(match[1].split('.')[2]) < previous : match[1] === version)
      && Number.isFinite(Date.parse(match[2])) && new Date(match[2]).toISOString().startsWith(match[2]),
    'Invalid or unordered ' + lang + ' history for ' + version);
    previous = BigInt(match[1].split('.')[2]);
    return match[1] + '@' + match[2];
  });
  requireCondition(previous === 0n, 'Missing initial release for ' + series);
  return { summary, history: history.join(','), changes: parts[1].trim() };
}

export function seriesNotes(api, version, commit, publishedAt, docsCommit = commit, builtFrom = commit) {
  const series = seriesOf(version);
  const link = root + '/releases/' + series;
  const read = lang => releaseArticle(api.content(docsCommit, 'docs/' + series + '/' + lang + '/release.md'), version, lang);
  const en = read('en');
  const zh = read('zh-CN');
  requireCondition(en.history === zh.history, 'Bilingual history mismatch');
  return [en.summary, '[Release notes and downloads](' + link + '?lang=en) · [Guide](' + root + '/guide/' + series + '?lang=en)',
    en.changes, '<details>\n<summary>简体中文</summary>', zh.summary,
    '[发布说明和下载](' + link + '?lang=zh-CN) · [使用指南](' + root + '/guide/' + series + '?lang=zh-CN)',
    zh.changes, '</details>', '[v' + version + '](https://github.com/isJDongYa/mokrew/tree/v' + version + ') · ' +
    '[Build source](https://github.com/isJDongYa/mokrew/tree/' + builtFrom + ')',
    '<!-- mokrew-series ' + version + ' ' + commit + ' ' + publishedAt + ' ' + builtFrom + ' -->'].join('\n\n');
}

export function verifySeries(release, tag) {
  const match = release?.body?.match(/<!-- mokrew-series (\S+) ([0-9a-f]{40}) (\S+) ([0-9a-f]{40}) -->/u);
  requireCondition(match && release.tag_name === tag && !release.draft && !release.prerelease &&
    tag === 'v' + seriesOf(match[1]) && Number.isFinite(Date.parse(match[3])), 'Invalid published series ' + tag);
  const names = new Set(release.assets.filter(a => a.state === 'uploaded' && a.size > 0).map(a => a.name));
  for (const name of [...releaseNames(match[1]), 'SHA256SUMS']) {
    requireCondition(names.has(name), 'Incomplete release, missing ' + name);
  }
  return { version: match[1], commit: match[2], publishedAt: match[3], builtFrom: match[4] };
}

function checkSeries(api, tag) {
  const info = verifySeries(api.get('releases/tags/' + tag), tag);
  for (const ref of [tag, 'v' + info.version]) requireCondition(api.get('commits/refs/tags/' + ref).sha === info.commit,
    'Tag and release disagree ' + ref);
  return info;
}

export function developmentBuild(version, run, commit) {
  requireCondition(fixedTag.test('v' + version) && /^[1-9]\d*$/u.test(run) && fullSha.test(commit), 'Invalid development identity');
  return `${version}-dev.${run}.${commit.slice(0, 12)}`;
}

export function planRelease(env, api) {
  const { RELEASE_ACTION: action, RELEASE_TARGET: target, GITHUB_RUN_ID: run, GITHUB_SHA: head } = env;
  const dev = action === 'dev';
  requireCondition(['series', 'patch', 'dev', 'stable'].includes(action), 'Unknown release operation');
  if (action === 'stable') {
    requireCondition(/^v\d+\.\d+$/u.test(target), 'Expected vX.Y');
    const { commit, version } = checkSeries(api, target);
    return { commit, tag: target, version, targets: [] };
  }
  requireCondition(dev ? !target || fullSha.test(target) : fixedTag.test(target), 'Expected vX.Y.Z or a full development commit');
  const tag = dev ? 'dev' : target;
  const commit = dev ? target || head : api.get('commits/refs/tags/' + tag).sha;
  requireCondition(fullSha.test(commit) && /^\d+$/u.test(run), 'Invalid GitHub build identity');
  if (dev && commit !== head) {
    const comparison = api.get('compare/' + commit + '...' + head);
    requireCondition(comparison.merge_base_commit.sha === commit, 'Select a commit on the default branch');
  }
  const { version } = JSON.parse(api.content(commit, 'package.json'));
  requireCondition(fixedTag.test('v' + version) && (dev || tag === 'v' + version), 'Tag must match package.json');
  let resuming = false;
  if (!dev) {
    const series = seriesOf(version);
    const prior = api.list('releases?per_page=100').find(item => item.tag_name === 'v' + series);
    requireCondition(!prior || !prior.immutable, 'The series release is immutable');
    const notes = seriesNotes(api, version, commit, 'preview');
    if (prior) {
      const current = checkSeries(api, prior.tag_name);
      resuming = current.version === version && current.commit === commit;
      requireCondition(resuming || (action === 'patch' && BigInt(version.split('.')[2]) > BigInt(current.version.split('.')[2])),
        'A patch must advance the series');
      const history = new Set(notes.split('\n').filter(line => line.startsWith('### ')));
      requireCondition(notes.includes('\n### ' + current.version + ' · ') &&
        prior.body.split(/\r?\n/u).filter(line => /^### \d+\.\d+\.\d+ · /u.test(line)).every(line => history.has(line)),
        'Keep published versions and dates in the series history');
    } else {
      requireCondition(action === 'series' && version.endsWith('.0'), 'A new series starts at X.Y.0');
    }
    if (head !== commit) requireCondition(notes === seriesNotes(api, version, commit, 'preview', head),
      'Sync both release articles to the default branch first');
  }
  const prefix = `mokrew-${tag}-${commit}-`;
  const artifacts = api.list('actions/artifacts?per_page=100').flatMap(page => page.artifacts)
    .filter(item => !item.expired && item.name.startsWith(prefix) && item.workflow_run.head_branch === env.GITHUB_REF_NAME
      && item.workflow_run.head_repository_id === item.workflow_run.repository_id);
  const previous = Math.max(0, ...artifacts.map(item => item.workflow_run.id).filter(id => id < Number(run)));
  if (previous && (!dev || api.get('actions/runs/' + previous).conclusion === 'failure')) {
    throw new Error('Retry failed platforms in the original run with gh run rerun ' + previous + ' --failed');
  }
  const ready = new Set(artifacts.filter(item => String(item.workflow_run.id) === run).map(item => item.name));
  const targets = platforms.filter(([target]) => !ready.has(prefix + target))
    .map(([target, runner, extension, , deb_arch]) => ({ target, runner, extension, deb_arch }));
  requireCondition(!resuming || targets.length === 0, 'Release already exists');
  return { tag, commit, version, targets, build: dev ? developmentBuild(version, run, commit) : '' };
}

export function prepareArchive(folder, version, build = version) {
  const formats = ['third-party-notices.zip', 'sbom.cdx.json', 'audit.txt'];
  const inputs = platforms.flatMap(([target]) => formats.map(extension =>
    join('compliance', `mokrew-${version}-${target}-full-${extension}`)));
  inputs.push(`mokrew-v${version}-source.zip`);
  return stageFiles(folder, 'archive', inputs, version, build);
}

export function prepareFiles(folder, version, build = version) {
  const inputs = releaseNames(version).map(name => join('installers', name));
  return stageFiles(folder, 'publish', inputs, version, build);
}

async function stageFiles(folder, destination, inputs, version, build) {
  const output = join(folder, destination);
  await mkdir(output);
  const files = [];
  for (const input of inputs) {
    const name = basename(input);
    const file = join(output, name.replace(version, build));
    await rename(join(folder, input), file);
    const { size } = await stat(file);
    requireCondition(size > 0, 'Empty asset ' + name);
    const hash = createHash('sha256');
    for await (const chunk of createReadStream(file)) hash.update(chunk);
    files.push({ file, size, digest: hash.digest('hex') });
  }
  const sums = files.map(({ digest, file }) => digest + '  ' + basename(file) + '\n').join('');
  const file = join(output, build === version ? 'SHA256SUMS' : 'SHA256SUMS-' + build);
  await writeFile(file, sums);
  files.push({ file, size: Buffer.byteLength(sums), digest: createHash('sha256').update(sums).digest('hex') });
  return files;
}

function confirmAssets(api, id, files) {
  const assets = api.list('releases/' + id + '/assets?per_page=100');
  for (const { file, size, digest } of files) {
    const asset = assets.find(item => item.name === basename(file));
    requireCondition(asset?.state === 'uploaded' && asset.size === size && asset.digest === 'sha256:' + digest,
      'Unverified GitHub asset ' + basename(file));
  }
  return assets;
}

export function updateDevelopment(api, files, build, commit, now) {
  const prior = api.list('releases?per_page=100').find(item => item.tag_name === 'dev');
  requireCondition(!prior || (prior.prerelease && !prior.draft && !prior.immutable), 'Expected a mutable dev pre-release');
  const notes = [
    `Development build · ${now} · ` + commit.slice(0, 12),
    '[Development guide](' + root + '/guide/dev?lang=en)',
    '<details>\n<summary>简体中文</summary>', '开发版 · ' + now + ' · ' + commit.slice(0, 12),
    '[开发版指南](' + root + '/guide/dev?lang=zh-CN)', '</details>',
    `<!-- mokrew-dev ${build} ${commit} ${now} -->`,
  ].join('\n\n');
  const flags = ['--title', 'Mokrew Development Build', '--prerelease', '--latest=false', '--notes', notes];
  if (!prior) {
    api.release('create', 'dev', '--target', commit, ...flags, ...files.map(item => item.file));
    confirmAssets(api, api.get('releases/tags/dev').id, files);
    return;
  }
  // Never overwrite a live asset. Each generation has distinct names.
  const publishedRun = prior.body?.match(/<!-- mokrew-dev \d+\.\d+\.\d+-dev\.(\d+)\./u)?.[1];
  requireCondition(!publishedRun || BigInt(publishedRun) <= BigInt(build.split('-dev.')[1].split('.')[0]),
    'A newer development run has already been published');
  const original = api.get('commits/refs/tags/dev').sha;
  const current = api.list('releases/' + prior.id + '/assets?per_page=100');
  const missing = files.filter(item => !current.some(asset => asset.name === basename(item.file)));
  if (missing.length) api.release('upload', 'dev', ...missing.map(item => item.file));
  const verified = confirmAssets(api, prior.id, files);
  requireCondition(api.get('commits/refs/tags/dev').sha === original, 'dev moved during upload');
  if (original !== commit) api.moveDev(commit);
  try {
    api.release('edit', 'dev', '--verify-tag', ...flags);
  } catch (error) {
    if (original !== commit) api.moveDev(original);
    throw error;
  }
  const keep = new Set(files.map(item => basename(item.file)));
  for (const asset of verified) {
    if (!keep.has(asset.name) && /^(?:mokrew-v?|SHA256SUMS-)\d+\.\d+\.\d+-dev\.\d+\.[0-9a-f]{12}(?:-|$)/u.test(asset.name)) {
      api.remove(asset.id);
    }
  }
}

export function updatedRegistry(registry, action, version, devBuild) {
  const next = structuredClone(registry);
  if (action === 'dev') next.dev = devBuild;
  else {
    const series = seriesOf(version);
    if (action === 'stable') {
      requireCondition(next.series[series]?.current === version, 'Series is not registered at ' + version);
      next.stable = series;
    } else {
      const prior = next.series[series]?.current;
      requireCondition(!prior || BigInt(prior.split('.')[2]) <= BigInt(version.split('.')[2]), 'A newer patch is already registered');
      next.series[series] = { current: version };
      if (!next.stable || (action === 'series' && series.localeCompare(next.stable, 'en', { numeric: true }) > 0)) next.stable = series;
    }
  }
  return next;
}

function removeSuperseded(api, assets, version) {
  const base = seriesOf(version);
  const patch = BigInt(version.split('.')[2]);
  for (const asset of assets) {
    const old = /^(?:mokrew-|SHA256SUMS-)(\d+\.\d+\.\d+)(?:-|$)/u.exec(asset.name)?.[1];
    if (old && seriesOf(old) === base && BigInt(old.split('.')[2]) < patch &&
      [...releaseNames(old), 'SHA256SUMS-' + old].includes(asset.name)) api.remove(asset.id);
  }
}

// All installer names include the patch. Replace the shared checksum only after verifying the entire upload.
export async function publishSeries(api, prior, files, { version, commit, notes, stable, action }) {
  const series = seriesOf(version);
  const tag = 'v' + series;
  const flags = ['--title', 'Mokrew ' + series + ' (v' + version + ')', '--notes', notes, '--latest=' + stable];
  if (!prior) {
    requireCondition(action === 'series' && version.endsWith('.0'), 'Expected a new series');
    api.release('create', tag, '--target', commit, ...flags, ...files.map(item => item.file));
    const created = api.get('releases/tags/' + tag);
    confirmAssets(api, created.id, files);
    checkSeries(api, tag);
    return;
  }
  requireCondition(!prior.immutable, 'The series release is immutable');
  const current = checkSeries(api, tag);
  if (version === current.version) {
    requireCondition(commit === current.commit, 'Cannot replace an exact version');
    removeSuperseded(api, confirmAssets(api, prior.id, files), version);
    return;
  }
  requireCondition(action === 'patch' && BigInt(version.split('.')[2]) > BigInt(current.version.split('.')[2]),
    'A patch must advance the series');
  const sums = files.at(-1);
  const staged = { ...sums, file: sums.file + '-' + version };
  await rename(sums.file, staged.file);
  const pending = [...files.slice(0, -1), staged];
  const existing = api.list('releases/' + prior.id + '/assets?per_page=100');
  const missing = pending.filter(item => !existing.some(asset => asset.name === basename(item.file)));
  if (missing.length) api.release('upload', tag, ...missing.map(item => item.file));
  const verified = confirmAssets(api, prior.id, pending);
  const previous = verified.find(a => a.name === 'SHA256SUMS');
  const replacement = verified.find(a => a.name === basename(staged.file));
  requireCondition(checkSeries(api, tag).commit === current.commit && api.get('commits/refs/tags/v' + version).sha === commit,
    'Tags moved during upload');
  const undo = [];
  try {
    api.rename(previous.id, 'SHA256SUMS-' + current.version);
    undo.push(() => api.rename(previous.id,'SHA256SUMS'));
    api.rename(replacement.id, 'SHA256SUMS');
    undo.push(() => api.rename(replacement.id,basename(staged.file)));
    confirmAssets(api, prior.id, files);
    api.moveSeries(tag, commit);
    undo.push(() => api.moveSeries(tag,current.commit));
    api.release('edit', tag, '--verify-tag', ...flags);
  } catch (error) {
    for (const restore of undo.reverse()) {
      try { restore(); } catch (failure) { console.error('Rollback failed', failure.message); }
    }
    throw error;
  }
  requireCondition(checkSeries(api, tag).version === version, 'Series update was not confirmed');
  removeSuperseded(api, confirmAssets(api, prior.id, files), version);
}

export async function publishRelease(env, api) {
  const { RELEASE_ACTION: action, RELEASE_TAG: tag, RELEASE_COMMIT: commit, RELEASE_VERSION: version } = env;
  const branch = env.GITHUB_REF_NAME;
  const state = api.get('contents/docs/versions.json?ref=' + branch);
  const registry = JSON.parse(Buffer.from(state.content, 'base64'));
  const build = action === 'dev' ? developmentBuild(version, env.GITHUB_RUN_ID, commit) : undefined;
  const next = updatedRegistry(registry, action, version, build);
  if (action === 'dev') {
    const files = await prepareFiles('assets', version, build);
    updateDevelopment(api, files, build, commit, new Date().toISOString());
  } else if (action === 'stable') {
    const current = checkSeries(api, tag);
    requireCondition(current.commit === commit && current.version === version, 'Stable target moved');
    api.release('edit', tag, '--latest', '--verify-tag');
  } else {
    requireCondition(['series','patch'].includes(action) && tag === 'v' + version && fixedTag.test(tag), 'Invalid release');
    requireCondition(api.get('commits/refs/tags/' + tag).sha === commit, 'Tag moved during the build');
    const series = seriesOf(version);
    const prior = api.list('releases?per_page=100').find(item => item.tag_name === 'v' + series);
    const files = await prepareFiles('assets', version);
    const notes = seriesNotes(api, version, commit, new Date().toISOString());
    await publishSeries(api, prior, files, { version, commit, notes, stable: next.stable === series, action });
  }
  requireCondition(!next.stable || api.get('releases/latest').tag_name === 'v' + next.stable, 'Unexpected GitHub Latest');
  if (JSON.stringify(next) !== JSON.stringify(registry)) api.putRegistry(state.sha, JSON.stringify(next, null, 2) + '\n', branch);
}

if (fileURLToPath(import.meta.url) === process.argv[1]) {
  const env = process.env;
  const api = github(env.GITHUB_REPOSITORY);
  if (process.argv[2] === 'prepare') {
    const result = planRelease(env, api);
    for (const [key, value] of Object.entries(result)) {
      await appendFile(env.GITHUB_OUTPUT, key + '=' + (Array.isArray(value) ? JSON.stringify(value) : value) + '\n');
    }
    await appendFile(env.GITHUB_STEP_SUMMARY, `Retry failed jobs with \`gh run rerun ${env.GITHUB_RUN_ID} --failed\`.\n`);
  } else if (process.argv[2] === 'archive') {
    await prepareArchive('assets', env.RELEASE_VERSION, env.RELEASE_BUILD || env.RELEASE_VERSION);
  } else if (process.argv[2] === 'publish') {
    await publishRelease(env, api);
    await appendFile(env.GITHUB_STEP_SUMMARY, `Synchronize the website with \`npm run release -- sync\`.\n`);
  } else throw new Error('Expected prepare, archive or publish');
}
