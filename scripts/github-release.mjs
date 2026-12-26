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
    remove: id => gh('api', endpoint('releases/assets/' + id), '--method', 'DELETE'),
  };
}

export function releaseNames(version) {
  return platforms.map(([, , , suffix]) => 'mokrew-' + version + '-' + suffix);
}

function verifyStable(release, tag) {
  requireCondition(release?.tag_name === tag && !release.draft && !release.prerelease && fixedTag.test(tag),
    'Only a published, fixed release can be stable');
  const names = new Set(release.assets.filter(asset => asset.state === 'uploaded' && asset.size > 0).map(asset => asset.name));
  for (const name of [...releaseNames(tag.slice(1)), 'SHA256SUMS']) {
    requireCondition(names.has(name), 'Incomplete release, missing ' + name);
  }
}

export function developmentBuild(version, run, commit) {
  requireCondition(fixedTag.test('v' + version) && /^[1-9]\d*$/u.test(run) && fullSha.test(commit), 'Invalid development identity');
  return `${version}-dev.${run}.${commit.slice(0, 12)}`;
}

export function planRelease(env, api) {
  const { RELEASE_ACTION: action, RELEASE_TARGET: target, GITHUB_RUN_ID: run, GITHUB_SHA: head } = env;
  const dev = action === 'development';
  requireCondition(['release', 'development', 'stable'].includes(action), 'Unknown release operation');
  requireCondition(dev ? !target || fullSha.test(target) : fixedTag.test(target), 'Expected a version tag or a full development commit');
  const tag = dev ? 'dev' : target;
  const commit = dev ? target || head : api.get('commits/refs/tags/' + tag).sha;
  requireCondition(fullSha.test(commit) && /^\d+$/u.test(run), 'Invalid GitHub build identity');
  if (dev && commit !== head) {
    const comparison = api.get('compare/' + commit + '...' + head);
    requireCondition(comparison.merge_base_commit.sha === commit, 'Select a commit on the default branch');
  }
  const { version } = JSON.parse(api.content(commit, 'package.json'));
  requireCondition(fixedTag.test('v' + version) && (dev || tag === 'v' + version), 'Tag must match package.json');
  if (action === 'stable') {
    verifyStable(api.get('releases/tags/' + tag), tag);
    return { commit, tag, version, targets: [] };
  }
  if (!dev) {
    requireCondition(!api.list('releases?per_page=100').some(item => item.tag_name === tag), 'Release already exists');
    fixedNotes(api, version, commit);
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
  return { tag, commit, version, targets, build: dev ? developmentBuild(version, run, commit) : '' };
}

function fixedNotes(api, version, commit) {
  const link = root + '/releases/' + version;
  const summary = lang => {
    const article = api.content(commit, `docs/${version}/${lang}/release.md`).trim().split(/\r?\n\s*\r?\n/u);
    requireCondition(article[0] === '# Mokrew ' + version && article[1] && !article[1].startsWith('#'), 'Missing ' + lang + ' summary');
    return article[1];
  };
  return [summary('en'), '[Release notes and downloads](' + link + '?lang=en)',
    '<details>\n<summary>简体中文</summary>', summary('zh-CN'), '[发布说明和下载](' + link + '?lang=zh-CN)', '</details>'].join('\n\n');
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
    '[Development guide](' + root + '/guide/latest?lang=en)',
    '<details>\n<summary>简体中文</summary>', '开发版 · ' + now + ' · ' + commit.slice(0, 12),
    '[开发版指南](' + root + '/guide/latest?lang=zh-CN)', '</details>',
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

export async function publishRelease(env, api) {
  const { RELEASE_ACTION: action, RELEASE_TAG: tag, RELEASE_COMMIT: commit, RELEASE_VERSION: version } = env;
  if (action === 'development') {
    const build = developmentBuild(version, env.GITHUB_RUN_ID, commit);
    const files = await prepareFiles('assets', version, build);
    updateDevelopment(api, files, build, commit, new Date().toISOString());
    return;
  }
  requireCondition(fixedTag.test(tag) && tag === 'v' + version, 'Expected a fixed version');
  requireCondition(api.get('commits/refs/tags/' + tag).sha === commit, 'Tag moved during the build');
  if (action === 'stable') {
    verifyStable(api.get('releases/tags/' + tag), tag);
    api.release('edit', tag, '--latest', '--verify-tag');
    return;
  }
  requireCondition(action === 'release', 'Invalid operation');
  const files = await prepareFiles('assets', version);
  const notes = fixedNotes(api, version, commit);
  api.release('create', tag, '--verify-tag', '--latest', '--title', 'Mokrew ' + version, '--notes', notes,
    ...files.map(item => item.file));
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
    const command = env.RELEASE_ACTION === 'stable' ? 'stable' : env.RELEASE_TAG;
    await appendFile(env.GITHUB_STEP_SUMMARY, `Synchronize the website with \`npm run release:sync -- ${command}\`.\n`);
  } else throw new Error('Expected prepare, archive or publish');
}
