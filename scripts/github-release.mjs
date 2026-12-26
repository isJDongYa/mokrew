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
import { appendFile, mkdir, readFile, rename, stat, writeFile } from 'node:fs/promises';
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
const digest = /^[a-f0-9]{64}$/u;
const decimal = /^[1-9]\d*$/u;
const buildNumber = n => Number.isInteger(n) && n > 0 && n <= 65535;
const sha256 = value => createHash('sha256').update(value).digest('hex');
const json = async path => JSON.parse(await readFile(path, 'utf8'));
const targetIds = ['mac-arm64','mac-x64','win-x64','linux-x64','linux-arm64'];

function requireCondition(value, message) {
  if (!value) throw new Error(message);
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

// Only the candidate workflow consumes a run number. Re-running failed targets
// keeps the original commit and build identity. A new dispatch always gets a new B.
export function planBuild(env, config, manifest) {
  const { GITHUB_SHA: commit, GITHUB_RUN_ID: run, GITHUB_RUN_NUMBER: number, RELEASE_TARGET: version } = env;
  requireCondition(fullSha.test(commit) && decimal.test(run) && decimal.test(number) && buildNumber(Number(number)), 'Invalid candidate identity');
  requireCondition(config.schema === 2 && config.product === 'mokrew' && config.version === version
    && JSON.stringify(config.targets) === JSON.stringify(targetIds) && manifest.version === version
    && fixedTag.test('v' + version) && version.split('.').every(n => Number(n) <= 65535), 'Select the exact source version');
  const targets = platforms.map(([target, runner, extension, , deb_arch]) => ({ target, runner, extension, deb_arch }));
  return { version, build: Number(number), run, commit, targets };
}

async function evidence(file) {
  const { size } = await stat(file);
  requireCondition(size > 0, 'Empty file ' + file);
  const hash = createHash('sha256');
  for await (const chunk of createReadStream(file)) hash.update(chunk);
  return { name: basename(file), size, sha256: hash.digest('hex') };
}

const provenance = ({ version, build, run, commit }) => ({ version, build, run, commit });
const sameInput = (a, b) => JSON.stringify(provenance(a)) === JSON.stringify(provenance(b));
const archiveInputs = version => [
  ...platforms.flatMap(([target]) => ['third-party-notices.zip','sbom.cdx.json','audit.txt'].map(ext =>
    join('compliance', `mokrew-${version}-${target}-full-${ext}`))),
  `mokrew-v${version}-source.zip`,
];

async function platformReport(plan, env) {
  const index = platforms.findIndex(([target]) => target === env.MOKREW_CI_TARGET);
  const metadata = await json('dist/tree/package.json');
  const release = await json('dist/tree/LICENSES/release.json');
  requireCondition(index >= 0 && metadata.version === plan.version && metadata.build === plan.build
    && release.commit === plan.commit, 'Native package does not match the candidate');
  const signing = index < 2 ? (env.MOKREW_MAC_NOTARY_PROFILE ? 'developer-id-notarized' : 'adhoc') : 'unsigned';
  const record = {
    ...provenance(plan), target: targetIds[index], signing,
    file: await evidence(join('dist/installers', releaseNames(plan.version)[index])),
    lock: sha256(execFileSync('git', ['show', 'HEAD:package-lock.json'], { maxBuffer: 16 * 1024 * 1024 })),
    tree: (await evidence('dist/tree/tree-lock.json')).sha256,
    license: (await evidence('dist/tree/LICENSES/release.json')).sha256,
  };
  await writeFile('dist/' + record.target + '.proof.json', JSON.stringify(record) + '\n');
}

async function collect(folder, paths, output) {
  await mkdir(output, { recursive: true });
  const files = [];
  for (const input of paths) {
    const file = join(output, basename(input));
    await rename(join(folder, input), file);
    files.push(await evidence(file));
  }
  const sums = files.map(file => file.sha256 + '  ' + file.name + '\n').join('');
  const path = join(output, 'SHA256SUMS');
  await writeFile(path, sums);
  return [...files, await evidence(path)];
}

export async function assembleCandidate(folder, plan) {
  const archive = await collect(folder, archiveInputs(plan.version), join(folder, 'archive'));
  const output = join(folder, 'candidate');
  const files = await collect(folder, releaseNames(plan.version).map(name => join('installers', name)), output);
  const reports = await Promise.all(targetIds.map(target => json(join(folder, target + '.proof.json'))));
  const platforms = reports.map((report, i) => {
    requireCondition(sameInput(report,plan) && report.target === targetIds[i] && report.lock === reports[0].lock
      && [report.lock,report.tree,report.license].every(hash => digest.test(hash))
      && JSON.stringify(report.file) === JSON.stringify(files[i])
      && (i < 2 ? ['developer-id-notarized','adhoc'].includes(report.signing) : report.signing === 'unsigned'),
    'Inconsistent platform evidence for ' + targetIds[i]);
    return { target: report.target, signing: report.signing, tree: report.tree, license: report.license };
  });
  requireCondition(platforms[0].signing === platforms[1].signing, 'Mismatched macOS signing policies');
  const record = { schema: 2, product: 'mokrew', ...provenance(plan), sha256: files.at(-1).sha256, files,
    lock: reports[0].lock, platforms, archive: archive.at(-1).sha256 };
  for (const dir of [output, join(folder,'archive')]) {
    await writeFile(join(dir,'candidate.json'), JSON.stringify(record, null, 2) + '\n');
  }
  return record;
}

function assertCandidate(record) {
  requireCondition(record.schema === 2 && record.product === 'mokrew' && fixedTag.test('v' + record.version)
    && fullSha.test(record.commit) && buildNumber(record.build) && typeof record.run === 'string' && decimal.test(record.run)
    && [record.lock,record.archive,record.sha256].every(v => digest.test(v))
    && record.platforms?.length === 5 && record.platforms.every((p, i) => targetIds[i] === p.target
      && digest.test(p.license) && digest.test(p.tree) && (i < 2 ? ['adhoc','developer-id-notarized'].includes(p.signing) : p.signing === 'unsigned')),
  'Invalid candidate evidence');
  const names = [...releaseNames(record.version),'SHA256SUMS'];
  requireCondition(record.files?.length === names.length && names.every((name,i) => {
    const file = record.files[i];
    return file.name === name && Number.isSafeInteger(file.size) && file.size > 0 && digest.test(file.sha256);
  }), 'Expected five native installers and SHA256SUMS');
  const sums = record.files.slice(0,-1).map(file => file.sha256 + '  ' + file.name + '\n').join('');
  requireCondition(record.sha256 === sha256(sums) && record.sha256 === record.files.at(-1).sha256
    && record.files.at(-1).size === Buffer.byteLength(sums), 'Invalid checksum manifest');
}

export async function readCandidate(folder) {
  const record = await json(join(folder, 'candidate.json'));
  assertCandidate(record);
  for (const expected of record.files) {
    const actual = await evidence(join(folder, expected.name));
    requireCondition(actual.size === expected.size && actual.sha256 === expected.sha256, 'Changed artifact ' + actual.name);
  }
  return record;
}

function github(repo) {
  const gh = (...args) => execFileSync('gh', args, { encoding: 'utf8', maxBuffer: 32 * 1024 * 1024 });
  const endpoint = path => 'repos/' + repo + '/' + path;
  const get = path => JSON.parse(gh('api', endpoint(path)));
  const write = (method, path, body) => JSON.parse(execFileSync('gh', ['api',endpoint(path),'--method',method,'--input','-'],
    { input: JSON.stringify(body), encoding: 'utf8' }));
  const list = path => JSON.parse(gh('api',endpoint(path),'--paginate','--slurp')).flat();
  return {
    get, list, write,
    content: (commit, path) => gh('api', endpoint('contents/' + path + '?ref=' + commit),
      '--header', 'Accept: application/vnd.github.raw+json'),
    upload: (tag, files) => gh('release','upload',tag,...files,'--repo',repo),
  };
}

const marker = /<!-- mokrew-release (\{[^\n]+\}) -->/u;
const note = record => '<!-- mokrew-release ' + JSON.stringify(record) + ' -->';
const timestamp = value => typeof value === 'string' && Number.isFinite(Date.parse(value));
const matchingAsset = (item,file) => item?.name === file.name && item.state === 'uploaded'
  && item.size === file.size && item.digest === 'sha256:' + file.sha256 && Number.isSafeInteger(item.id);

export function verifyRelease(release, tag = release.tag_name) {
  const record = JSON.parse(marker.exec(release.body)?.[1] ?? 'null');
  requireCondition(record && !release.draft && tag === 'v' + record.version && release.tag_name === tag
    && release.name === 'Mokrew ' + record.version && timestamp(record.publishedAt) && !record.withdrawnAt
    && (release.prerelease ? record.stableAt === null : timestamp(record.stableAt) && !!record.confirmedBy),
  'Unexpected release state for ' + tag);
  assertCandidate(record);
  requireCondition(release.id === record.releaseId && release.assets?.length === record.files.length
    && record.files.every(file => matchingAsset(release.assets.find(a => a.id === file.id), file)), 'Release assets changed');
  return record;
}

function notes(api, version, commit) {
  const series = seriesOf(version);
  const read = lang => releaseArticle(api.content(commit, 'docs/' + series + '/' + lang + '/release.md'), version, lang);
  const en = read('en');
  const zh = read('zh-CN');
  requireCondition(en.history === zh.history, 'Bilingual history mismatch');
  const link = (lang, notes, guide) => `[${notes}](${root}/releases/${series}?lang=${lang}#v${version}) · [${guide}](${root}/guide/${series}?lang=${lang})`;
  const changes = entry => entry.changes.split(/\n### /u)[0].split('\n').slice(1).join('\n').trim();
  return [changes(en), link('en','Release notes and downloads','Guide'),
    '<details>\n<summary>简体中文</summary>',changes(zh),link('zh-CN','发布说明和下载','使用指南'),'</details>'].join('\n\n');
}

function tagObject(api, tag, commit, create) {
  const ref = api.list('git/matching-refs/tags/' + tag + '?per_page=100').find(item => item.ref === 'refs/tags/' + tag);
  if (!ref && create) {
    const object = api.write('POST','git/tags',{ tag, message: 'Mokrew ' + tag.slice(1), object: commit, type: 'commit' });
    api.write('POST','git/refs',{ ref: 'refs/tags/' + tag, sha: object.sha });
    return tagObject(api, tag, commit, false);
  }
  requireCondition(ref?.object.type === 'tag' && api.get('commits/refs/tags/' + tag).sha === commit,
    'An annotated release tag must point to the verified commit');
  return ref.object.sha;
}

export function approval(env) {
  const { RELEASE_ACTION: action, RELEASE_TARGET: version, RELEASE_BUILD: build, RELEASE_RUN: run, RELEASE_DIGEST: hash,
    RELEASE_CONFIRMATION: confirmation, RELEASE_REASON: reason, GITHUB_ACTOR: actor } = env;
  const manager = env.MOKREW_RELEASE_MANAGER || env.GITHUB_REPOSITORY_OWNER;
  const command = { publish:'Publish', stable:'Stabilize', withdraw:'Withdraw' }[action];
  requireCondition(command && fixedTag.test('v' + version) && decimal.test(build) && buildNumber(Number(build))
    && decimal.test(run) && digest.test(hash) && confirmation === `${command} Mokrew ${version}`,
    'Confirm the exact action, version, run, build and manifest SHA-256');
  requireCondition(actor && manager && manager.toLowerCase() === actor.toLowerCase()
    && (!env.GITHUB_TRIGGERING_ACTOR || actor === env.GITHUB_TRIGGERING_ACTOR), 'Only the release manager can approve a release');
  if (action === 'withdraw') requireCondition(reason?.trim() && reason.length <= 300 && !/[<>\r\n]/u.test(reason), 'Give a withdrawal reason');
  return { action, version, run, build: Number(build), hash, actor, reason };
}

function approved(input, record) {
  requireCondition(record?.version === input.version && record.build === input.build && record.run === input.run
    && record.sha256 === input.hash, 'Stale approval or different candidate');
}

function verifySource(api, record) {
  const run = api.get('actions/runs/' + record.run);
  requireCondition(run.path === '.github/workflows/build.yml' && run.event === 'workflow_dispatch'
    && run.repository.id === run.head_repository.id && run.head_sha === record.commit && run.run_number === record.build
    && run.conclusion === 'success' && (run.head_branch === 'main'
      || run.head_branch === 'chenjiandong/release/' + seriesOf(record.version)), 'Unverified native build');
  requireCondition(sha256(api.content(record.commit,'package-lock.json')) === record.lock, 'Input lock changed');
}

function readPublished(api, row) {
  const release = api.get('releases/' + row.id);
  const record = verifyRelease(release, row.tag_name);
  requireCondition(tagObject(api, row.tag_name, record.commit, false) === record.tagObject, 'Tag object changed');
  return { release, record };
}

function createRelease(api, prior, record, input, folder, now) {
  assertCandidate(record);
  approved(input, record);
  verifySource(api, record);
  const { version, commit } = record;
  const tag = 'v' + version;
  const name = 'Mokrew ' + version;
  const article = notes(api, version, commit);
  const tagId = tagObject(api, tag, commit, !prior);
  // Keep partially uploaded files in a draft. Never overwrite or delete an asset.
  const initial = { ...record, publishedAt: now, publishedBy: input.actor, stableAt: null, tagObject: tagId };
  let draft = prior ? api.get('releases/' + prior.id) : api.write('POST','releases',{
    name, tag_name: tag, target_commitish: commit, draft: true, prerelease: true, make_latest: 'false',
    body: article + '\n\n' + note(initial),
  });
  const saved = JSON.parse(marker.exec(draft.body)?.[1] ?? 'null');
  requireCondition(draft.draft && draft.prerelease && draft.name === name && saved && !saved.withdrawnAt
    && sameInput(saved,record) && saved.sha256 === record.sha256 && saved.tagObject === tagId, 'A different draft exists');
  const missing = record.files.filter(file => !draft.assets.some(a => a.name === file.name));
  requireCondition(draft.assets.every(asset => record.files.some(file => matchingAsset(asset,file))), 'Unexpected draft attachment');
  if (missing.length) api.upload(tag, missing.map(file => join(folder, file.name)));
  draft = api.get('releases/' + draft.id);
  requireCondition(draft.draft && draft.prerelease && draft.assets.length === record.files.length
    && tagObject(api, tag, commit, false) === tagId, 'Draft changed during upload');
  const files = record.files.map(file => {
    const asset = draft.assets.find(a => matchingAsset(a,file));
    requireCondition(asset, 'Unverified GitHub file ' + file.name);
    return { ...file, id: asset.id };
  });
  const metadata = { ...initial, releaseId: draft.id, files };
  const release = api.write('PATCH','releases/' + draft.id,{
    body: article + '\n\n' + note(metadata), draft: false, prerelease: true, make_latest: 'false',
  });
  return readPublished(api,release).record;
}

export async function publishRelease(env, api, folder = 'candidate', now = new Date().toISOString()) {
  const input = approval(env);
  const { version, action, actor } = input;
  const tag = 'v' + version;
  const entries = api.list('releases?per_page=100');
  const rows = entries.filter(item => item.tag_name === tag);
  requireCondition(rows.length <= 1, 'Multiple releases found for ' + tag);
  const prior = rows[0];
  if (action === 'publish' && (!prior || prior.draft)) {
    return createRelease(api, prior, await readCandidate(folder), input, folder, now);
  }
  requireCondition(prior && !prior.draft, 'Select a published version');
  const { release, record } = readPublished(api, prior);
  approved(input,record);
  if (action === 'publish' || action === 'stable' && !release.prerelease) return record;
  const previous = sha256(JSON.stringify(record));
  const stable = entries.filter(item => !item.draft && !item.prerelease && item.id !== prior.id && fixedTag.test(item.tag_name))
    .map(item => readPublished(api,item)).sort((a,b) => b.record.version.localeCompare(a.record.version, 'en', {numeric: true}))[0];
  const latest = !stable || version.localeCompare(stable.record.version, 'en', { numeric: true }) > 0;
  const current = readPublished(api, prior);
  requireCondition(previous === sha256(JSON.stringify(current.record)) && current.release.body === release.body,
    'Release changed during approval');
  const endpoint = 'releases/' + release.id;
  if (action === 'withdraw') {
    const data = { ...record, previous, withdrawnAt: now, withdrawnBy: actor, reason: input.reason.trim() };
    api.write('PATCH',endpoint,{ draft:true, body:release.body.replace(marker, () => note(data)) });
    requireCondition(api.get(endpoint).draft, 'Withdrawal failed');
    if (!release.prerelease && latest && stable) api.write('PATCH','releases/' + stable.release.id,{ make_latest:'true' });
    return data;
  }
  const data = { ...record, previous, stableAt: now, confirmedBy: actor };
  api.write('PATCH',endpoint,{ prerelease:false, make_latest: String(latest), body:release.body.replace(marker, () => note(data)) });
  const after = readPublished(api, prior);
  requireCondition(!after.release.prerelease && after.record.previous === previous
    && api.get('releases/latest').id === (latest ? release.id : stable.release.id), 'Stable recommendation was not confirmed');
  return after.record;
}

if (fileURLToPath(import.meta.url) === process.argv[1]) {
  const env = process.env;
  const action = process.argv[2];
  if (action === 'publish') {
    const result = await publishRelease(env, github(env.GITHUB_REPOSITORY));
    console.log('Verified Mokrew', result.version, '·', result.sha256);
  } else {
    const plan = planBuild(env, await json('docs/versions.json'), await json('package.json'));
    if (action === 'prepare') {
      for (const [key,value] of Object.entries(plan)) {
        await appendFile(env.GITHUB_OUTPUT, key + '=' + (Array.isArray(value) ? JSON.stringify(value) : value) + '\n');
      }
    } else if (action === 'report') {
      await platformReport(plan,env);
    } else if (action === 'assemble') {
      const built = await assembleCandidate('assets',plan);
      const summary = [`## Mokrew ${built.version}.${built.build}`, `Source ` + built.commit, 'Run ' + built.run,
        'SHA256SUMS · ' + built.sha256, ...built.platforms.map(p => '- ' + p.target + ' · ' + p.signing)].join('\n\n');
      console.log(summary);
      await appendFile(env.GITHUB_STEP_SUMMARY, summary + '\n');
    } else throw Error('Expected prepare, report, assemble or publish');
  }
}
