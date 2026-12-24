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
import { createHash, createPublicKey } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { join, relative, sep } from 'node:path';
import { fileURLToPath } from 'node:url';
import { workspacePackages } from './workspace-packages.mjs';

export const root = fileURLToPath(new URL('../', import.meta.url));
export const text = file => readFileSync(file, 'utf8');
export const read = file => JSON.parse(text(file));
export const policy = read(join(root, 'LICENSES/policy.json'));
export const project = read(join(root, 'package.json'));
export const license = 'SEE LICENSE IN LICENSE';
export const languages = ['LICENSE', 'LICENSE.zh-CN'];
export const legalFiles = [...languages, 'NOTICE'];
export const attachments = [
  'commercial/Commercial-Grants', 'contributor/MCCALA', 'notices/Notices',
  'guidance/Examples', 'guidance/Guide', 'guidance/Release-Checklist',
].flatMap(name => ['LICENSES/' + name + '.txt', 'LICENSES/' + name + '.zh-CN.txt']);
export const digest = data => createHash('sha256').update(data).digest('hex');
export const local = directory => relative(root, directory).split(sep).join('/');
export const termsId = () => digest(JSON.stringify([...languages, ...attachments.filter(f => !f.includes('/guidance/'))]
  .map(file => [file, digest(text(join(root, file)).replaceAll('\r\n', '\n'))])));
export function revision() {
  try { return execFileSync('git', ['rev-parse', 'HEAD'], { cwd: root, encoding: 'utf8', stdio: ['ignore','pipe','ignore'] }).trim() }
  catch { return undefined }
}

export function cleanRevision() {
  const ref = revision();
  if (!ref) return;
  const changes = execFileSync('git',['status','--porcelain','--untracked-files=normal'],{cwd:root,encoding:'utf8'});
  if (!changes.trim()) return ref;
}

export function packages() {
  const workspaces = workspacePackages(join(root, 'packages'));
  const names = [...policy.official, ...Object.keys(policy.exceptions)];
  if (names.length !== workspaces.size || new Set(names).size !== names.length || names.some(n => !workspaces.has(n))) {
    throw new Error('请先在 LICENSES/policy.json 核对工作区权属 ' +
      [...workspaces.keys()].filter(n => !names.includes(n)).join(', '));
  }
  return [{directory:root, manifest:project}, ...workspaces.values()];
}
export function metadata(manifest) {
  const { license, author, repository } = manifest;
  return { license, author, repository };
}
export function packageNotices(name) {
  return Object.hasOwn(policy.exceptions, name) ? ['LICENSE','NOTICE','THIRD-PARTY-NOTICES.md'] : legalFiles;
}
export function declaration(name, directory) {
  const repository = { type:'git', url:'git+' + policy.repository + '.git' };
  if (local(directory)) repository.directory = local(directory);
  return { license, author:policy.owner, repository };
}
export function sourceUrl(ref) {
  return policy.sourceArchive && ref
    ? policy.sourceArchive.replaceAll('{commit}',ref).replaceAll('{version}', project.version)
    : policy.contact + '?subject=' + encodeURIComponent('Mokrew ' + project.version + ' local build source request');
}
export function notice(manifest, directory, ref) {
  const version = manifest.version;
  const active = policy.status === 'effective';
  const path = local(directory) || '.';
  const details = active
    ? ['适用 Mokrew License ' + policy.version + '。自 ' + policy.effectiveDate + ' 起适用于指定发行版。',
       'Covered by the Mokrew License ' + policy.version + ' for designated releases from ' + policy.effectiveDate + '.',
       '首次适用版本 / First covered release   ' + policy.firstRelease,
       '仅适用于明确附有本许可的版本。',
       'Only releases expressly carrying these terms are covered.']
    : ['Mokrew License ' + policy.version + ' · 审阅稿，尚未生效，不授予权利。',
       'Review only. This draft is not in effect and grants no rights.'];
  return [
    'Mokrew', manifest.name + ' ' + version + '   (' + path + ')', '',
    '版权所有 © ' + policy.copyrightYear + ' 陈建东（Chen Jiandong）',
    'Copyright © ' + policy.copyrightYear + ' Chen Jiandong. All rights reserved.', '', ...details, '',
    '唯一官方 GitHub 仓库 / Sole official GitHub repository', policy.repository, '',
    '授权联系 / Licensing contact', policy.contact, '',
    ...(ref ? ['构建所用提交 / Base commit', ref, '源码 / Source', sourceUrl(ref)] :
      ['源码见随附仓库中的上述路径。独立发行时见 LICENSES/release.json。',
       'See the path above in this checkout. For a distribution see LICENSES/release.json.']),
    '', '中英文全文分别见 LICENSE.zh-CN 及 LICENSE。第三方材料保留原许可。',
    'See LICENSE and LICENSE.zh-CN. Separately identified materials retain their own terms.',
    '起步示例无额外授权。仅使用公开接口的独立作品按各自条款处理。',
    'No additional starter-code grants. Independent works using only public interfaces keep their terms.',
    ...(path === '.' ? ['',
      ...Object.entries(policy.exceptions).map(([key,value]) => key + '   ' + value),
      '第三方声明 / Third-party notices   LICENSES/third-party/THIRD-PARTY-NOTICES.txt'] : []), ''
  ].join('\n');
}
export function validatePolicy(release = false) {
  if (!['review','effective'].includes(policy.status) || !/^https:\/\/github\.com\/[\w.-]+\/[\w.-]+$/u.test(policy.repository)
    || !/^(?:https:\/\/|mailto:)\S+$/u.test(policy.contact)) throw new Error('许可状态、仓库地址或联系渠道无效');
  for (const [id, pem] of Object.entries(policy.issuers)) {
    if (!/^[\w.-]{1,64}$/u.test(id) || !/^-----BEGIN PUBLIC KEY-----/u.test(pem)
      || createPublicKey(pem).asymmetricKeyType !== 'ed25519') throw new Error('签发公钥无效 ' + id);
  }
  if (release && policy.status !== 'effective') throw new Error('审阅稿不得作为正式版本发行，请核对 LICENSES/policy.json');
  if (policy.status === 'effective') {
    if (!/^\d+\.\d+\.\d+$/u.test(policy.firstRelease) || !/^\d{4}-\d{2}-\d{2}$/u.test(policy.effectiveDate)
      || new Date(policy.effectiveDate).toISOString().slice(0,10) !== policy.effectiveDate
      || !/^https:\/\/\S*\{commit\}\S*$/u.test(policy.sourceArchive)) throw new Error('缺少首版、日期或绑定提交的源码地址');
    if (release && (!cleanRevision() || !Object.keys(policy.issuers).length)) throw new Error('正式发行需要干净的 Git 工作区及签发公钥，请先将待发布源码纳入版本控制');
  }
  const [en, zh] = languages.map(name => text(join(root,name)));
  const labels = s => [...s.matchAll(/^(\d+\.\d+)  /gmu)].map(m => m[1]);
  if (labels(en).length !== 92 || new Set(labels(en)).size !== 92 || labels(en).join() !== labels(zh).join()) throw new Error('双语许可必须有相同的 92 款');
  for (const file of [...languages,...attachments]) {
    const content = text(join(root,file));
    if (!content.startsWith('Mokrew') || /PRIVATE KEY/u.test(content)) throw new Error('许可附件异常 ' + file);
    if (file.includes('/guidance/')) continue;
    if (/(?:Draft \d+ for review|审阅稿 \d+，尚未生效)/u.test(content) !== (policy.status === 'review')) throw new Error('正文和发布状态不一致 ' + file);
  }
}
