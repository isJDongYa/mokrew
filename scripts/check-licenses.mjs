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
import { readdirSync, lstatSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { parseArgs } from 'node:util';
import { attachments, languages, local, packages, policy, project, read, root, termsId, text, validatePolicy } from './license-policy.mjs';
import { validateRegistry } from './third-party.mjs';
import { verifyTreeLicenses } from './stage-licenses.mjs';
import { synchronize } from './sync-licenses.mjs';

const {values} = parseArgs({options:{ report:{type:'boolean'}, tree:{type:'string'}, release:{type:'boolean'} }});
validatePolicy(values.release);
synchronize();
const numbers = s => [...s.matchAll(/^((?:C[12]|[ABDE]\d*|\d+)\.\d+| {6}\([a-f]\)) +/gmu)].map(m=>m[1]);
for (const file of attachments.filter(f=>!f.endsWith('.zh-CN.txt'))) {
  const files = [file, file.replace('.txt','.zh-CN.txt')];
  const [a,b] = files.map(f=>numbers(text(join(root,f))));
  if (a.join()!==b.join() || file.includes('MCCALA') && a.length!==38 || file.includes('Examples') && a.length!==36)
    throw new Error('双语附件编号不匹配 '+file);
}
const legal = new Set([...validateRegistry(),...attachments, 'LICENSES/README.md','LICENSES/policy.json',
  'LICENSES/third-party/README.md','LICENSES/third-party/THIRD-PARTY-NOTICES.txt']);
for (const item of readdirSync(join(root,'LICENSES'),{recursive:true,withFileTypes:true})) {
  if (!item.isDirectory() && !legal.has(local(join(item.parentPath,item.name)))) throw new Error('许可目录存在未登记材料 '+item.name);
}
for (const path of [...legal,...languages,'CONTRIBUTING.md']) {
  const full = join(root,path);
  if (!lstatSync(full).isFile() || /-----BEGIN (?:\w+ )?PRIVATE KEY-----/u.test(text(full))) throw new Error('许可目录存在无效或敏感材料 '+path);
}
if (values.tree) {
  const tree = resolve(values.tree);
  verifyTreeLicenses(tree,read(join(tree,'tree-lock.json')));
}
const workspaces = packages().slice(1);
const result = { version:project.version, license:policy.name+' '+policy.version, status:policy.status, termsId:termsId(),
  repository:policy.repository, issuers:Object.keys(policy.issuers), packages:workspaces.map(({directory,manifest})=>({
    name:manifest.name, license:manifest.license, path:local(directory),
  })) };
if (values.report) console.log(JSON.stringify(result,null,2));
else console.log('许可检查通过 · '+workspaces.length+' 个工作区包 · '+result.license+' · '+result.termsId);
