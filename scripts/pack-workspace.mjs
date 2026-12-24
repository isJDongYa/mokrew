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
import { cpSync, lstatSync, mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { isAbsolute, join, resolve, sep } from 'node:path';
import { tmpdir } from 'node:os';
import { packages, read, root } from './license-policy.mjs';
import { synchronize } from './sync-licenses.mjs';
import { stageLicenses } from './stage-licenses.mjs';

const [, , name, dest = join(root,'dist/packages')] = process.argv;
const owner = packages().slice(1).find(item => item.manifest.name === name || name && item.directory === resolve(name));
if (!owner) throw new Error('用法  npm run license:pack -- @mokrew/seed [输出目录]');
synchronize();
const stage = mkdtempSync(join(tmpdir(),'mokrew-licensed-package-'));
const pack = (cwd,args) => JSON.parse(execFileSync(process.execPath,[process.env.npm_execpath,'pack','--ignore-scripts',
  '--workspaces=false','--json',...args],{cwd,encoding:'utf8',maxBuffer:16*1024*1024}))[0];
try {
  for (const {path} of pack(owner.directory,['--dry-run']).files) {
    const input = resolve(owner.directory,path);
    if (isAbsolute(path) || !input.startsWith(owner.directory+sep) || !lstatSync(input).isFile() ||
      /\.(?:pem|key|mokrew-grant|mokrew-order)$/iu.test(path)) throw new Error('不允许的发布材料 '+path);
    cpSync(input,join(stage,path));
  }
  const meta = read(join(stage,'package.json'));
  if (meta.files) meta.files.push('LICENSES');
  writeFileSync(join(stage,'package.json'),JSON.stringify(meta,null,2)+'\n');
  stageLicenses(stage,new Map([[meta.name,stage]]),{owner});
  mkdirSync(resolve(dest),{recursive:true});
  const archive = pack(stage,['--pack-destination',resolve(dest)]);
  const files = new Set(archive.files.map(f=>f.path));
  for (const file of ['LICENSE','LICENSE.zh-CN','NOTICE','LICENSES/release.json','LICENSES/commercial/Commercial-Grants.txt']) {
    if (!files.has(file)) throw new Error('npm 归档遗漏 '+file);
  }
  const file=join(resolve(dest),archive.filename);
  execFileSync(process.execPath,[join(root,'scripts/license-audit.mjs'),'verify',file],{cwd:root});
  console.log(file);
} finally { rmSync(stage,{force:true,recursive:true}) }
