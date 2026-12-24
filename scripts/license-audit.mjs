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
import { existsSync, lstatSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { basename, dirname, join, resolve } from 'node:path';
import { parseArgs } from 'node:util';
import { zipSync } from 'fflate';
import { attachments, digest, legalFiles, policy, read, root, termsId, text } from './license-policy.mjs';
import { distributionFiles, inventoryFile, sbomFile, sourceLine, validateRegistry, verifyDistribution } from './third-party.mjs';
import { cliNames } from './cli-registration.mjs';
import { checkHeader, isOwnedCode, nativeNotice } from './license-headers.mjs';
import { verifyTreeLicenses } from './stage-licenses.mjs';
import { electronDistribution, electronNotices, verifyPlatformContents } from './package-runtime.mjs';

const { values,positionals:[action, ...inputs] }=parseArgs({allowPositionals:true,
  options:{tree:{type:'string'},output:{type:'string'},installed:{type:'boolean'}}});
const manifest='LICENSES/release.json';
const material=[...legalFiles,...attachments,manifest,...distributionFiles];
const out=resolve(values.output??'dist/compliance');
const targets=inputs.length ? inputs : [values.tree??'dist/tree'];
validateRegistry();

function checkArchiveHeaders(owner, files, get) {
  for (const path of files) {
    const dependency = /^node_modules\/(@mokrew\/[^/]+)\/(.+)$/u.exec(path);
    const name = dependency?.[1] ?? owner;
    const member = dependency?.[2] ?? path;
    if (isOwnedCode(name, member)) checkHeader(path, get(path));
  }
}

async function checkDesktop(program, platform) {
  const mac = platform === 'darwin';
  const base = join(program, '../..');
  const bin = join(base, mac ? 'Resources/bin' : 'bin');
  for (const command of cliNames) {
    const file = join(bin, command + (platform === 'win32' ? '.cmd' : ''));
    checkHeader(file, text(file));
  }
  if (mac && process.platform === 'darwin') {
    const value = execFileSync('/usr/bin/plutil', ['-extract', 'NSHumanReadableCopyright', 'raw',
      '-o', '-', join(base, 'Info.plist')], { encoding: 'utf8' });
    if (!value.includes(nativeNotice)) throw new Error('macOS 应用缺少版权信息');
  }
  if (platform === 'win32') {
    const { NtExecutable, NtExecutableResource, Resource } = await import('resedit');
    const exe = NtExecutable.from(readFileSync(join(base, 'mokrew.exe')), { ignoreCert: true });
    const entries = NtExecutableResource.from(exe).entries;
    const versions = Resource.VersionInfo.fromEntries(entries);
    if (!versions.some(info => info.getAllLanguagesForStringValues().some(language =>
      info.getStringValues(language).LegalCopyright?.includes(nativeNotice)))) throw new Error('Windows 应用缺少版权信息');
  }
}

async function open(path) {
  if (lstatSync(path).isDirectory()) {
    const program=['Contents/Resources/app','resources/app','.'].map(p=>join(path,p)).find(p=>existsSync(join(p,'tree-lock.json')));
    if (!program) throw new Error('找不到安装清单 '+path);
    const lock=read(join(program,'tree-lock.json'));
    verifyTreeLicenses(program,lock);
    if (values.installed || program!==path || existsSync(join(program,'node_modules/node-pty'))) {
      verifyPlatformContents(program,lock.target);
      if (!existsSync(join(program,'cli-registration.mjs'))) throw new Error('安装包缺少 CLI 注册脚本');
      if (lock.launchers.desktop) {
        await checkDesktop(program,lock.target.platform);
        const { directory } = await electronDistribution();
        for (const file of electronNotices) {
          const staged=readFileSync(join(program,'..',file));
          if (digest(staged)!==digest(readFileSync(join(directory,file))))
            throw new Error('安装包 Electron 许可不一致 '+file);
        }
      }
      if (lock.target.platform==='win32') {
        for (const [file,original] of [['LICENSE-winpty.txt','node_modules/node-pty/deps/winpty/LICENSE'],
          ['LICENSE-ConPTY.txt','LICENSES/third-party/native/conpty.txt']]) {
          if (digest(readFileSync(join(program,'node_modules/node-pty',file)))!==digest(readFileSync(join(root,original))))
            throw new Error('Windows 终端声明不一致 '+file);
        }
      }
    }
    return (name,binary=false)=>readFileSync(join(program,name),binary ? null:'utf8');
  }
  if (path.endsWith('.growth')) {
    const {packageEvidence}=await import('@mokrew/growth/manifest');
    const archive=read(path);
    if (archive.schema!=='mokrew.growth/1' || !Array.isArray(archive.files)) throw new Error('无效的 Growth 归档');
    const content=new Map(), hashes=[];
    for (const [name,value] of archive.files) {
      if (content.has(name) || /(^\/|\\|(?:^|\/)\.\.?(?:\/|$))/u.test(name)) throw new Error('归档路径无效 '+name);
      const bytes=Buffer.from(value,'base64');
      content.set(name,bytes);
      hashes.push([name,digest(bytes)]);
    }
    if (packageEvidence(hashes)!==archive.digest) throw new Error('Growth 归档摘要不符 '+path);
    const get=(name,binary=false)=>{
      if (!content.has(name)) throw new Error('Growth 缺少 '+name);
      return binary ? content.get(name) : content.get(name).toString('utf8');
    };
    checkArchiveHeaders(JSON.parse(get('package.json')).name,content.keys(),get);
    return get;
  }
  if (path.endsWith('.tgz')) {
    // Only read known entries to stdout. Never extract an archive into the workspace.
    // GNU tar interprets drive-letter paths as remote archives.
    const cwd=dirname(path);
    const archive='./'+basename(path);
    const names=new Set(execFileSync('tar',['-tzf',archive],{cwd,encoding:'utf8',maxBuffer:16e6}).trim().split(/\r?\n/u));
    const cache=new Map();
    const get=(name,binary=false)=>{
      const key='package/'+name;
      if (!names.has(key) || !/^[\w@./-]+$/u.test(name) || name.includes('..')) throw new Error('npm 归档缺少 '+name);
      if (!cache.has(key)) cache.set(key,execFileSync('tar',['-xOzf',archive,key],{cwd,maxBuffer:64e6}));
      return binary ? cache.get(key) : cache.get(key).toString('utf8');
    };
    const files=[...names].filter(key=>key.startsWith('package/')).map(key=>key.slice('package/'.length));
    checkArchiveHeaders(JSON.parse(get('package.json')).name,files,get);
    return get;
  }
  throw new Error('需要 Tree、已安装程序、.growth 或 npm .tgz 文件');
}

for (const input of targets) {
  const get=await open(resolve(input));
  const record=JSON.parse(get(manifest));
  const pkg=JSON.parse(get('package.json'));
  if (record.product!==pkg.name || record.version!==pkg.version || record.termsId!==termsId() || record.repository!==policy.repository)
    throw new Error('发行身份与许可记录不一致 '+input);
  for (const name of [...attachments,'LICENSE','LICENSE.zh-CN']) {
    if (digest(get(name))!==digest(text(join(root,name)))) throw new Error('许可文本不一致 '+name);
  }
  if (!get('NOTICE').includes(policy.repository)) throw new Error('缺少官方来源');
  const inventory=verifyDistribution(get,record);
  for (const item of inventory.resources) {
    const component=record.components.find(c=>c.name===item.owner);
    if (!component || !['.','node_modules/'+item.owner].includes(component.path)) throw new Error('无效的资源归属 '+item.name);
    const member=(component.path==='.'?'':component.path+'/')+item.path;
    if (digest(get(member,true))!==item.sha256) throw new Error('归档资源摘要不符 '+member);
  }
  const names=new Set(inventory.npm.map(n=>n.name));
  if (record.product==='@mokrew/growth.document.pptx' && input.endsWith('.growth'))
    for (const name of ['qrcode','dijkstrajs','opencc-js','mtx-decompressor']) if (!names.has(name))
      throw new Error('PPTX 内联依赖缺失 '+name);
  const id=(record.product.replace(/^@/u,'').replaceAll('/','-'))+'-'+record.version+
    (record.target ? '-'+record.target.platform+'-'+record.target.arch+'-'+record.selection.profile : '');
  const summary={product:record.product,version:record.version,commit:record.commit,platform:record.target,
    packages:record.components.length,resources:inventory.resources.length,npm:inventory.npm.length,notices:record.notices.length,sources:inventory.sources.length,
    components:JSON.parse(get(sbomFile)).components.length,termsId:record.termsId};
  if (action==='verify' || action==='audit') {
    console.log('校验通过',input,JSON.stringify(summary));
    continue;
  }
  mkdirSync(out,{recursive:true});
  const emit=(suffix,bytes)=>writeFileSync(join(out,id+'-'+suffix),bytes);
  if (action==='inventory') emit('components.json',get(inventoryFile));
  else if (action==='sbom') emit('sbom.cdx.json',get(sbomFile));
  else if (action==='report' || action==='release') {
    const report=['Mokrew 发行材料检查 / Distribution checks',id,record.source,'',
      '本次校验覆盖包内声明、许可摘要与来源映射。','Checks cover packaged notices, license digests and source mappings.',
      '不构成对所有地区的权利保证。','No finding of worldwide legal clearance is implied.','',
      JSON.stringify(summary,null,2),'','第三方源码 / Third-party sources',
      ...inventory.sources.map(sourceLine),''].join('\n');
    emit('audit.txt',report);
    if (action==='release') {
      emit('sbom.cdx.json',get(sbomFile));
      const files=Object.fromEntries(material.map(name=>[name,Buffer.from(get(name))]));
      if (record.target && record.components.some(c=>c.name==='@mokrew/growth.desktop')) {
        const { directory } = await electronDistribution();
        for (const name of electronNotices) files['electron/'+name]=readFileSync(join(directory,name));
      }
      emit('third-party-notices.zip',zipSync(files));
    }
    console.log(report.split('\n').slice(0,3).join('\n'));
  } else throw new Error('Unknown license task '+action);
}
