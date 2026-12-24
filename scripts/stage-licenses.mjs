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
import { cpSync, existsSync, mkdirSync, readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname, join, relative, sep } from 'node:path';
import { attachments, digest, legalFiles, notice, packageNotices, policy, project, read, cleanRevision, root, sourceUrl, termsId, text } from './license-policy.mjs';
import { collectDistribution, distributionFiles, noticeFile, noticesFile as thirdParty, readBundle,
  validateRegistry, verifyDistribution, writeDistribution } from './third-party.mjs';
import { checkHeader, verifyPackageHeaders } from './license-headers.mjs';
import { runtimeDependencies } from './package-runtime.mjs';

const copy = (dir, dest, file) => cpSync(join(dir,file), join(dest,file));
export function stagePackage(source, target, name) {
  for (const file of packageNotices(name)) copy(source,target,file);
  if (policy.official.includes(name) && existsSync(join(source,'THIRD-PARTY-NOTICES.md'))) copy(source,target,'THIRD-PARTY-NOTICES.md');
}

// Capture the dependencies that esbuild actually inlined into a standalone component.
export function bundleVendors(metafile, vendors) {
  for (const file of Object.keys(metafile.inputs)) {
    const path = file.replaceAll('\\','/');
    if (path.startsWith('packages/') && path.endsWith('.js')) {
      const sidecar=join(root,path.slice(0,-3)+'.LICENSE.txt');
      const entry=/^(packages\/[^/]+)\/dist\/ui\/([^/]+)\.js$/u.exec(path);
      if (entry && read(join(root,entry[1],'package.json')).mokrew?.browserBundles?.includes(entry[2]) && !existsSync(sidecar))
        throw new Error('缺少浏览器打包依赖声明，请重新构建 '+path);
      if (existsSync(sidecar)) readBundle(sidecar,vendors);
    }
    const match = /^(.*\bnode_modules\/(?:@[^/]+\/)?[^/]+)\//u.exec(path);
    if (match && !match[1].includes('node_modules/@mokrew/')) vendors.add(join(root, match[1]));
  }
}

function notices(packages, vendors, target, bundles) {
  const platform=target?.platform;
  const output = new Map();
  const add = (folder, prefix) => {
    if (!existsSync(folder)) return;
    for (const entry of readdirSync(folder,{recursive:true,withFileTypes:true})) {
      if (!entry.isFile() || !noticeFile(entry.name)) continue;
      const path = join(entry.parentPath,entry.name);
      if (entry.name.endsWith('.LICENSE.txt')) readBundle(path,vendors);
      output.set(prefix + '/' + relative(folder,path).split(sep).join('/'),text(path).trim());
    }
  };
  for (const [name,folder] of packages) {
    for (const part of ['assets','dist']) add(join(folder,part),name + '/' + part);
    if (policy.exceptions[name]) for (const file of packageNotices(name)) output.set(name+'/'+file,text(join(folder,file)));
  }
  if (platform) {
    if (packages.has('@mokrew/growth.desktop')) vendors.add(join(root,'node_modules/electron'));
    const qpdf = join(root,'scripts/qpdf-licenses');
    for (const part of ['QPDF-LICENSE.txt', ...(platform === 'linux' ?
      ['linux/libjpeg-turbo-README.ijg','linux/libjpeg-turbo-LICENSE.md'] : ['libjpeg-turbo-README.ijg','libjpeg-turbo-LICENSE.md']),
      ...(platform === 'darwin' ? ['OpenSSL-LICENSE.txt','THIRD-PARTY-NOTICES.txt'] : [])]) {
      output.set('qpdf/'+part,text(join(qpdf,part)));
    }
  }
  const details=collectDistribution(output,vendors,packages,target,bundles);
  return {output,details};
}

// Call before computing either tree-lock or the .growth digest. No signed forms,
// customer data or directory-wide copies of LICENSES are permitted here.
export function stageLicenses(directory, packages, { target, selection, vendors = new Set(), owner, bundles = [] } = {}) {
  validateRegistry();
  const ref = cleanRevision();
  const pkg = owner?.manifest ?? project;
  if (!owner) for (const file of languagesForRoot()) copy(root,directory,file);
  if (!policy.exceptions[pkg.name]) writeFileSync(join(directory,'NOTICE'), notice(pkg,owner?.directory ?? root,ref));
  for (const file of attachments) copy(root,directory,file);
  mkdirSync(dirname(join(directory,thirdParty)),{recursive:true});
  if (target) {
    const manifests = [...packages.values()].map(dir=>read(join(dir,'package.json')));
    for (const { from } of runtimeDependencies(read(join(root,'package-lock.json')).packages,manifests,target)) {
      const path = join(root,from);
      if (existsSync(path)) vendors.add(path);
    }
  }
  const {output,details} = notices(packages,vendors,target,bundles);
  const components = [...packages].map(([name,path]) => {
    const meta = read(join(path,'package.json'));
    return { name,version:meta.version,license:meta.license,path:relative(directory,path).split(sep).join('/') || '.' };
  });
  const record = { product:pkg.name, version:pkg.version, license:policy.name, licenseVersion:policy.version,
    termsId:termsId(), status:policy.status, effectiveDate:policy.effectiveDate, firstRelease:policy.firstRelease,
    repository:policy.repository, source:sourceUrl(ref), sourceType:ref ? 'archive' : 'working-copy', commit:ref ?? null, contact:policy.contact, issuers:policy.issuers,
    target, selection, components, bundles, notices:[...output.keys()].sort() };
  writeDistribution(directory,record,details,output);
  writeFileSync(join(directory,'LICENSES/release.json'), JSON.stringify(record,null,2)+'\n');
  verifyLicenses(directory,packages);
}
function languagesForRoot() { return legalFiles.filter(f=>f!=='NOTICE') }

export function verifyLicenses(directory,packages) {
  const record = read(join(directory,'LICENSES/release.json'));
  if (record.status !== policy.status || record.licenseVersion !== policy.version || record.contact !== policy.contact
    || record.version !== read(join(directory,'package.json')).version || record.termsId !== termsId() || record.repository !== policy.repository || record.source !== sourceUrl(record.commit)
    || JSON.stringify(record.issuers) !== JSON.stringify(policy.issuers)) throw new Error('发行许可来源不符');
  const inventory=verifyDistribution(path=>text(join(directory,path)),record);
  for (const {owner,path,sha256} of inventory.resources) {
    if (!packages.has(owner) || digest(readFileSync(join(packages.get(owner),path)))!==sha256)
      throw new Error('组件资源校验失败 '+owner+'/'+path);
  }
  const check = (dir,file) => {
    if (digest(text(join(dir,file))) !== digest(text(join(root,file)))) throw new Error('发行许可不一致 '+join(dir,file));
  };
  for (const file of [...attachments,...languagesForRoot()]) check(directory,file);
  if (!text(join(directory,'NOTICE')).includes(policy.repository) || !text(join(directory,thirdParty)).trim()) throw new Error('缺少发行声明');
  for (const [name,folder] of packages) {
    const manifest = read(join(folder,'package.json'));
    if (manifest.license !== (policy.exceptions[name] ?? 'SEE LICENSE IN LICENSE')) throw new Error('发行包许可声明缺失 '+name);
    if (!policy.exceptions[name]) {
      verifyPackageHeaders(name,folder);
      for (const file of languagesForRoot()) check(folder,file);
      if (!text(join(folder,'NOTICE')).includes(policy.repository)) throw new Error('缺少组件声明 '+name);
    }
    for (const file of packageNotices(name)) if (!text(join(folder,file)).trim()) throw new Error('缺少 '+file);
  }
}
export function verifyTreeLicenses(directory,lock) {
  for (const name of ['cli','desktop']) if (lock.launchers[name]) checkHeader(name+'.js',text(join(directory,name+'.js')));
  if (existsSync(join(directory,'cli-registration.mjs'))) checkHeader('cli-registration.mjs',text(join(directory,'cli-registration.mjs')));
  verifyLicenses(directory,new Map(Object.keys(lock.packages).map(n=>[n,join(directory,'node_modules',n)])));
  const record = read(join(directory,'LICENSES/release.json'));
  if (text(join(directory,'NOTICE')) !== notice(project,root,record.commit)) throw new Error('发行声明与当前许可不一致，请重新构建');
  if (record.components.map(c=>c.name).sort().join() !== Object.keys(lock.packages).sort().join())
    throw new Error('发行清单与已选包不符');
  for (const [name, entry] of Object.entries(lock.packages)) {
    for (const member of packageNotices(name)) {
      const path = 'node_modules/'+name+'/'+member;
      if (!entry.files.includes(member) || digest(text(join(directory,path))) !== lock.materials[path])
        throw new Error('包内许可未锁定 '+path);
    }
  }
  for (const file of [...legalFiles,...attachments,...distributionFiles,'LICENSES/release.json']) {
    if (lock.materials[file] !== digest(text(join(directory,file)))) throw new Error('许可未锁定 '+file);
  }
}
