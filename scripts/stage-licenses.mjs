import { cpSync, existsSync, mkdirSync, readdirSync, writeFileSync } from 'node:fs';
import { dirname, join, relative, sep } from 'node:path';
import { attachments, digest, legalFiles, notice, packageNotices, policy, project, read, cleanRevision, root, sourceUrl, termsId, text } from './license-policy.mjs';
import { runtimeDependencies } from './package-runtime.mjs';

const thirdParty = 'LICENSES/third-party/THIRD-PARTY-NOTICES.txt';
const legal = /^(?:licen[cs]e|notice|copying|ofl|.*[-.]licen[cs]e|.*-ofl|.*notices)(?:-[\w-]+)?(?:\.(?:txt|md|rst|html|mit|apache|bsd))?$/iu;
const noticeFile = name => legal.test(name) && !/\.(?:m?js|cjs|svg|css|ts|map|json)$/iu.test(name);
const copy = (dir, dest, file) => cpSync(join(dir,file), join(dest,file));
export function stagePackage(source, target, name) {
  for (const file of packageNotices(name)) copy(source,target,file);
  if (policy.official.includes(name) && existsSync(join(source,'THIRD-PARTY-NOTICES.md'))) copy(source,target,'THIRD-PARTY-NOTICES.md');
}

// Capture the dependencies that esbuild actually inlined into a standalone component.
export function bundleVendors(metafile, vendors) {
  for (const file of Object.keys(metafile.inputs)) {
    const path = file.replaceAll('\\','/');
    const match = /^(.*\bnode_modules\/(?:@[^/]+\/)?[^/]+)\//u.exec(path);
    if (match && !match[1].includes('node_modules/@mokrew/')) vendors.add(join(root, match[1]));
  }
}

function externalNotices(vendors, output) {
  for (const directory of [...vendors].sort()) {
    const manifest = join(directory,'package.json');
    if (!existsSync(manifest)) throw new Error('缺少第三方元数据 ' + directory);
    const pkg = read(manifest);
    const label = pkg.name + '@' + pkg.version;
    const parts = readdirSync(directory,{withFileTypes:true}).filter(entry => entry.isFile() && noticeFile(entry.name))
      .map(entry => entry.name).sort().map(file=>text(join(directory,file)).trim());
    output.set(label, [typeof pkg.license === 'string' ? pkg.license : '', ...parts].filter(Boolean).join('\n\n'));
  }
}
function notices(directory, packages, vendors, platform) {
  const output = new Map();
  const add = (folder, prefix) => {
    if (!existsSync(folder)) return;
    for (const entry of readdirSync(folder,{recursive:true,withFileTypes:true})) {
      if (!entry.isFile() || !noticeFile(entry.name)) continue;
      const path = join(entry.parentPath,entry.name);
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
  externalNotices(vendors,output);
  const blocks = [...output.keys()].sort().map(key => key+'\n\n'+output.get(key));
  writeFileSync(join(directory,thirdParty),[text(join(root,thirdParty)),...blocks].join('\n\n--------------------\n\n')+'\n');
  return [...output.keys()].sort();
}

// Call before computing either tree-lock or the .growth digest. No signed forms,
// customer data or directory-wide copies of LICENSES are permitted here.
export function stageLicenses(directory, packages, { target, selection, vendors = new Set(), owner, bundles = [] } = {}) {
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
  const included = notices(directory,packages,vendors,target?.platform);
  const components = [...packages].map(([name,path]) => {
    const meta = read(join(path,'package.json'));
    return { name,version:meta.version,license:meta.license,path:relative(directory,path).split(sep).join('/') || '.' };
  });
  const record = { product:pkg.name, version:pkg.version, license:policy.name, licenseVersion:policy.version,
    termsId:termsId(), status:policy.status, effectiveDate:policy.effectiveDate, firstRelease:policy.firstRelease,
    repository:policy.repository, source:sourceUrl(ref), sourceType:ref ? 'archive' : 'working-copy', commit:ref ?? null, contact:policy.contact, issuers:policy.issuers,
    target, selection, components, bundles, notices:included };
  writeFileSync(join(directory,'LICENSES/release.json'), JSON.stringify(record,null,2)+'\n');
  verifyLicenses(directory,packages);
}
function languagesForRoot() { return legalFiles.filter(f=>f!=='NOTICE') }

export function verifyLicenses(directory,packages) {
  const record = read(join(directory,'LICENSES/release.json'));
  if (record.status !== policy.status || record.licenseVersion !== policy.version || record.contact !== policy.contact
    || record.version !== read(join(directory,'package.json')).version || record.termsId !== termsId() || record.repository !== policy.repository || record.source !== sourceUrl(record.commit)
    || JSON.stringify(record.issuers) !== JSON.stringify(policy.issuers)) throw new Error('发行许可来源不符');
  const check = (dir,file) => {
    if (digest(text(join(dir,file))) !== digest(text(join(root,file)))) throw new Error('发行许可不一致 '+join(dir,file));
  };
  for (const file of [...attachments,...languagesForRoot()]) check(directory,file);
  if (!text(join(directory,'NOTICE')).includes(policy.repository) || !text(join(directory,thirdParty)).trim()) throw new Error('缺少发行声明');
  for (const [name,folder] of packages) {
    const manifest = read(join(folder,'package.json'));
    if (manifest.license !== (policy.exceptions[name] ?? 'SEE LICENSE IN LICENSE')) throw new Error('发行包许可声明缺失 '+name);
    if (!policy.exceptions[name]) {
      for (const file of languagesForRoot()) check(folder,file);
      if (!text(join(folder,'NOTICE')).includes(policy.repository)) throw new Error('缺少组件声明 '+name);
    }
    for (const file of packageNotices(name)) if (!text(join(folder,file)).trim()) throw new Error('缺少 '+file);
  }
}
export function verifyTreeLicenses(directory,lock) {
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
  for (const file of [...legalFiles,...attachments,thirdParty,'LICENSES/release.json']) {
    if (lock.materials[file] !== digest(text(join(directory,file)))) throw new Error('许可未锁定 '+file);
  }
}
