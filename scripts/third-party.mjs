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
import { existsSync, lstatSync, readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { basename, join } from 'node:path';
import { digest, local, policy, read, root, text } from './license-policy.mjs';

export const folder = 'LICENSES/third-party';
export const noticesFile = folder + '/THIRD-PARTY-NOTICES.txt';
export const inventoryFile = folder + '/components.json';
export const sbomFile = folder + '/sbom.cdx.json';
export const distributionFiles = [noticesFile,inventoryFile,sbomFile];
const file = path => join(root,folder,path);
export const registry = read(file('registry.json'));
export const archives = read(file('sources/archives.json'));
const lock = read(join(root,'package-lock.json')).packages;
const mermaid = read(file('software/mermaid.json'));
const canvas = read(file('native/canvas.json'));
const assets = read(file('assets.json'));
const legalName = /^(?:licen[cs]e|notice|copying|ofl|.*[-.]licen[cs]e|.*-ofl|.*notices)(?:-[\w-]+)?(?:\.(?:txt|md|rst|html|mit|apache|bsd))?$/iu;
export const noticeFile = name => legalName.test(name) && !/\.(?:m?js|cjs|svg|css|ts|map|json)$/iu.test(name);
const byId = id => registry.components.find(c=>c.id===id);
const label = item => item.name+'@'+item.version;
const normalized = value => value.replaceAll('\r\n','\n').trim();
const json = value => JSON.stringify(value,null,2)+'\n';
const header = 'Mokrew bundled npm inputs v1 ';
const split = '\n\n--------------------\n\n';
const approved = new Set(['MIT','Apache-2.0','BSD-3-Clause','BSD-2-Clause','ISC','BlueOak-1.0.0','(MIT AND Zlib)',
  'MIT AND Apache-2.0','0BSD','Zlib','Unlicense','CC0-1.0','Python-2.0','MIT-0','(MIT OR Apache-2.0)']);
const assetOrigin = [
  ['codecs/mokrew-pdf.wasm','Mokrew PDF codecs (Hayro, jpeg-decoder, QCMS and Rust)','LicenseRef-Mokrew-1.0 AND MIT',policy.repository+'/tree/main/scripts/pdf-codecs'],
  ['editor-fonts/FiraCode','Fira Code','OFL-1.1','https://github.com/tonsky/FiraCode'],
  ['editor-fonts/Sarasa','Sarasa Gothic','OFL-1.1','https://github.com/be5invis/Sarasa-Gothic'],
  ['standard-fonts/texgyre','TeX Gyre','LicenseRef-GUST','https://mirrors.ctan.org/fonts/tex-gyre.zip'],
  ['adobe-pdf-cid/UniGB','Adobe CMap','BSD-3-Clause','https://github.com/adobe-type-tools/cmap-resources/tree/f5cf3bca7fdfeaceb77aa82847e974f2306c20b4'],
  ['adobe-pdf-cid/Adobe-','Adobe PDF mapping','BSD-3-Clause','https://github.com/adobe-type-tools/mapping-resources-pdf/tree/2dd5e53fb74a01718b9dfd448a0d1cce6fff2aa5'],
  ['ooxml-schemas/W3C-','W3C XML Schema','W3C-20230101','https://www.w3.org/2001/XMLSchema.xsd'],
  ['ooxml-','ECMA-376','LicenseRef-Ecma-Default','https://ecma-international.org/publications-and-standards/standards/ecma-376/'],
];
function resourceInventory(packages) {
  const resources=[];
  for (const [path,sha256] of Object.entries(assets)) {
    const match=/^packages\/([^/]+)\/(assets\/.+)$/u.exec(path);
    if (!match || /\.(?:txt|md)$/iu.test(path)) continue;
    const owner='@mokrew/'+match[1];
    const directory=packages.get(owner);
    if (!directory || !existsSync(join(directory,match[2]))) continue;
    if (digest(readFileSync(join(directory,match[2])))!==sha256) throw new Error('发布资源发生改变 '+path);
    const origin=assetOrigin.find(([part])=>path.includes(part));
    if (!origin) {
      if (!path.endsWith('.svg')) throw new Error('未分配权利来源 '+path);
      continue;
    }
    const [,name,license,source]=origin;
    resources.push({name:name+' / '+basename(path),version:sha256.slice(0,16),license,source,owner,path:match[2],sha256});
  }
  return resources;
}
const matches = (row,labels,platform) => (!row.platform || platform===row.platform) && row.usedBy.some(id=>labels.has(id));

function checkFile(path,sha256) {
  if (!/^[\w./-]+$/u.test(path) || path.includes('..') || !lstatSync(join(root,path)).isFile()
    || digest(readFileSync(join(root,path)))!==sha256) throw new Error('第三方材料缺失或已变更 '+path);
}
export function validateRegistry() {
  const paths = new Set([folder+'/registry.json']);
  const ids = new Set();
  for (const [name,hash] of Object.entries(registry.files)) {
    checkFile(folder+'/'+name,hash);
    paths.add(folder+'/'+name);
  }
  for (const row of registry.components) {
    if (!row.license || !row.version || !row.usedBy.length || !row.source.startsWith('https://') || ids.has(row.id)
      || !!row.sourceRequired!==archives.some(a=>a.component===row.id)) throw new Error('第三方登记无效 '+row.id);
    checkFile(folder+'/'+row.notice,row.sha256);
    paths.add(folder+'/'+row.notice);
    ids.add(row.id);
    for (const subject of row.usedBy) {
      if (subject.startsWith('@mokrew/')) continue;
      if (!Object.entries(lock).some(([path,pkg])=>path.endsWith('node_modules/'+subject.slice(0,subject.lastIndexOf('@')))
          && subject.endsWith('@'+pkg.version))) throw new Error('第三方登记与 npm 版本不符 '+subject);
    }
  }
  for (const entry of archives) {
    // Generated archives vary by timestamp. Identify them by upstream revision.
    const url = new URL(entry.url);
    const pinned = entry.revision
      ? url.pathname.split('/').some(part=>part===entry.revision || part===entry.revision+'.tar.gz')
        && /^(?:[a-f0-9]{40}|v?\d+(?:\.\d+){2,3})$/u.test(entry.revision)
        && entry.sha256===undefined && entry.size===undefined
      : /^[a-f0-9]{64}$/u.test(entry.sha256) && Number.isSafeInteger(entry.size) && entry.size>0;
    if (!ids.has(entry.component) || !/^[\w.+-]+$/u.test(entry.file) || url.protocol!=='https:'
      || url.username || url.password || !pinned) throw new Error('无效的源码记录 '+entry.file);
  }
  if (new Set(archives.map(a=>a.file)).size!==archives.length) throw new Error('重复的源码文件');
  for (const [path,hash] of Object.entries(assets)) checkFile(path,hash);
  for (const directory of new Set(Object.keys(assets).filter(p=>p.includes('/assets/') && !p.endsWith('.svg')).map(p=>p.slice(0,p.lastIndexOf('/'))))) {
    for (const name of readdirSync(join(root,directory))) {
      if (!assets[directory+'/'+name] && lstatSync(join(root,directory,name)).isFile()) throw new Error('未登记的资源 '+directory+'/'+name);
    }
  }
  return paths;
}

// Inspect the sources of the actual prebuilt ESM chunks. npm's top-level
// dependency graph can contain unrelated, newer versions of these modules.
export function verifyMermaid(directory) {
  const chunks=join(directory,'dist/chunks/mermaid.esm.min');
  const maps=[join(directory,'dist/mermaid.esm.min.mjs.map'),...readdirSync(chunks)
    .filter(n=>n.endsWith('.mjs')).map(n=>join(chunks,n+'.map'))];
  const observed=new Set();
  for (const path of maps) for (const input of read(path).sources) {
    if (!input.includes('node_modules/')) continue;
    const pnpm=input.split('node_modules/.pnpm/').at(-1).split('/')[0];
    const tail=input.split('node_modules/').at(-1);
    const name=tail.split('/').slice(0,tail.startsWith('@') ? 2 : 1).join('/');
    const version=pnpm.split(name.replace('/','+')+'@').at(-1).split('_')[0];
    observed.add(name+'@'+version+'/'+basename(path));
  }
  const expected=new Set(mermaid.flatMap(m=>m.maps.map(map=>label(m)+'/'+map)));
  for (const key of new Set([...observed,...expected])) if (!expected.has(key) || !observed.has(key))
    throw new Error('Mermaid 内联依赖变更 '+key);
}
function verifyCanvas(directory) {
  const entries=read(join(directory,'sbom.cdx.json')).components.filter(c=>c.type!=='file');
  const expected=new Map(canvas.map(c=>[c.purl,c]));
  for (const entry of entries) {
    const item=expected.get(entry.purl);
    if (!item || item.sha256 && !entry.hashes?.some(h=>h.alg==='SHA-256' && h.content===item.sha256))
      throw new Error('原生画布构建清单变更 '+entry.name);
    expected.delete(entry.purl);
  }
  if (expected.size) throw new Error('缺少画布组件 '+[...expected.keys()].join(', '));
}
function vendor(directory) {
  const path=local(directory);
  const entry=lock[path];
  if (!entry?.integrity || !entry.resolved?.startsWith('https://')) throw new Error('未锁定的 npm 材料 '+path);
  const meta=read(join(directory,'package.json'));
  if (meta.name==='pdfjs-dist' || meta.name==='jpeg2000') throw new Error('PDF.js 仅供开发验证，不能纳入发行包');
  const id=label(meta);
  if (entry.version!==meta.version || !path.endsWith('node_modules/'+meta.name)) throw new Error('npm 版本或路径不符 '+id);
  const license=meta.name==='dompurify' && meta.license==='(MPL-2.0 OR Apache-2.0)' ? 'Apache-2.0' : meta.license;
  if (!approved.has(license) && !(license==='MPL-2.0' && id==='mtx-decompressor@1.9.0'))
    throw new Error('需复核第三方许可 '+id+' '+license);
  if (meta.name.startsWith('@napi-rs/canvas-')) verifyCanvas(directory);
  const files=readdirSync(directory,{withFileTypes:true}).filter(e=>e.isFile() && noticeFile(e.name)).map(e=>e.name).sort();
  const bodies=files.map(name=>normalized(text(join(directory,name)))).filter(Boolean);
  if (!bodies.length) {
    const extra=registry.components.find(c=>c.usedBy.includes(id) && !c.platform);
    if (extra) bodies.push(normalized(text(file(extra.notice))));
    else if (meta.name.startsWith('@napi-rs/canvas-') && entry.version===byId('canvas').version)
      bodies.push(normalized(text(join(root,'node_modules/@napi-rs/canvas/LICENSE'))));
    else throw new Error('只有许可标识，缺少原文 '+id);
  }
  return { id,info:{name:meta.name,version:meta.version,category:'npm',license,source:entry.resolved,
    integrity:entry.integrity,path,files},body:[license,...bodies].join('\n\n') };
}

// Keep the first bundler's inputs next to its output. The second bundler
// sees the compiled entry as one file, even for independent Growth archives.
export function bundleNotice(modules) {
  const paths=[...modules].map(local).sort();
  return header+JSON.stringify(paths)+'\n\n'+paths.map(path=>{
    const {id,body}=vendor(join(root,path));
    return id+'\n\n'+body;
  }).join(split)+'\n';
}
export function readBundle(path,vendors) {
  const body=text(path);
  if (!body.startsWith(header)) throw new Error('请重新构建浏览器入口 '+path);
  const paths=JSON.parse(body.slice(header.length,body.indexOf('\n')));
  if (!Array.isArray(paths) || paths.some(p=>typeof p!=='string' || !Object.hasOwn(lock,p) || !lock[p].integrity))
    throw new Error('无效的浏览器依赖记录 '+path);
  const modules=new Set(paths.map(p=>join(root,p)));
  if (bundleNotice(modules)!==body) throw new Error('内联依赖声明已变更 '+path);
  for (const dir of modules) vendors.add(dir);
}

export function sourceLine(entry) {
  const pin=entry.revision ? 'Revision '+entry.revision : 'SHA-256 '+entry.sha256;
  return [entry.file, entry.url, pin].join('  ');
}

function componentNotice(item,sources) {
  const links=sources.filter(a=>a.component===item.id).map(sourceLine).join('\n');
  return [item.name+' '+item.version,item.license,item.source,links,normalized(text(file(item.notice)))].filter(Boolean).join('\n\n');
}

export function collectDistribution(output,vendors,packages,target,bundles) {
  const platform=target?.platform;
  const labels=new Set([...packages.keys(),...bundles.map(b=>b.name)]);
  const web=packages.get('@mokrew/growth.web');
  if (web && existsSync(join(web,'assets/preview-mermaid/mermaid.esm.min.mjs'))) vendors.add(join(root,'node_modules/mermaid'));
  if (web && existsSync(join(web,'assets/file-icons/theme.json'))) vendors.add(join(root,'node_modules/material-icon-theme'));
  const deps=new Map();
  for (const directory of [...vendors].sort()) {
    const {id,info,body}=vendor(directory);
    if (deps.has(id) && deps.get(id).integrity!==info.integrity) throw new Error('同版本 npm 来源不一致 '+id);
    deps.set(id,info);
    output.set(id,body);
    labels.add(id);
  }
  const supplements=registry.components.filter(item=>matches(item,labels,platform));
  const sources=archives.filter(a=>supplements.some(s=>s.id===a.component));
  for (const item of supplements) {
    output.set('third-party/'+item.id,componentNotice(item,sources));
  }
  return { npm:[...deps.values()], supplements,sources, resources:resourceInventory(packages) };
}
export function renderNotices(output) {
  return [text(join(root,noticesFile)),...[...output.keys()].sort().map(key=>key+'\n\n'+output.get(key))].join(split)+'\n';
}
function makeBom(release,inventory) {
  const components=[];
  const push=(item,scope,kind) => {
    const ref=kind+':'+label(item);
    if (components.some(c=>c['bom-ref']===ref)) return;
    components.push({type:kind==='resource'?'file':'library','bom-ref':ref,name:item.name,version:item.version,scope,
      licenses:[{license:{name:item.license}}],...(item.purl ? {purl:item.purl} : {}),
      ...(item.sha256 ? {hashes:[{alg:'SHA-256',content:item.sha256}]} : {}),
      ...(item.source ? {externalReferences:[{type:'distribution',url:item.source}]} : {}),
      properties:[{name:'mokrew:origin',value:kind}]});
  };
  for (const c of [...release.components,...release.bundles]) push(c,'required','workspace');
  for (const item of inventory.npm) push(item,'required','npm');
  for (const item of inventory.resources) push(item,'required','resource');
  for (const {sha256, ...item} of inventory.supplements) push(item,'required',item.category);
  if (inventory.supplements.some(c=>c.id==='mermaid')) for (const item of mermaid) push(item,'required','mermaid');
  // A supplier build graph is evidence, not a claim that every macro ships.
  if (inventory.supplements.some(c=>c.id==='canvas')) for (const item of canvas) push(item,'optional','canvas-build');
  return {bomFormat:'CycloneDX',specVersion:'1.6',version:1,metadata:{component:{
    type:'application',name:release.product,version:release.version}},components};
}
export function writeDistribution(directory,record,details,output) {
  const inventory={schema:1,product:record.product,version:record.version,target:record.target,...details,
    notices:Object.fromEntries([...output.keys()].sort().map(id=>[id,digest(output.get(id))]))};
  writeFileSync(join(directory,noticesFile),renderNotices(output));
  writeFileSync(join(directory,inventoryFile),json(inventory));
  writeFileSync(join(directory,sbomFile),json(makeBom(record,inventory)));
  record.materials=Object.fromEntries(distributionFiles.map(p=>[p,digest(readFileSync(join(directory,p)))]));
}
export function verifyDistribution(get,record) {
  const inventory=JSON.parse(get(inventoryFile));
  const notices=get(noticesFile);
  if (inventory.product!==record.product || inventory.version!==record.version ||
      JSON.stringify(inventory.target)!==JSON.stringify(record.target) ||
      JSON.stringify(Object.keys(inventory.notices).sort())!==JSON.stringify(record.notices)) throw new Error('第三方目录与发行身份不一致');
  const labels=new Set([...record.components,...record.bundles].map(c=>c.name));
  for (const item of inventory.npm) {
    if (typeof item.path!=='string' || !Object.hasOwn(lock,item.path) || !lock[item.path].integrity) throw new Error('无效的 npm 路径');
    const {id,info,body}=vendor(join(root,item.path));
    if (JSON.stringify(item)!==JSON.stringify(info) || !notices.includes(id+'\n\n'+body)) throw new Error('缺少依赖声明 '+id);
    labels.add(id);
  }
  for (const resource of inventory.resources) {
    if (typeof resource.owner!=='string' || !resource.owner.startsWith('@mokrew/') || !labels.has(resource.owner) ||
      assets['packages/'+resource.owner.slice(8)+'/'+resource.path]!==resource.sha256)
      throw new Error('未登记的发布资源 '+resource.name);
  }
  const expected=registry.components.filter(item=>matches(item,labels,record.target?.platform));
  if (JSON.stringify(expected)!==JSON.stringify(inventory.supplements) ||
      JSON.stringify(archives.filter(a=>expected.some(c=>c.id===a.component)))!==JSON.stringify(inventory.sources))
    throw new Error('组件与第三方权利或源码清单不一致');
  for (const c of expected) {
    if (!notices.includes('third-party/'+c.id+'\n\n'+componentNotice(c,inventory.sources)))
      throw new Error('缺少第三方声明 '+c.name);
  }
  if (get(sbomFile)!==json(makeBom(record,inventory))) throw new Error('SBOM 与实际清单不一致');
  for (const p of distributionFiles) if (record.materials?.[p]!==digest(get(p))) throw new Error('发行材料摘要不符 '+p);
  return inventory;
}
