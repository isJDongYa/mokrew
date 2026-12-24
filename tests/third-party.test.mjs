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
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import test from 'node:test';
import { stripHeader } from '../scripts/license-headers.mjs';
import { digest, read, root, text } from '../scripts/license-policy.mjs';
import { collectDistribution, inventoryFile, noticesFile, sbomFile, validateRegistry,
  verifyDistribution, verifyMermaid, writeDistribution } from '../scripts/third-party.mjs';
import { windowsQpdfFiles } from '../scripts/stage-qpdf.mjs';
import { fileTypeIcon } from '../scripts/file-type-icons.mjs';
import { GrowthCatalogue, inspectPackage } from '@mokrew/growth/catalogue';
import { packageEvidence } from '@mokrew/growth/manifest';

const tree=join(root,'dist/tree');
const get=file=>text(join(tree,file));
const release=JSON.parse(get('LICENSES/release.json'));
const temp=t=>{
  const dir=mkdtempSync(join(tmpdir(),'mokrew-distribution-'));
  t.after(()=>rmSync(dir,{recursive:true,force:true}));
  return dir;
};
test('third-party materials match the prebuilt graph, platform and source pins',()=>{
  validateRegistry();
  verifyMermaid(join(root,'node_modules/mermaid'));
  const inventory=verifyDistribution(get,release);
  const bom=JSON.parse(get(sbomFile));
  assert.equal(bom.bomFormat,'CycloneDX');
  assert.equal(new Set(bom.components.map(c=>c['bom-ref'])).size,bom.components.length);
  assert.equal(bom.components.filter(c=>c['bom-ref'].startsWith('mermaid:')).length,47);
  assert.equal(bom.components.filter(c=>c['bom-ref'].startsWith('canvas-build:')).length,143);
  const notices=get(noticesFile);
  for (const name of ['Ebrahim Byagowi','Junyoung Choi','Andrew Maney','Ryan Day','Design Science','Daniel Martí',
    'W3C Software and Document License','opencc-data','GCC RUNTIME LIBRARY EXCEPTION']) {
    assert.equal(notices.includes(name),name!=='GCC RUNTIME LIBRARY EXCEPTION' || process.platform==='win32',name);
  }
  assert.equal(inventory.sources.filter(a=>a.file.endsWith('.patch')).length,4);
  assert.equal(inventory.sources.filter(a=>a.file.endsWith('.crate')).length,4);
  assert.ok(inventory.sources.some(a=>a.file==='ffmpeg.tar'));
  for (const id of ['node-addon-api','cfb-crc32']) {
    assert.ok(inventory.supplements.some(item=>item.id===id),id);
    assert.ok(notices.includes('third-party/'+id),id);
  }
  assert.equal(inventory.supplements.some(c=>c.id==='winpty'),process.platform==='win32');
  assert.equal(inventory.supplements.some(c=>c.id==='win-gcc'),process.platform==='win32');
});
test('replacing the self-reported digest cannot conceal missing W3C notice text',()=>{
  const altered=get(noticesFile).replace('W3C Software and Document License (2023)','removed');
  const record=structuredClone(release);
  record.materials[noticesFile]=digest(altered);
  assert.throws(()=>verifyDistribution(path=>path===noticesFile?altered:get(path),record),/W3C/u);
});
test('Windows QPDF has an exact closure and node-pty requires its own winpty grant',t=>{
  assert.deepEqual(windowsQpdfFiles,['qpdf.exe','qpdf30.dll','libgcc_s_seh-1.dll','libstdc++-6.dll','libwinpthread-1.dll']);
  const stage=temp(t);
  const record={version:'0.5.0',product:'sample',target:{platform:'win32'},components:[],bundles:[]};
  const output=new Map();
  const data=collectDistribution(output,new Set([join(root,'node_modules/node-pty')]),new Map(),record.target,[]);
  assert.ok(data.supplements.some(s=>s.id==='conpty'));
  assert.ok(data.supplements.some(s=>s.id==='winpty'));
  assert.ok(data.sources.some(s=>s.component==='win-gcc'));
  output.delete('third-party/winpty');
  record.notices=[...output.keys()].sort();
  mkdirSync(join(stage,'LICENSES/third-party'),{recursive:true});
  writeDistribution(stage,record,data,output);
  assert.throws(()=>verifyDistribution(path=>text(join(stage,path)),record),/winpty/u);
});
test('standalone PowerPoint rejects lost Mokrew and third-party notices after repacking',t=>{
  const stage=temp(t);
  const path=join(stage,'slides.growth');
  execFileSync(process.execPath,['scripts/growth.mjs','pack','packages/growth.document.pptx',path],{cwd:root});
  const archive=read(path);
  const files=new Map(archive.files);
  const body=Buffer.from(files.get(noticesFile),'base64').toString();
  for (const item of ['Wyatt Baldwin','Ryan Day','Kazuhiko Arase','nk2028','opencc-data','mtx.tar.gz']) assert.ok(body.includes(item),item);
  assert.ok(!body.includes('FFmpeg in Electron 45.2.3'));
  const inventory=JSON.parse(Buffer.from(files.get(inventoryFile),'base64'));
  assert.ok(inventory.npm.some(item=>item.name==='opencc-js' && item.version==='1.4.2'));
  const verify=()=>execFileSync(process.execPath,['scripts/license-audit.mjs','verify',path],{cwd:root,stdio:'pipe'});
  verify();
  function repack() {
    archive.files=[...files];
    archive.digest=packageEvidence(archive.files.map(([name,value])=>[name,digest(Buffer.from(value,'base64'))]));
    writeFileSync(path,JSON.stringify(archive));
  }
  const entry='dist/ui/workspace.js';
  const original=files.get(entry);
  const code=Buffer.from(original,'base64').toString();
  files.set(entry,Buffer.from(stripHeader(entry,code)).toString('base64'));
  repack();
  assert.throws(verify,/Mokrew license header/u);
  files.set(entry,original);
  const altered=body.replaceAll('Ryan Day','removed');
  files.set(noticesFile,Buffer.from(altered).toString('base64'));
  const record=JSON.parse(Buffer.from(files.get('LICENSES/release.json'),'base64'));
  record.materials[noticesFile]=digest(altered);
  files.set('LICENSES/release.json',Buffer.from(JSON.stringify(record)).toString('base64'));
  repack();
  assert.throws(verify,/qrcode|QRCode/u);
});
test('an installed independent Growth exposes only verified license documents',t=>{
  const dir=temp(t);
  const plugin=join(dir,'independent-license');
  execFileSync(process.execPath,['scripts/growth.mjs','create',plugin],{cwd:root});
  writeFileSync(join(plugin,'LICENSE'),'Independent author');
  const pack=inspectPackage(plugin,'installed');
  const catalogue=Object.create(GrowthCatalogue.prototype);
  catalogue.packages=new Map([[pack.evidence,pack]]);
  assert.equal(catalogue.notices().length,1);
  assert.match(catalogue.notices(pack.evidence).text,/Independent author/u);
  assert.throws(()=>catalogue.notices('../LICENSE'));
  writeFileSync(join(plugin,'LICENSE'),'Unverified edit');
  assert.throws(()=>catalogue.notices(pack.evidence),/发生变化/u);
});
test('file type glyphs retain paths without copying selected vendor marks',()=>{
  for (const name of ['word','powerpoint','pdf','table','vscode','google','adobe-photoshop']) {
    const path=join(tree,'node_modules/@mokrew/growth.web/assets/file-icons',name+'.svg');
    assert.equal(text(path),fileTypeIcon(name+'.svg'));
    assert.notEqual(text(path),text(join(root,'node_modules/material-icon-theme/icons',name+'.svg')));
  }
});
