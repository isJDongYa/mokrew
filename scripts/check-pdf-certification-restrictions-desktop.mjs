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
import { hash, press, profile } from './pdf-desktop-workbench.mjs';
import assert from 'node:assert/strict';
import { importTestIdentity } from './pdf-checks/support/identity.mjs';
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {owner,action,page} from './check-pdf-core-metrics-desktop.mjs';

const file='pdf-31-control-room-signoff.pdf',saved='certified-31.pdf';
export const fixtures=[file];
async function certify(ctx,compact) {
  const {call,hit,evaluate,until,ui,openOffice,activeDocument,project,savedChecklistSamples,host}=ctx;
  const {record,checkSize}=profile(ctx,compact);
  const send=(method,args)=>host.runtime.dispatch(method,{...args,workspace:ctx.workspace.id,session:ctx.firstChat.id});
  const original=readFileSync(join(project,file));
  await ctx.resize(1460,980);
  await owner(ctx);
  await openOffice(file,page(1));
  const id=await activeDocument();
  const {revision}=await send('document.status',{id});
  const targets=await send('document.pdfSigningTargets',{id,revision});
  assert.equal(targets.source.sha256,hash(original));
  const field=targets.fields.find(n=>n.label==='Operations certification');
  assert.ok(field);
  const password='local-only-certification-31';
  const path=join(project,saved);
  const certificate=await importTestIdentity({ project, send }, password);
  try{
    writeFileSync(join(savedChecklistSamples,'test-root.pem'),certificate.root);
    await send('document.pdfSign',{id,revision,path,sourceSha256:targets.source.sha256,password,
      certificate:certificate.id,kind:'certification',permission:1,field:field.id,reason:'Restricted field test'});
  }finally{await send('document.pdfSigningRemove',{certificate:certificate.id})}
  const bytes=readFileSync(path);
  assert.deepEqual(bytes.subarray(0,original.length),original);
  copyFileSync(path,join(savedChecklistSamples,saved));
  await ctx.toggleMax(false);
  await openOffice(saved,page(1));
  await checkSize();
  const current=await activeDocument();
  const status=()=>send('document.status',{id:current});
  const before=await status();
  const details=async()=>(await send('document.preview',{id:current,view:'signatures'})).content;
  const report=await details();
  const [entry]=report.entries;
  assert.equal(entry.integrity,'valid');
  assert.equal(entry.permission,1);
  assert.equal(entry.laterRevisions,0);
  writeFileSync(join(savedChecklistSamples,'signature-report.json'),JSON.stringify(report,null,2));
  await record('restricted-before',undefined,{file,saved,permission:entry.permission,source:hash(original),result:hash(bytes)});
  const edit='button.document-mode[aria-label="编辑"]:disabled';
  const button=await until(()=>evaluate(`(()=>{
    const c=${ui(edit)},b=c?.getBoundingClientRect();
    if(!b?.width)return;
    return {description:c.getAttribute('aria-description'),title:c.title,hint:c.dataset.hint,x:b.x+b.width/2,y:b.y+b.height/2};
  })()`),'certified source disables content editing');
  const {x,y}=button;
  assert.match(button.title,/签名.*只读.*修改正文.*数字签名/u);
  assert.equal(button.hint,button.title);
  assert.equal(button.description,button.title);
  assert.doesNotMatch(button.title,/账号|登录|升级|订阅|到期|购买/u);
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',x,y,buttons:0});
  await until(()=>evaluate(ui('.workbench-hint[role=tooltip]')+'?.textContent.includes("签名允许")'),'explain the editing restriction at the actual button');
  await record('certified-disabled',{x,y},button);
  for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,x,y,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
  assert.deepEqual(await status(),before);
  await press(ctx,action('数字签名'));
  const dialog='.pdf-signatures-dialog[open] ';
  const note=await until(()=>evaluate(ui(dialog+'[data-signature-detail="permission"]')+'?.textContent'),'read signature permissions');
  assert.match(note,/禁止修改文档/u);
  await record('certified-summary',undefined,{note});
  await hit('exit the signed revision dialog',dialog+action('关闭'));
  await until(()=>evaluate('!'+ui(dialog.trim())),'close the verified revision');
  assert.equal((await details()).entries[0].integrity,'valid');
  assert.deepEqual(await status(),before);
  assert.deepEqual(readFileSync(path),bytes);
  assert.deepEqual(readFileSync(join(project,file)),original);
  await record('certified-closed',undefined,{sha256:hash(bytes)});
}
export const wide=ctx=>certify(ctx,false);
export const compact=ctx=>certify(ctx,true);
