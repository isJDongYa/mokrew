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
import {execFileSync} from 'node:child_process';
import {copyFileSync,existsSync,readFileSync,readdirSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {owner,page,action} from './check-pdf-core-metrics-desktop.mjs';
import {reopenConvertedOffice} from './check-pdf-docx-conversion-desktop.mjs';

const file='pdf-34-calibration-packet-protection.pdf';
export const fixtures=[file];
const gate='.pdf-unlock-dialog[open] ',protection='.pdf-protection-dialog[open] ';
const picker='.path-picker[open] ',password=gate+'input[type=password]';
const restricted='synthetic-reader-34',admin='synthetic-owner-34';
async function check(ctx,compact){
  const {ui,evaluate,until,project,savedChecklistSamples:dir,host,activeDocument,hit,valueOf,shot,resize,toggleMax}=ctx;
  const {record,checkSize}=profile(ctx,compact);
  await resize(1460,980);
  await owner(ctx);
  const original=readFileSync(join(project,file));
  const initial=readdirSync(project).sort();
  const open=async()=>{
    await hit('request protected PDF from file tree','.file-row[aria-label="'+file+'"]');
    await until(()=>evaluate('!!'+ui(password)),'show access prompt');
    assert.equal(await evaluate(ui(password)+'.value.length'),0);
    assert.equal(await evaluate(ui(password)+'.autocomplete'),'off');
  };
  const submit=async secret=>{
    await valueOf(password,secret);
    await hit('try the current test credential',gate+action('解锁')+':enabled');
  };
  const info=async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'security'})).content;
  const unlock=async(role,secret)=>{
    await open();
    await submit(secret);
    await until(()=>evaluate('!'+ui(gate.trim())+' && !!'+ui(page(1))),'open protected PDF');
    await toggleMax(true);
    await checkSize();
    const policy=await info();
    assert.equal(policy.encrypted,true);
    assert.equal(policy.access.authenticatedAs,role);
    await record('access-'+role,undefined,{role,copy:policy.access.copy});
    return policy.access;
  };
  await open();
  await shot('pdf-credentials-start');
  for(const n of [1,2]){
    const wrong='test-rejected-'+n;
    await submit(wrong);
    await until(()=>evaluate(ui(gate+'[role=status]')+'?.innerText.includes("密码不正确") && !'+ui(gate+action('解锁'))+'.disabled'),'reject attempt '+n);
    assert.equal(await evaluate('document.body.innerText.includes('+JSON.stringify(wrong)+') || !!'+ui(password)+'.getAttribute("value")'),false);
    assert.equal(await evaluate('document.activeElement==='+ui(password)),true);
    await shot('pdf-credentials-attempt-'+n);
  }
  await hit('cancel password prompt',gate+action('关闭'));
  await until(()=>evaluate('!'+ui(gate.trim())),'return to the file tree');
  assert.deepEqual(readdirSync(project).sort(),initial);
  assert.deepEqual(readFileSync(join(project,file)),original);
  await shot('pdf-credentials-dismissed');
  const read=await unlock('user',restricted);
  assert.equal(read.copy,false);
  assert.ok(await evaluate(ui('button.document-mode')+'.disabled'));
  await until(()=>evaluate(ui('.pdf-inferred-reading-status[data-state="copy-restricted"]')+'?.innerText.includes("复制受限")'),'actual restriction message');
  const protectedInfo=async role=>{
    await press(ctx,action('PDF 保护设置'));
    await until(()=>evaluate('!!'+ui(protection+'[data-pdf-credential-role="'+role+'"]')),'show '+role+' permissions');
  };
  await protectedInfo('user');
  const remove=protection+action('移除密码保护…');
  assert.equal(await evaluate(ui(remove)+'.disabled'),true);
  assert.match(await evaluate(ui('#pdf-remove-password-notice')+'.innerText'),/所有者密码/);
  const denied=[];
  for(const view of ['pdf-docx-conversion','pdf-xlsx-conversion','pdf-pptx-conversion','scan-export']){
    await assert.rejects(host.runtime.dispatch('document.preview',{id:await activeDocument(),view,pages:[1],pageNumbers:[1],dpi:72,mode:'page'}),e=>{
      denied.push({view,reason:e.message});
      return /权限|不允许|受限|复制|导出|加密|受保护/u.test(e.message);
    });
  }
  await record('protection-disabled',undefined,{denied});
  await hit('close security details',protection+action('关闭'));
  const id=await activeDocument();
  await toggleMax(false);
  await hit('close restricted document','.tab button.title[aria-label="'+file+'"] ~ .tab-close');
  await until(()=>evaluate('!'+ui('.tab button.title[aria-label="'+file+'"]')),'drop restricted tab');
  await host.runtime.dispatch('document.discard',{id}).catch(e=>{if(!/找不到|不存在|not found/iu.test(e.message))throw e;});
  assert.deepEqual(readFileSync(join(project,file)),original);
  await unlock('owner',admin);
  await protectedInfo('owner');
  assert.equal(await evaluate(ui(remove)+'.disabled'),false);
  const pass=protection+'input[aria-label="当前所有者密码"]';
  await press(ctx,remove);
  await until(()=>evaluate('document.activeElement==='+ui(pass)),'owner credential required');
  const label='approved-copy.pdf',output=join(project,label);
  const save=async credential=>{
    await valueOf(pass,credential);
    await press(ctx,remove);
    const name=picker+'.path-picker-details input';
    await until(()=>evaluate('!!'+ui(name)),'new independent output');
    assert.match(await evaluate(ui(name)+'.value'),/-unprotected\.pdf$/u);
    await valueOf(name,label);
    await press(ctx,picker+'.path-picker-accept:enabled');
  };
  await save(restricted);
  await until(()=>evaluate('!!'+ui(picker+'.path-picker-error:not([hidden])')+'?.innerText'),'reject reader credential a second time');
  assert.equal(existsSync(output),false);
  await record('owner-rejected-reader');
  await press(ctx,picker+action('关闭'));
  await until(()=>evaluate('!'+ui(picker.trim())),'dismiss failed output');
  await save(admin);
  await until(()=>existsSync(output)&&evaluate('!'+ui(protection.trim())+' && !!'+ui('.tab[data-active=true] button[aria-label="'+label+'"]')+' && !!'+ui(page(1))),'load the new copy');
  assert.equal((await info()).encrypted,false);
  assert.deepEqual(readFileSync(join(project,file)),original);
  await reopenConvertedOffice(ctx,label,page(1));
  assert.equal((await info()).encrypted,false);
  await checkSize();
  assert.deepEqual(readFileSync(join(project,file)),original);
  copyFileSync(output,join(dir,label));
  const program=`import sys,json,hashlib,pikepdf,pymupdf
key=sys.stdin.read()
with pikepdf.open(sys.argv[1],password=key) as src,pikepdf.open(sys.argv[2],attempt_recovery=False) as dst:
 assert src.is_encrypted and not dst.is_encrypted
 assert '/Encrypt' not in dst.trailer and '/Prev' not in dst.trailer
 assert src.Root.Metadata.read_bytes()==dst.Root.Metadata.read_bytes()
 assert not dst.check_pdf_syntax()
with pymupdf.open(sys.argv[1]) as a,pymupdf.open(sys.argv[2]) as b:
 assert a.authenticate(key) and not b.needs_pass
 assert len(a)==len(b)>0
 def pixels(p):return hashlib.sha256(p.get_pixmap(dpi=144).samples).hexdigest()
 pages=[]
 for p,q in zip(a,b):
  assert pixels(p)==pixels(q)
  assert p.get_text()==q.get_text()
  pages.append(pixels(q))
 print(json.dumps(dict(encrypted=False,pages=pages)))`;
  const verification=JSON.parse(execFileSync(process.env.MOKREW_PDF_PYTHON??'python3',['-c',program,join(project,file),output],{encoding:'utf8',input:admin}));
  const report={denied,source:hash(original),copy:hash(readFileSync(output)),verification};
  console.log(report);
  writeFileSync(join(dir,'owner-copy.json'),JSON.stringify(report,null,2));
  writeFileSync(join(dir,'verify.py'),program);
  await record('owner-reopened',undefined,report);
}
export const wide=ctx=>check(ctx,false);
export const compact=ctx=>check(ctx,true);
