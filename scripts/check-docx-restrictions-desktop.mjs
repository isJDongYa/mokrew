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
import { buildId } from './document-check.mjs';
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {createHash,randomBytes} from 'node:crypto';
import {strToU8,strFromU8,zipSync,unzipSync} from 'fflate';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';

export const fixtures=['docx-54-editable-ranges.docx','docx-01-operations-handbook.docx','docx-76-protected-inspection-form.docx','docx-26-tide-gate-revision-batches.docx'];
const [rangeFile,handbook,formFile,reviewFile]=fixtures;
const ribbon='.document-ribbon:not([hidden])',tab=id=>ribbon+' [data-office-tab="'+id+'"]';
const action=s=>ribbon+' button[aria-label="'+s+'"]';
const panel='.form-popover form',submit=panel+' button[type=submit]',paper='.document-body .office-page';
const line=p=>paper+' p[data-paragraph="'+p.id+'"]';
const main='word/document.xml',settings='word/settings.xml';
const build=buildId;
const guard=w=>w.settings?.documentProtection?.enforcement?w.settings.documentProtection.edit:null;
const fingerprint=w=>({
  restriction:guard(w),tracking:!!w.trackChanges,exceptions:w.editableRanges,
  revisions:w.revisions.map(r=>[r.id,r.author,r.type,r.text]),text:w.blocks.map(p=>p.text),
  bold:w.blocks.map(p=>p.runs?.filter(r=>r.bold).map(r=>r.text))
});
// A synthetic credential exists only in this test renderer and its generating
// process. No external credential, external editor or OS clipboard is involved.
function protectedCopy(bytes,password){
  const parts=unzipSync(bytes);
  const salt=randomBytes(16),spins=100000;
  let hash=createHash('sha512').update(salt).update(password,'utf16le').digest();
  const index=Buffer.alloc(4);
  for(let i=0;i<spins;i++){
    index.writeUInt32LE(i);hash=createHash('sha512').update(hash).update(index).digest();
  }
  const xml=strFromU8(parts[settings]);assert.doesNotMatch(xml,/<w:documentProtection\b/);
  const node='<w:documentProtection w:edit="readOnly" w:enforcement="1" w:formatting="0" w:cryptProviderType="rsaAES"'+
    ' w:cryptAlgorithmClass="hash" w:cryptAlgorithmType="typeAny" w:cryptAlgorithmSid="14" w:cryptSpinCount="'+spins+
    '" w:hash="'+hash.toString('base64')+'" w:salt="'+salt.toString('base64')+'"/>';
  parts[settings]=strToU8(xml.replace(/<w:(?:defaultTabStop|characterSpacingControl)\b/u,m=>node+m));
  assert.ok(strFromU8(parts[settings]).includes(node));
  return zipSync(parts);
}

async function open(c,file,tag,password){
  const d=localDocxDriver(c);
  const {evaluate,shot,project,mouseClick,until}=c;
  const source=assertTestCopy(project,file),path=join(project,file),read=()=>readFileSync(path);
  if(password)writeFileSync(path,protectedCopy(read(),password));
  const base=unzipSync(read());
  const state={file,build:build(),source:source.hash,input:source.check(),steps:[]};
  const step=async(label,data={})=>{
    const {revision,cursor,dirty}=await d.status();
    state.steps.push({label,revision,cursor,dirty,...data});
    d.record(tag,null,state);console.log(label,revision,cursor);
  };
  const paint=()=>evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  const click=async selector=>{
    await d.observe(selector);
    await until(()=>evaluate('('+function(s){
      const e=document.querySelector(s),r=e?.getBoundingClientRect();
      return !!e&&!e.disabled&&e.contains(document.elementFromPoint(r.x+r.width/2,r.y+r.height/2));
    }+')('+JSON.stringify(selector)+')'),'reachable '+selector);
    await mouseClick(selector);await paint();
  };
  await c.resize(1780,1000);await d.scenario(file);
  const original=await d.word();
  await step('file tree',{mode:guard(original),commands:(await d.status()).cursor});
  const edit=async(label,operation,check)=>{
    const old=fingerprint(await d.word()),before=await d.status();
    await operation();
    await until(async()=>(await d.status()).cursor===before.cursor+1,label+' changes document');await paint();
    const w=await d.word(),after=fingerprint(w);check(w);assert.notDeepEqual(old,after);
    await step(label,{mode:guard(w),revisions:w.revisions.length});
    await d.roundtrip(w=>{assert.deepEqual(fingerprint(w),old);return true},w=>{assert.deepEqual(fingerprint(w),after);return true});
    await step(label+' undo+redo',{undo:true,redo:true});
    return w;
  };
  const info=async()=>{
    await click(action('查看编辑限制'));
    await d.observe('.word-restriction-info');
    const text=await evaluate('document.querySelector(".word-restriction-info").innerText');
    await step('permission summary',{text});
    await shot(tag+'-info');await click(submit);return text;
  };
  const fixed=async(p,str)=>{
    const q=line(p),i=p.text.indexOf(str);assert.ok(i>=0);
    assert.equal(await d.select(q,q,i,i+str.length),str);
    await paint();
  };
  const set=async mode=>{
    await click(action('设置保护'));
    await c.valueOf(panel+' select',mode);await click(submit);
  };
  const snap=s=>shot(tag+'-'+s);
  const finish=async(ids,allowed)=>{
    if(allowed){
      const expected=fingerprint(await d.word()),prior=await c.activeDocument();
      await c.saveDocument();
      const disk=unzipSync(read());
      const changed=[...new Set([...Object.keys(base),...Object.keys(disk)])].filter(k=>!disk[k]||!base[k]||Buffer.compare(disk[k],base[k]));
      assert.ok(changed.length);assert.ok(changed.every(k=>allowed.includes(k)),JSON.stringify(changed));
      if(password)assert.ok(Object.values(disk).every(b=>!Buffer.from(b).includes(password)));
      await c.reopenSavedOffice(file,paper);
      assert.notEqual(await c.activeDocument(),prior);
      assert.deepEqual(fingerprint(await d.word()),expected);
      assert.equal((await d.status()).dirty,false);await paint();
      await step('saved and reopened',{saved:source.check(),changed,mode:guard(await d.word())});
      await snap('reopened');
    }else{
      assert.equal(source.check(),state.input);assert.equal((await d.status()).dirty,false);
      await step('unchanged');
    }
    state.finish=build();assert.equal(state.finish,state.build);
    d.record(tag,file,state);c.passed(...ids.map(x=>'UI-'+x));
  };
  return {...d,step,paint,click,edit,info,fixed,set,snap,finish,original};
}

async function stop(c,secret){
  const password=secret?randomBytes(16).toString('hex'):undefined;
  const d=await open(c,rangeFile,secret?'qr-credential':'qr-open',password);
  const p=d.original.blocks.find(b=>b.text?.startsWith('Protected text.'));
  await d.click(tab('review'));
  if(secret)assert.equal(guard(d.original),'readOnly');
  else await d.edit('read-only',()=>d.set('readOnly'),w=>assert.equal(guard(w),'readOnly'));
  assert.match(await d.info(),/只读/u);
  await d.click(tab('home'));await d.fixed(p,'Protected');
  await d.observe(action('加粗')+':disabled');
  await d.click(tab('review'));
  const before=await d.status(),input=panel+' input[type=password]';
  if(secret){
    await d.click(action('停止保护'));await d.observe(input);await d.snap('challenge');
    await c.valueOf(input,password);await d.click(panel+' button[type=button]');
    assert.equal(guard(await d.word()),'readOnly');assert.equal((await d.status()).revision,before.revision);
    await d.step('cancel keeps restriction');
  }
  await d.edit('stop protection',async()=>{
    await d.click(action('停止保护'));
    if(secret){await d.observe(input);await c.valueOf(input,password);await d.click(submit)}
  },w=>assert.equal(guard(w),null));
  if(secret){
    const id=await c.activeDocument();
    const owner=c.host.runtime.tree.startById('mokrew.documents');
    const row=owner.store.read().documents.find(e=>e.id===id);
    assert.ok(row.history.length===0&&row.protectedHistory?.length===1);
    assert.ok(!JSON.stringify(row).includes(password)&&!JSON.stringify(row).includes('editRestrictionProof'));
    await d.step('protected history',{plainHistoryLength:0,protectedHistoryLength:1});
  }
  await d.click(tab('home'));await d.fixed(p,'Protected');
  await d.observe(action('加粗')+':enabled');
  await d.snap('restored');
  await d.edit('direct input',()=>d.typing('Public'),w=>assert.equal(w.blocks.find(v=>v.id===p.id).text,p.text.replace('Protected','Public')));
  await d.finish(['T264'],[main,settings]);
}
export const qrStopTest=c=>stop(c,true);
export const qrStopOpen=c=>stop(c,false);

export async function qrForms(c){
  const d=await open(c,formFile,'qr-forms');
  assert.equal(guard(d.original),'forms');
  await d.click(tab('developer'));
  const info=await d.info();
  assert.match(info,/填写/u);assert.ok(info.includes('Shift operator'));assert.ok(!info.includes('Supervisory approval'));
  await d.observe(action('填写允许编辑的控件')+':enabled');
  assert.equal(await c.evaluate('!!document.querySelector('+JSON.stringify(tab('review'))+')'),false);
  const prior=(await d.status()).revision;
  await d.press('e','KeyE',69,process.platform==='darwin'?12:10);
  await d.paint();assert.equal((await d.status()).revision,prior);
  assert.equal(guard(await d.word()),'forms');assert.equal(!!(await d.word()).trackChanges,false);
  await d.step('forms hide review and block tracking');await d.snap('restricted');
  await d.finish(['N103','T248']);
}
async function restrict(c,withException){
  const d=await open(c,withException?rangeFile:handbook,withException?'qr-range':'qr-read');
  const p=withException?d.original.blocks.find(v=>v.text?.startsWith('Protected text.')):d.original.blocks[1];
  const prohibited=withException?'Protected':'测试手册';
  await d.click(tab('review'));
  if(withException){
    await d.fixed(p,'Flow setting');
    await d.edit('allow selection',()=>d.click(action('允许编辑选区')),w=>{
      const [r]=w.editableRanges;assert.equal(p.text.slice(r.start.offset,r.end.offset),'Flow setting');
    });
  }
  await d.edit('protect copy',()=>d.set('readOnly'),w=>assert.equal(guard(w),'readOnly'));
  await d.fixed(p,prohibited);
  const text=await d.info();assert.match(text,/只读/);
  if(withException)assert.match(text,/例外区域[\s\S]*所有人/);
  const selected=()=>c.evaluate('getSelection().toString()');
  const afterInfo=await selected();await d.step('selection after scope info',{afterInfo,prohibited});
  assert.equal(afterInfo,prohibited);
  await d.click(tab('home'));await d.observe(action('加粗')+':disabled');
  const before=await d.status(),old=fingerprint(await d.word());
  await d.press('b','KeyB',66,process.platform==='darwin'?4:2);
  await d.paint();
  assert.deepEqual(fingerprint(await d.word()),old);
  assert.equal((await d.status()).revision,before.revision);
  await d.step('prohibited shortcut retained selection',{selected:await selected()});
  assert.equal(await selected(),prohibited);
  await d.snap('denied');
  if(withException){
    await d.fixed(p,'Flow setting');await d.observe(action('加粗')+':enabled');
    await d.edit('permitted typing',()=>d.typing('Approved flow'),w=>{
      assert.equal(w.blocks.find(v=>v.id===p.id).text,p.text.replace('Flow setting','Approved flow'));
    });
    await d.snap('allowed');
  }
  await d.finish(['N103'],withException?[main,settings]:[settings]);
}
export const qrRanges=c=>restrict(c,true);
export const qrReadOnly=c=>restrict(c,false);

export async function qrTracking(c){
  const d=await open(c,reviewFile,'qr-tracking'),author='Harbor desk';
  const name='更改用户名…',options='修订选项…';
  const menu=label=>'[role=menuitem][aria-label="'+label+'"]';
  const arrow=()=>d.click(action('修订选项'));
  const revision=(await d.status()).revision;
  await d.click(tab('review'));await arrow();
  const labels=await c.evaluate('[...document.querySelectorAll("[role=menuitem]")].map(b=>b.ariaLabel)');
  assert.deepEqual(labels,['修订',options,name]);
  await d.step('menu',{labels});await d.snap('menu');
  await d.click(menu(name));await c.valueOf(panel+' input[aria-label="本机修订作者"]',author);
  await d.snap('author');await d.click(submit);
  await arrow();await d.click(menu(options));
  const color=panel+' input[type=color]';
  await c.valueOf(color,'#942250');await d.snap('options');await d.click(submit);
  await arrow();await d.click(menu(options));
  assert.equal(await c.evaluate('document.querySelector('+JSON.stringify(color)+').value'),'#942250');
  await d.press('Escape','Escape',27);await d.paint();
  assert.equal((await d.status()).revision,revision);
  await d.step('local options preserved',{color:'#942250',author});
  for(const active of [true,false]){
    await d.edit('tracking '+active,async()=>{await arrow();await d.click(menu('修订'))},w=>assert.equal(!!w.trackChanges,active));
  }
  await d.edit('forced tracking',()=>d.set('trackedChanges'),w=>assert.equal(guard(w),'trackedChanges'));
  await d.observe(action('修订')+':disabled');await d.observe(action('修订选项')+':disabled');
  const before=await d.status();
  await d.press('e','KeyE',69,process.platform==='darwin'?12:10);await d.paint();
  assert.equal((await d.status()).revision,before.revision);
  assert.equal(guard(await d.word()),'trackedChanges');assert.equal((await d.word()).trackChanges,true);
  await d.snap('forced');
  const p=d.original.blocks.find(v=>v.type==='paragraph'&&v.text?.length>15&&!v.runs.some(r=>r.revision));
  await d.edit('tracked typing',async()=>{await d.clickGlyph(line(p),2);await d.typing('Trace')},
    w=>assert.ok(w.revisions.some(r=>r.text==='Trace'&&r.author===author)));
  const ink=await c.evaluate('getComputedStyle(document.querySelector("[data-word-revision-author=\\"Harbor desk\\"]")).getPropertyValue("--word-review-color").trim()');
  assert.equal(ink,'#942250');
  await d.step('new revision',{author,ink});
  await d.snap('attributed');
  await d.finish(['T248'],[main,settings]);
}
