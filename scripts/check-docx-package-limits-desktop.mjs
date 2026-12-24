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
import {readFileSync,statSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,unzipSync} from 'fflate';
import {open,page,q,ribbon,sha,values} from './check-docx-story-paper-desktop.mjs';

export const macroFiles=['docx-41-identity.docm','docx-41-identity.dotm'];
export const signedFiles=['docx-41-signed-ledger.docx'];
const members=parts=>Object.fromEntries(Object.keys(parts).sort().map(k=>[k,sha(parts[k])]));
const main='word/document.xml',rels='word/_rels/document.xml.rels',vba='word/vbaProject.bin';
const tab=id=>ribbon+' [data-office-tab="'+id+'"]';
const probe=(c,fn,...args)=>c.evaluate('('+fn+')(...'+q(args)+')');
const editMode='button.document-mode[aria-label="编辑"]';
const signedStatus='签名完整性通过，证书未验证';
const witness='Registry witness: measured depth 42 metres.';

async function inspect(c,name,prefix,key){
  const file=join(c.project,name),source=join(c.mediaFixture,'__echoink_document_fixtures__','docx',name);
  const a=statSync(file),b=statSync(source);
  assert.ok(a.dev!==b.dev||a.ino!==b.ino);
  const digest=sha(readFileSync(source)),input=unzipSync(readFileSync(file));
  assert.ok(digest.startsWith(prefix));assert.equal(sha(readFileSync(file)),digest);
  const t=await open(c,name,key),{d}=t;
  const metadata=async()=>(await c.host.runtime.dispatch('document.preview',{id:await c.activeDocument()})).content.wordPackage;
  const unchanged=()=>{
    assert.equal(sha(readFileSync(source)),digest);
    assert.equal(sha(readFileSync(file)),digest);
  };
  const checkReader=async stage=>{
    await d.observe(editMode);await d.observe(page(1));
    await c.until(async()=>(await d.text(page(1))).includes('Package Custody Register'),'read-only package preview');
    const {cursor,dirty,mode}=await d.status();
    assert.deepEqual([cursor,dirty,mode],[0,false,'read']);
    await c.until(()=>probe(c,s=>document.querySelector(s+' img[src]')?.naturalWidth>0,page(1)),'reader image loaded');
    const state=await probe(c,s=>{
      const p=document.querySelector(s);
      return {editable:p.isContentEditable,picture:p.querySelectorAll('img[src]').length};
    },page(1));
    assert.deepEqual(state,{editable:false,picture:1});
    t.log(stage,{...state,cursor,mode,dirty});await c.shot(key+'-'+stage);
    await t.click(editMode);await d.observe(ribbon);await t.idle();
  };
  const properties=async(stage,expected,needle)=>{
    await t.click(ribbon+' .office-file-menu');
    const command='[role=menuitem][aria-label="文档属性"]';
    await d.observe(command);
    await probe(c,s=>{document.querySelector(s).scrollIntoView({block:'nearest'});return true},command);
    await t.idle();await t.click(command);
    const close='.office-properties:not([hidden]) .office-side-title button';
    await d.observe(close);
    const rows=await probe(c,text=>{
      const all=[...document.querySelectorAll('.office-properties:not([hidden]) .office-property')];
      all.find(el=>el.innerText.includes(text))?.scrollIntoView({block:'center'});
      return all.map(el=>el.innerText.trim()).filter(s=>/源文件类型|包签名|VBA 包部件/u.test(s));
    },needle);
    for(const text of expected)assert.ok(rows.some(s=>s.includes(text)),q(rows));
    t.log(stage,{rows});await c.shot(key+'-'+stage);await t.click(close);
    return rows;
  };
  await c.readable('reader before any attempt to change the package');
  await checkReader('initial-reader');
  assert.equal(t.word.blocks.at(-1).text,witness);
  unchanged();
  return {...t,input,unchanged,metadata,checkReader,properties};
}

export async function macroLimits(c){
  for(const [index,name] of macroFiles.entries()){
    const template=index===1,key=template?'macro-template':'macro-document';
    const title=template?'启用宏的 Word 模板':'启用宏的 Word 文档';
    const identity=template?'macroTemplate':'macroDocument';
    const type='application/vnd.ms-word.'+(template?'template.macroEnabledTemplate':'document.macroEnabled')+'.main+xml';
    const t=await inspect(c,name,template?'523f7d8b353b':'beb8f1737d1a',key),{d}=t;
    const only=template?[]:[vba];
    const check=async(stage,parts)=>{
      const info=await t.metadata();
      assert.deepEqual([info.identity,info.contentType,info.documentPart,info.extensionMismatch],[identity,type,main,false]);
      assert.deepEqual(info.macros,only);
      assert.deepEqual(Object.keys(parts).filter(path=>/vbaProject/iu.test(path)),only);
      const links=strFromU8(parts[rels]).match(/<Relationship [^>]*\/vbaProject"[^>]*>/gu)??[];
      assert.equal(links.length,only.length);
      if(!template)assert.match(links[0],/Target="vbaProject.bin"/u);
      const types=strFromU8(parts['[Content_Types].xml']);
      assert.ok(types.match(/<Override [^>]+>/gu).some(s=>s.includes('PartName="/word/document.xml"')&&s.includes('ContentType="'+type+'"')));
      const rows=await t.properties(stage,[title,...only],template?title:vba);
      assert.equal(rows.some(row=>row.includes('VBA 包部件')),!template);
      t.log(stage+' parts',{identity,type,links,parts:members(parts)});
    };
    await check('initial-properties',t.input);
    await t.click(tab('tools'));
    const controls=await probe(c,r=>['运行宏','宏安全性','加载项'].map(label=>{
      const n=document.querySelector(r+' button[aria-label="'+label+'"]');
      return {label,disabled:n.disabled,reason:n.getAttribute('aria-description'),visible:!!n.getClientRects().length};
    }),ribbon);
    for(const item of controls)assert.ok(item.visible&&item.disabled&&item.reason);
    assert.match(controls[0].reason,/不执行文档中的宏/u);
    await t.button('本地安全说明');
    const notice=await c.evaluate('document.querySelector("#notice").textContent');
    assert.match(notice,/不执行宏.*不加载外部插件.*不会更改系统安全策略.*保留原稿/u);
    t.log('local restrictions',{controls,notice});await c.shot(key+'-restrictions');
    t.unchanged();assert.deepEqual(values(await d.word()),values(t.word));
    const line=d.line('E0000005'),after='Checked. '+witness;
    const verify=async(stage,changed)=>{
      const current=await d.word(),expected=values(t.word);
      if(changed)expected.at(-1)[1]=after;
      assert.deepEqual(values(current),expected);
      await d.expect(line,changed?after:witness);
      t.log(stage,{line:current.blocks.at(-1).text,cursor:(await d.status()).cursor});
    };
    await d.clickGlyph(line,1);await d.select(line,line,0,0);
    await t.edit(()=>d.typing('Checked. '));await verify('edit',true);
    await t.round(verify);
    const {a,b,changed}=await t.save();
    assert.deepEqual(changed,[main]);assert.deepEqual(Object.keys(b).sort(),Object.keys(a).sort());
    for(const path of [rels,'[Content_Types].xml',...only])assert.equal(sha(a[path]),sha(b[path]));
    await t.checkReader('reopened-reader');await verify('reopened',true);
    await check('reopened-properties',b);d.record(key,name,t.report);
    await c.toggleMax(false);
  }
  c.passed('UI-T300');
}

export async function signedLimits(c){
  const name=signedFiles[0],key='signed-read-only';
  const t=await inspect(c,name,'ab6442379d61',key),{d}=t;
  const parts=()=>Object.fromEntries(Object.entries(members(unzipSync(readFileSync(join(c.project,name)))))
    .filter(([path])=>path.startsWith('_xmlsignatures/')));
  const signed=parts(),start=await d.status();
  assert.equal(Object.keys(signed).length,5);
  const state=async(stage,reopened=false)=>{
    const {cursor,revision,dirty,id}=await d.status(),info=await t.metadata();
    assert.deepEqual([cursor,dirty],[0,false]);
    if(reopened)assert.notEqual(id,start.id);
    else assert.deepEqual([revision,id],[start.revision,start.id]);
    assert.equal(info.signatures.length,1);
    const [{status,signingTime}]=info.signatures;
    assert.equal(status,'integrity-valid');assert.equal(signingTime,'2026-01-19T12:40:09+02:00');
    assert.deepEqual((await d.word()).blocks,t.word.blocks);
    t.unchanged();assert.deepEqual(parts(),signed);
    t.log(stage,{cursor,dirty,revision,status,signingTime,parts:signed});
  };
  await state('original');
  await t.properties('properties',[signedStatus,'2026-01-19T12:40:09+02:00'],signedStatus);
  await t.click(ribbon+' .office-file-menu');
  const seal='[role=menuitem][aria-label^="原始签名"]';
  await d.observe(seal+':disabled');
  const info=await probe(c,s=>{
    const n=document.querySelector(s);
    n.scrollIntoView({block:'nearest'});
    return {label:n.ariaLabel,title:n.title,reason:n.getAttribute('aria-description')};
  },seal);
  assert.ok(info.label.includes(signedStatus));assert.equal(info.title,'原始签名仅供查看');assert.equal(info.reason,info.title);
  t.log('file menu',info);await c.shot(key+'-menu');
  await d.press('Escape','Escape',27);await t.idle();
  const area='.form-popover textarea',draft='未提交的正文';
  await d.clickGlyph(d.line('E0000001'),3);await t.idle();await t.click(tab('insert'));
  for(const submit of [false,true]){
    await t.button('插入段落');await t.click(area);await d.typing(draft);
    await d.observe('.form-popover button[type=submit]:enabled');
    assert.equal(await probe(c,s=>document.querySelector(s).value,area),draft);
    if(submit){
      await t.click('.form-popover button[type=submit]');
      const notice=await c.until(()=>c.evaluate('document.querySelector("#notice").textContent'),'signed package refusal');
      t.log('edit denied',{notice});await c.shot(key+'-refusal');
      assert.match(notice,/digitally signed.*read-only|签名.*只读/iu);
      await state('blocked');
    }
    await d.press('Escape','Escape',27);
    await c.until(()=>probe(c,s=>!document.querySelector(s),area),'cancel insert paragraph');
    await state(submit?'cancel after refusal':'cancel draft');
  }
  await c.reopenSavedOffice(name,page(1));await t.checkReader('reopened-reader');
  await state('reopened',true);await t.properties('cold-properties',[signedStatus],signedStatus);
  d.record(key,name,t.report);c.passed('UI-I124');
}
