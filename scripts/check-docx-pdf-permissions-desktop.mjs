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
import {createHash,randomBytes} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {getDocument,PermissionFlag} from 'pdfjs-dist/legacy/build/pdf.mjs';
import {run,fixtures} from './check-docx-native-pdf-desktop.mjs';

export const book=[fixtures[0]];
const dialog='.word-pdf-permissions dialog[open]';
const field=name=>dialog+' [aria-label='+JSON.stringify(name)+']';
const user='打开文件密码',owner='编辑文件及内容提取密码',modify='允许修改',copy='允许复制',annotate='允许添加批注',print='打印质量';
const output='dialog.word-print-preview[open] [data-word-print-export-pdf]';
const all={modify:true,copy:true,annotate:true,quality:'all'};
const restricted={modify:false,copy:false,annotate:false,quality:'none'};
const ephemeral=()=>randomBytes(18).toString('hex');

async function start(c,key){
  const d=await run(c,key,book[0]);
  const {check,has,read,click}=d;
  await d.choose(1,2);
  const original=await d.word();
  await d.edit('body',()=>d.typing('归档'));
  await d.open('tools');await d.bounds(1,1);
  const open=async()=>{
    const button='.word-pdf-permissions button[aria-label="PDF 加密"]';
    await check(s=>document.querySelector(s).scrollIntoView({block:'center'}),button);
    await click(button);await d.observe(dialog);
    for(const label of [user,owner]){
      assert.equal(await read(field(label),'type'),'password');
      assert.equal(await read(field('确认'+label),'type'),'password');
    }
  };
  const fill=async(label,secret)=>{
    const s=field(label);
    await check(s=>{const n=document.querySelector(s);n.focus();n.select()},s);
    await c.call('Input.insertText',{text:secret});
    assert.ok(await check(s=>!!document.querySelector(s).value,s));
  };
  const permissions=async(active,expected)=>{
    for(const [name,flag] of [[modify,'modify'],[copy,'copy'],[annotate,'annotate'],[print,'quality']]){
      assert.equal(await has(field(name)+(active?':enabled':':disabled')),true,name);
      assert.equal(await read(field(name),name===print?'value':'checked'),expected[flag]);
    }
    assert.deepEqual(await check(s=>[...document.querySelector(s).options].map(o=>o.text),field(print)),['不允许打印','低质量打印','不限打印']);
  };
  const pair=async(label,value)=>{
    await fill(label,value);
    await d.observe(field('确定')+':disabled');
    await fill('确认'+label,value);await d.observe(field('确定')+':enabled');
  };
  const dismiss=async(confirm=true)=>{
    await click(field(confirm?'确定':'取消'));
    await c.until(async()=>!await has(dialog),'close password form');
    await c.until(()=>check(()=>[...document.querySelectorAll('.word-pdf-secret input,.word-pdf-permissions input[autocomplete=new-password]')].every(el=>!el.value&&el.type==='password')),'secrets cleared on close');
  };
  const send=(action,args)=>c.host.runtime.dispatch('document.'+action,args);
  const exportCopy=async(tag,{reader,editor,...rights}={})=>{
    const index=(await d.jobs()).length;
    await d.ready();
    await click(output);
    await c.until(()=>check(i=>!!window.npDownloads[i]?.base64||document.querySelector('[data-word-pdf-state=failed]')?.textContent,index),'PDF output '+tag,45000);
    assert.ok(!await has('[data-word-pdf-state=failed]'),await check(()=>document.querySelector('[data-word-pdf-state=failed]')?.textContent));
    const bytes=Buffer.from(await check(i=>window.npDownloads[i].base64,index),'base64');
    assert.equal(bytes.subarray(0,5).toString(),'%PDF-');
    const file=key+'-'+tag+'.pdf',path=join(c.project,file);
    writeFileSync(path,bytes,{flag:'wx'});writeFileSync(join(c.savedChecklistSamples,file),bytes,{flag:'wx'});
    const digest=createHash('sha256').update(bytes).digest('hex');
    const load=password=>send('open',{path,workspace:c.workspace.id,editor:true,password});
    const record={digest,file};
    // Reopen independently, using only the intended reader credentials.
    const task=getDocument({data:new Uint8Array(bytes),password:reader,isEvalSupported:false,verbosity:0});
    try{
      const document=await task.promise;assert.equal(document.numPages,1);
      const values=await document.getPermissions();
      if(reader||editor){
        const allows=key=>values.includes(PermissionFlag[key]);
        const flags={modify:allows('MODIFY_CONTENTS'),copy:allows('COPY'),annotate:allows('MODIFY_ANNOTATIONS'),
          quality:!allows('PRINT')?'none':allows('PRINT_HIGH_QUALITY')?'all':'low'};
        assert.deepEqual(flags,rights);
        record.permissions=flags;
      }else assert.equal(values,null);
    }finally{await task.destroy()}
    if(reader){
      await assert.rejects(load(),{code:'pdf-password-required'});
      await assert.rejects(load(ephemeral()),{code:'pdf-password-required'});
      record.missing=record.incorrect='rejected';
    }
    const inspect=async(password,role,expected)=>{
      const {id}=await load(password);
      try{
        const project=async args=>(await send('preview',{id,...args})).content;
        const {access,policy,encrypted}=await project({view:'security',policy:true});
        assert.equal(encrypted,role!=='unprotected');
        assert.equal(policy.file,role);
        assert.equal(policy.actions.display,true);
        if(encrypted){
          assert.equal(policy.actions.editContent,role==='owner');
          assert.equal(policy.actions.annotate,role==='owner');
        }
        const page=await project({page:1});
        assert.equal(page.pageCount,1);
        if(!encrypted){
          assert.ok(page.pages[0].textItems.length);return {encrypted,role};
        }
        const flags={modify:access.modify,copy:access.copy,annotate:access.annotate,quality:!access.print?'none':access.printHigh?'all':'low'};
        assert.deepEqual(flags,expected);
        assert.equal(policy.actions.copy,flags.copy);
        assert.equal(policy.actions.extract,flags.copy);
        assert.equal(policy.actions.agentRead,flags.copy);
        assert.equal(page.pages[0].textItems.length>0,flags.copy);
        if(!flags.annotate)assert.equal(policy.actions.annotate,false);
        if(!flags.modify)assert.equal(policy.actions.editContent,false);
        assert.equal(policy.actions.print,flags.quality!=='none');
        if(flags.quality==='none')await assert.rejects(project({page:1,print:true}),/打印/u);
        else{
          const preview=await project({page:1,print:true});
          assert.equal(preview.pages.length,1);assert.equal(preview.pdfAccess.printHigh,flags.quality==='all');
        }
        return {encrypted,role,flags,policy,visible:true,printPreview:policy.actions.print};
      }finally{await send('discard',{id})}
    };
    record.reader=await inspect(reader,reader||editor?'user':'unprotected',rights);
    if(editor)record.editor=await inspect(editor,'owner',all);
    assert.equal(createHash('sha256').update(readFileSync(path)).digest('hex'),digest);
    d.note(tag,record);
  };
  const finish=async(...ids)=>{
    await d.end();
    await check(()=>window.npDone());
    const {w}=await d.cold(key);
    assert.equal(w.blocks[1].text,original.blocks[1].text.slice(0,2)+'归档'+original.blocks[1].text.slice(2));
    d.done(...ids);
  };
  return {...d,open,fill,pair,dismiss,permissions,exportCopy,finish};
}

export async function npPasswords(c){
  const d=await start(c,'np-passwords');
  const reader=ephemeral(),editor=ephemeral();
  await d.open();await d.permissions(false,restricted);await d.shot('blank');
  await d.fill(user,reader);
  await d.click(field('显示 '+user));assert.equal(await d.read(field(user),'type'),'text');
  await d.click(field('显示 '+user));assert.equal(await d.read(field(user),'type'),'password');
  await d.fill('确认'+user,ephemeral());await d.observe(field('确定')+':disabled');
  assert.match(await d.read(dialog+' .word-pdf-error','textContent'),/不一致/u);
  await d.fill('确认'+user,reader);
  await d.permissions(false,restricted);await d.dismiss();
  await d.exportCopy('open-only',{reader,...all});
  await d.open();
  await d.pair(owner,editor);
  await d.permissions(true,restricted);
  await d.click(field('清空 '+user));
  await d.permissions(true,restricted);
  await d.dismiss();
  await d.exportCopy('owner-only',{editor,...restricted});
  await d.open();await d.click(field('清空 '+owner));await d.permissions(false,restricted);
  for(const label of [owner,user])for(const confirm of ['','确认'])assert.ok(!await d.read(field(confirm+label),'value'));
  await d.dismiss(false);
  await d.open();await d.permissions(true,restricted);
  assert.ok(await d.check((a,b)=>document.querySelector(a).value!==''&&document.querySelector(a).value===document.querySelector(b).value,field(owner),field('确认'+owner)));
  await d.click(field('清空 '+owner));await d.permissions(false,restricted);await d.dismiss();
  await d.exportCopy('cleared');
  await d.finish('P029','P030','P035');
}

export async function npRights(c){
  const d=await start(c,'np-rights');
  const reader=ephemeral(),editor=ephemeral();
  await d.open();
  await d.pair(user,reader);await d.pair(owner,editor);
  await d.permissions(true,restricted);await d.dismiss();
  let current={...restricted};
  await d.exportCopy('initial',{reader,editor,...current});
  for(const [tag,action,key,value] of [
    ['annotate',annotate,'annotate',true],['copy',copy,'copy',true],['modify',modify,'modify',true],
    ['low',print,'quality','low'],['high',print,'quality','all'],['none',print,'quality','none'],
  ]){
    await d.open();await d.permissions(true,current);
    if(action===print)await d.change(field(print),value);else await d.click(field(action));
    current={...current,[key]:value};
    await d.permissions(true,current);await d.dismiss();
    await d.exportCopy(tag,{reader,editor,...current});
  }
  await d.finish('P031','P032','P033','P034');
}
