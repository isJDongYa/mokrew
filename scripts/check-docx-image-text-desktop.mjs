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
import {createHash} from 'node:crypto';
import {existsSync,copyFileSync,writeFileSync,readFileSync,readdirSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';
import {fixtures,layoutRibbonScenario} from './check-docx-ribbon-breaks-desktop.mjs';
import {pictures} from './check-docx-picture-alignment-desktop.mjs';
import {installMemoryClipboard} from './docx-memory-clipboard.mjs';
import {imageSample,excerpt,bulletin} from './docx-image-text-fixtures.mjs';

export const book=[fixtures[0]];
const q=JSON.stringify,hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const dialog='.word-image-text[open]',paper='.document-body .office-page',picker='.path-picker[open]';
const field=label=>dialog+' [aria-label='+q(label)+']';
const btn=(where,name)=>where+' button[aria-label='+q(name)+']';
const raw=field('识别原文'),edit=field('校正文字'),queue=field('原图队列');
const order=field('阅读顺序'),mode=field('输出方式'),scan=field('识别当前图片');
const view=dialog+' .word-image-text-plane img',files=dialog+' input[type=file]';
const menu=name=>'.menu[role=menu] [role^=menuitem][aria-label='+q(name)+']';
const accept=picker+' .path-picker-accept:enabled';
const trim=lines=>lines.map(s=>s.replace(/\s+/gu,''));
const project=w=>({blocks:w.blocks.map(p=>p.type==='image'?[p.type,p.drawingId,p.resourceId,p.width,p.height]:[p.type,p.text]),sections:w.sections.map(s=>s.pageLayout)});
const images=w=>w.blocks.filter(b=>b.type==='image');

async function imageScenario(c,key,run){
  const d=await layoutRibbonScenario(c,key,book[0],project);
  const selected=key==='pictureText',local=key==='localImageText',fromFile=key==='newImageText';
  const asDraft=fromFile||key==='imageDocument';
  const clip=await installMemoryClipboard(c);
  try{
    const source=join(c.project,book[0]),original=hash(readFileSync(source)),id=await c.activeDocument();
    const samples=[false,true].map(columns=>{
      const bytes=imageSample(columns).toBuffer('image/png'),name=columns?'bulletin.png':'extract.png';
      const path=join(c.project,name);
      writeFileSync(path,bytes,{flag:'wx'});copyFileSync(path,join(c.savedChecklistSamples,name));
      return {path,name,digest:hash(bytes)};
    });
    const initialFiles=readdirSync(c.project).sort();
    const checkImages=()=>{for(const {path,digest} of samples)assert.equal(hash(readFileSync(path)),digest)};
    const check=(fn,...args)=>c.evaluate('('+fn+')('+args.map(q).join(',')+')');
    const read=(s,k='value')=>check((s,k)=>document.querySelector(s)?.[k],s,k);
    const has=s=>check(s=>!!document.querySelector(s),s);
    const shot=step=>c.shot(key+'-'+step);
    const change=async(s,v)=>{
      await d.observe(s);
      await check((s,v)=>{const n=document.querySelector(s);n.value=v;n.dispatchEvent(new Event('change',{bubbles:true}))},s,v);
      await d.idle();assert.equal(await read(s),v);
    };
    const browse=async()=>{
      await c.until(()=>c.evaluate('Boolean('+c.pickerAddress+')'),'path picker');
      await c.evaluate('(()=>{const t='+c.pickerAddress+';t.value='+q(c.project)+';t.form.requestSubmit()})()');
      await c.waitForFolder(c.project);
    };
    const write=async name=>{
      await browse();
      const filename=picker+' .path-picker-details input';
      await d.observe(filename);
      await check(s=>document.querySelector(s).select(),filename);await d.typing(name);
      assert.equal(await read(filename),name);
      await d.click(accept);
      const path=join(c.project,name);
      await c.until(async()=>existsSync(path)&&!await has(picker),'saved '+name);
      copyFileSync(path,join(c.savedChecklistSamples,name));
      return path;
    };
    const input=async(...indexes)=>{
      await d.observe(files+':enabled');
      const {root}=await c.call('DOM.getDocument');
      const {nodeId}=await c.call('DOM.querySelector',{nodeId:root.nodeId,selector:files});
      await c.call('DOM.setFileInputFiles',{nodeId,files:indexes.map(i=>samples[i].path)});
      await d.observe(scan+':enabled');
      const items=await check(s=>[...document.querySelector(s).options].map(o=>o.text),queue);
      assert.deepEqual(items,indexes.map((v,i)=>(i+1)+' / '+indexes.length+' · '+samples[v].name));
      d.note('queue',{items});
    };
    const open=async stage=>{
      if(fromFile){
        await d.click('.document-ribbon:not([hidden]) .office-file-menu');
        await d.click(btn('.word-file-menu','新建…的更多选项'));
        await d.observe(btn('.word-file-submenu','从图片取字新建'));await shot(stage+'-menu');
        await d.click(btn('.word-file-submenu','从图片取字新建'));
      }else if(selected){
        await d.button('提取图片与文字');
        await d.observe(menu('图片转文字'));await shot(stage+'-menu');
        await d.click(menu('图片转文字'));
      }else if(local)await d.action('tools','本机转换','图片转文字',stage);
      else await d.action('tools','图片转文字',asDraft?'转为文档':'提取文字',stage);
      await d.observe(files+':enabled');
      assert.equal(await read(mode),asDraft?'document':'text');
      assert.equal(await read(order),'auto');
      assert.equal(await read(raw),'');assert.equal(await read(edit),'');
      assert.ok(await has(field('复制校正文字')+':disabled'));
      if(selected)await d.observe(scan+':enabled');
      else assert.ok(await has(scan+':disabled'));
    };
    const drag=async()=>{
      await d.observe(scan+':enabled');
      const [x,y,w,h,ow,oh]=await check(s=>{
        const image=document.querySelector(s),r=image.getBoundingClientRect();
        return [r.x,r.y,r.width,r.height,image.naturalWidth,image.naturalHeight];
      },view);
      assert.deepEqual([ow,oh],[1200,680]);assert.ok(w>100&&h>60);
      const point=(dx,dy)=>({x:x+dx*w,y:y+dy*h,button:'left'});
      await c.call('Input.dispatchMouseEvent',{type:'mousePressed',...point(.02,.2),buttons:1,clickCount:1});
      await c.call('Input.dispatchMouseEvent',{type:'mouseMoved',...point(.98,.8),buttons:1});
      await c.call('Input.dispatchMouseEvent',{type:'mouseReleased',...point(.98,.8),clickCount:1});
      await d.idle();
      const bounds=await check(s=>{
        const image=document.querySelector(s),r=image.getBoundingClientRect(),b=image.nextElementSibling.getBoundingClientRect();
        return [(b.x-r.x)/r.width,(b.y-r.y)/r.height,b.width/r.width,b.height/r.height];
      },view);
      bounds.forEach((n,i)=>assert.ok(Math.abs(n-[.02,.2,.96,.6][i])<.012));
      d.note('region',{bounds,bitmap:[ow,oh]});
    };
    const recognize=async(expected,columns,stage)=>{
      await d.click(scan+':enabled');
      await c.until(()=>has(edit+':enabled'),'recognition '+stage,90000);
      const value=await read(raw);
      const summary=await read(dialog+' .word-image-text-review:last-child .muted','textContent');
      d.note(stage,{value,summary,selection:await read(queue),mode:await read(mode)});
      assert.deepEqual(trim(value.split('\n')),trim(expected));
      assert.doesNotMatch(value,/Outside|rule|89|99/u);
      assert.equal(value,await read(edit));
      assert.ok(summary.includes('识别栏数 '+columns));
      await shot(stage);
      return value;
    };

const correct=async(changed,stage)=>{
      const old=await read(raw);assert.notEqual(old,changed);
      await check(s=>{const t=document.querySelector(s);t.focus();t.select()},edit);
      await d.typing(changed);await d.idle();
      assert.equal(await read(raw),old);assert.equal(await read(edit),changed);
      assert.ok(await has(scan+':disabled'));assert.ok(await has(field('全图')+':disabled'));
      await d.click(field('复制校正文字')+':enabled');
      assert.deepEqual(await clip.read(),{'text/plain':changed});
      await shot(stage);
      d.note(stage,{source:old,corrected:changed,copy:'isolated'});
    };
    const cancel=async()=>{
      const depth=await d.status();
      await d.click(field('取消'));
      await c.until(async()=>!await has('dialog.word-image-text'),'dismiss recognition and restore focus');
      assert.equal(await c.activeDocument(),id);
      const latest=await d.status();
      assert.deepEqual([latest.revision,latest.cursor,latest.dirty],[depth.revision,depth.cursor,depth.dirty]);
      assert.equal(hash(readFileSync(source)),original);
      assert.deepEqual(readdirSync(c.project).sort(),initialFiles);
      checkImages();
    };
    const draft=async(expected)=>{
      await d.click(field('新建可编辑文稿')+':enabled');
      await c.until(async()=>!await has(dialog)&&await c.activeDocument()!==id&&await has(paper),'recognition draft',45000);
      await d.idle();
      const created=await c.activeDocument(),word=await d.word();
      const checkDraft=(word,text)=>assert.deepEqual(word.blocks.map(b=>[b.type,b.text]),text.map(t=>['paragraph',t]));
      checkDraft(word,expected);assert.ok((await d.status()).dirty);
      await shot('created');await d.choose(0,1);
      const {after}=await d.edit('continue',()=>d.typing('新'));
      const changed=[expected[0].slice(0,1)+'新'+expected[0].slice(1),...expected.slice(1)];
      checkDraft(after,changed);
      await d.click('.office-quick-actions button[aria-label="保存"]');
      const name=key+'.docx',path=await write(name);
      await d.observe(btn('.tab[data-active=true]',name));
      await c.reopenSavedOffice(name,paper);await d.idle();
      assert.notEqual(await c.activeDocument(),created);checkDraft(await d.word(),changed);
      const bytes=readFileSync(path);
      assert.ok(!Object.keys(unzipSync(bytes)).some(item=>item.startsWith('word/media/')));
      d.note('cold',{source:original,inputs:samples,edited:changed,saved:hash(bytes)});
      await shot('reopened');
      await d.click(btn('.tab',book[0]));await d.observe(paper);
      assert.equal(await c.activeDocument(),id);
      assert.equal(hash(readFileSync(source)),original);
      assert.deepEqual(project(await d.word()),project(d.original));
      await shot('back');
    };
    const addPicture=async()=>{
      const {after}=await d.edit('added',async()=>{
        await d.tab('insert');await pictures(c).tool('图片');
        await browse();const row=c.pickerRow(samples[0].path);
        await c.until(()=>c.evaluate('Boolean('+row+')'),'chosen image');
        await c.evaluate(row+'.click()');await d.click(accept);
        await c.until(()=>c.evaluate('!'+c.pathPicker),'picture inserted');
      });
      const originalIds=new Set(images(d.original).map(i=>i.drawingId));
      const item=images(after).find(item=>!originalIds.has(item.drawingId));
      assert.ok(item);await pictures(c).selected(item.drawingId);
      d.note('inserted',{id:item.drawingId,resource:item.resourceId,photo:samples[0].digest});
      return item;
    };
    const originalPicture=async()=>{
      const before=await d.status();
      const batch='.word-picture-batch[open][data-task=raw]';
      const choose=async()=>{
        await d.button('提取图片与文字');await d.click(menu('提取原图'));
        await d.observe(batch+' button[type=submit]:enabled');
      };
      await choose();await shot('raw-preview');await d.click(btn(batch,'取消'));
      assert.deepEqual(readdirSync(c.project).sort(),initialFiles);
      await choose();await d.click(batch+' button[type=submit]:enabled');
      const output=await write('original-picture.png');
      assert.equal(hash(readFileSync(output)),samples[0].digest);
      assert.equal((await d.status()).revision,before.revision);
      d.note('raw-export',{bytes:samples[0].digest});
    };
    const show=async()=>{await d.observe(paper);return d.choose(1,2)};
    await run({d,show,open,input,drag,read,has,recognize,correct,cancel,change,shot,draft,addPicture,originalPicture,samples});
    checkImages();
  }finally{await clip.dispose()}
}

async function insertResult(d,value,stage,picture){
  const before=await d.word();
  const {after}=await d.edit(stage,()=>d.click(field('插入文稿')+':enabled'));
  const expected=before.blocks.filter(b=>b.type==='paragraph').map(p=>p.text);
  const added=value.split('\n');
  if(picture)expected.splice(2,0,...added);
  else {
    const line=expected[1];
    added[0]=line.slice(0,2)+added[0];added[added.length-1]+=line.slice(2);
    expected.splice(1,1,...added);
  }
  assert.deepEqual(after.blocks.filter(b=>b.type==='paragraph').map(p=>p.text),expected);
  const photos=w=>images(w).map(({drawingId,width,height,resourceId})=>[drawingId,width,height,resourceId]);
  assert.deepEqual(photos(after),photos(before));
  const {w}=await d.cold(stage);
  assert.deepEqual(w.blocks.filter(b=>b.type==='paragraph').map(p=>p.text),expected);
  assert.deepEqual(photos(w),photos(before));
}

export async function imageText(c){
  await imageScenario(c,'imageText',async({d,show,open,input,drag,recognize,cancel,correct})=>{
    const head=await show();
    await open('first');await input(0);await drag();
    await recognize(excerpt,1,'before-cancel');await cancel();
    const cursor=await d.cursor();
    assert.deepEqual([cursor.id,cursor.offset],[head.id,2]);
    await open('again');await input(0);await drag();
    const value=await recognize(excerpt,1,'region');
    const revised=value.replace('308','309');
    await correct(revised,'corrected');
    await insertResult(d,revised,'inserted');
    d.finish('V025');
  });
}

export async function imageDocument(c){
  await imageScenario(c,'imageDocument',async({d,show,open,input,recognize,change,draft})=>{
    await show();await open('document');
    await input(1);await change(order,'rows');
    await recognize([bulletin[0],...bulletin.slice(1,4).map((t,i)=>t+bulletin[i+4])],1,'by-row');
    await change(order,'auto');
    const value=await recognize(bulletin,2,'by-column');
    await draft(value.split('\n'));
    d.finish('V026');
  });
}

export async function newImageText(c){
  await imageScenario(c,'newImageText',async({d,show,open,input,drag,recognize,cancel,correct,draft})=>{
    const paragraph=await show();
    await open('new');await input(0);await drag();
    await recognize(excerpt,1,'cancel-preview');await cancel();
    const cursor=await d.cursor();assert.deepEqual([cursor.id,cursor.offset],[paragraph.id,2]);
    await open('retry');await input(0);await drag();
    const value=await recognize(excerpt,1,'region');
    const revised=value.replace('308','310');
    await correct(revised,'reviewed');await draft(revised.split('\n'));
    d.finish('F018');
  });
}

export async function localImageText(c){
  await imageScenario(c,'localImageText',async({d,show,open,input,drag,recognize,change,correct,read,has,draft})=>{
    await show();await open('local');
    await input(0,1);await drag();
    const value=await recognize(excerpt,1,'selected');
    const revised=value.replace('308','311');
    await correct(revised,'first-review');
    assert.ok(await has(field('插入文稿')+':disabled'));
    await change(queue,'1');
    const next=await recognize(bulletin,2,'second');
    await change(queue,'0');assert.equal(await read(edit),revised);
    assert.equal(await read(raw),value);
    await change(mode,'document');
    await draft((revised+'\n'+next).split('\n'));
    d.finish('V054');
  });
}

export async function pictureText(c){
  await imageScenario(c,'pictureText',async({d,show,open,drag,recognize,cancel,correct,addPicture,originalPicture,samples,has})=>{
    await show();const picture=await addPicture();
    const focus='.document-body [data-word-picture='+q(picture.drawingId)+'][data-selected]';
    await open('first');await drag();
    await recognize(excerpt,1,'before-cancel');await cancel();
    assert.ok(await has(focus));
    await originalPicture();
    assert.ok(await has(focus));
    await open('again');await drag();
    const value=await recognize(excerpt,1,'accepted');
    const revised=value.replace('308','312');
    await correct(revised,'corrected');
    await insertResult(d,revised,'insert-picture-text',picture);
    const result=unzipSync(readFileSync(join(c.project,book[0])));
    assert.equal(hash(result[picture.resourceId]),samples[0].digest);
    d.finish('O178','O085');
  });
}
